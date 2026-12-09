"""Verify Cloudflare Access assertions before accepting MCP traffic."""

import asyncio
import json
import math
import re
import time
from urllib.parse import urlsplit

import httpx
import jwt
from mcp.server.auth.middleware.auth_context import AuthContextMiddleware
from mcp.server.auth.middleware.bearer_auth import AuthenticatedUser
from mcp.server.auth.provider import AccessToken
from starlette.authentication import AuthCredentials
from starlette.responses import JSONResponse


class AuthenticationUnavailable(Exception):
    pass


class CloudflareAccessVerifier:
    def __init__(
        self, *, issuer: str, audience: str, email: str, client: httpx.AsyncClient,
        clock=time.monotonic, cache_seconds: float = 300, refresh_seconds: float = 30,
        leeway: float = 60,
    ):
        parsed = urlsplit(issuer)
        if (
            parsed.scheme != "https"
            or not parsed.hostname
            or not re.fullmatch(
                r"[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.cloudflareaccess\.com",
                parsed.hostname,
            )
            or parsed.netloc != parsed.hostname
            or parsed.path not in ("", "/")
            or parsed.query
            or parsed.fragment
        ):
            raise ValueError("The issuer must be a Cloudflare Access team origin.")
        if (
            not audience or not email
            or not math.isfinite(cache_seconds) or cache_seconds <= 0
            or not math.isfinite(refresh_seconds) or refresh_seconds < 0
            or isinstance(leeway, bool) or not isinstance(leeway, (int, float))
            or not math.isfinite(leeway) or leeway < 0 or leeway > 300
        ):
            raise ValueError("Audience, email and valid cache durations are required.")
        self.issuer = f"https://{parsed.hostname}"
        self.audience = audience
        self.email = email
        self.client = client
        self.clock = clock
        self.cache_seconds = cache_seconds
        self.refresh_seconds = refresh_seconds
        self.leeway = float(leeway)
        self.jwks_uri = f"{self.issuer}/cdn-cgi/access/certs"
        self._keys = {}
        self._expires = 0.0
        self._refresh_after = 0.0
        self._refresh_failed = False
        self._refresh_lock = asyncio.Lock()


    async def _key_for(self, kid: str):
        now = self.clock()
        if now < self._expires and kid in self._keys:
            return self._keys[kid]
        async with self._refresh_lock:
            now = self.clock()
            if now < self._expires and kid in self._keys:
                return self._keys[kid]
            if now < self._refresh_after:
                if now >= self._expires or self._refresh_failed:
                    raise AuthenticationUnavailable("Signing keys are unavailable.")
                return None
            self._refresh_after = now + self.refresh_seconds
            try:
                async with self.client.stream(
                    "GET", self.jwks_uri, follow_redirects=False,
                ) as response:
                    response.raise_for_status()
                    body = bytearray()
                    async for chunk in response.aiter_bytes():
                        if len(body) + len(chunk) > 65536:
                            raise ValueError("Signing-key response is too large.")
                        body.extend(chunk)
                payload = json.loads(body)
                if not isinstance(payload, dict) or not isinstance(payload.get("keys"), list):
                    raise ValueError("Invalid signing-key response.")
                new_keys = {}
                for item in payload["keys"]:
                    if not isinstance(item, dict):
                        raise ValueError("Invalid signing key.")
                    key_id = item.get("kid")
                    if (
                        item.get("kty") != "RSA" or item.get("use", "sig") != "sig"
                        or item.get("alg", "RS256") != "RS256"
                        or not isinstance(key_id, str) or not 1 <= len(key_id) <= 128
                        or key_id in new_keys
                    ):
                        raise ValueError("Invalid signing key.")
                    public_key = jwt.PyJWK.from_dict(item, algorithm="RS256").key
                    if public_key.key_size < 2048:
                        raise ValueError("Signing key is too small.")
                    new_keys[key_id] = public_key
                if not new_keys:
                    raise ValueError("No usable signing keys.")
            except (httpx.HTTPError, json.JSONDecodeError, jwt.PyJWTError, ValueError, TypeError) as error:
                self._refresh_failed = True
                raise AuthenticationUnavailable("Signing keys are unavailable.") from error
            self._keys = new_keys
            self._expires = now + self.cache_seconds
            self._refresh_failed = False
            return self._keys.get(kid)

    async def verify(self, token: str) -> dict | None:
        if not isinstance(token, str) or len(token) > 8192:
            return None
        try:
            header = jwt.get_unverified_header(token)
            kid = header.get("kid")
            if (
                header.get("alg") != "RS256" or not isinstance(kid, str)
                or not 1 <= len(kid) <= 128 or header.get("crit")
            ):
                return None
        except (jwt.InvalidTokenError, TypeError, ValueError, OverflowError):
            return None
        key = await self._key_for(kid)
        if key is None:
            return None
        try:
            # Small leeway absorbs edge/origin clock skew near Access JWT exp/nbf/iat.
            # Audience, issuer, signature, and email checks stay strict.
            claims = jwt.decode(
                token, key, algorithms=["RS256"], issuer=self.issuer,
                audience=self.audience, leeway=self.leeway,
                options={"require": ["iss", "aud", "sub", "exp", "iat"]},
            )
        except (jwt.InvalidTokenError, TypeError, ValueError, OverflowError):
            return None
        if not (
            isinstance(claims["sub"], str) and claims["sub"]
            and claims.get("email") == self.email
        ):
            return None
        return claims


class CloudflareAccessGuard:
    def __init__(self, app, verifier: CloudflareAccessVerifier):
        self.app = AuthContextMiddleware(app)
        self.verifier = verifier

    async def __call__(self, scope, receive, send):
        if scope["type"] == "lifespan":
            await self.app(scope, receive, send)
            return
        if scope["type"] == "websocket":
            await send({"type": "websocket.close", "code": 1008})
            return
        if scope["type"] != "http":
            raise RuntimeError("Unexpected ASGI scope.")
        values = [
            value for name, value in scope["headers"]
            if name.lower() == b"cf-access-jwt-assertion"
        ]
        try:
            assertion = values[0].decode("ascii") if len(values) == 1 else ""
            claims = await self.verifier.verify(assertion) if assertion else None
        except UnicodeDecodeError:
            claims = None
        except AuthenticationUnavailable:
            await JSONResponse(
                {"error": "authentication_unavailable"}, status_code=503,
                headers={"Cache-Control": "no-store"},
            )(scope, receive, send)
            return
        if claims is None:
            await JSONResponse(
                {"error": "unauthorized"}, status_code=401,
                headers={"Cache-Control": "no-store"},
            )(scope, receive, send)
            return
        scope = dict(scope)
        scope["auth"] = AuthCredentials(["authenticated"])
        scope["user"] = AuthenticatedUser(
            AccessToken(
                token=assertion,
                client_id=f"cloudflare-access-app:{self.verifier.audience}",
                scopes=[], expires_at=int(claims["exp"]),
                subject=claims["sub"], claims=claims,
            )
        )
        await self.app(scope, receive, send)
