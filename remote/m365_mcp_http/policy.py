"""Explicit remotely exposed M365 tool policy and continuation schemas."""

import mcp.types as types

M365_STAGED_DESCRIPTIONS = {
    "mail_download_attachment": (
        "Save a file or Outlook-item attachment of up to 25 MiB in the configured local "
        "download directory without overwriting. Reference attachments cannot be downloaded."
    ),
    "mail_add_attachment_from_download": (
        "Upload a regular non-symlink file of up to 25 MiB from the configured download "
        "directory to a mail draft. It does not read other directories or send the draft."
    ),
    "mail_save_attachment_to_onedrive": (
        "Copy a mail file or Outlook-item attachment of up to 25 MiB directly to the chosen "
        "OneDrive folder without overwriting. Reference attachments cannot be copied."
    ),
    "onedrive_upload_from_download": (
        "Upload a regular non-symlink file from the configured download directory to the "
        "chosen OneDrive folder without overwriting. No program file-size limit; large files "
        "are streamed in bounded fragments."
    ),
    "onedrive_download_to_file": (
        "Download an owned OneDrive file of up to 25 MiB to the configured local directory "
        "without overwriting."
    ),
    "onedrive_download_shared_link": (
        "Resolve and download a personal OneDrive sharing link on 1drv.ms or "
        "onedrive.live.com to the configured directory, up to 25 MiB. Requires "
        "Files.ReadWrite consent and write mode; never returns resolved signed URLs."
    ),
    "shared_download_url": (
        "Download a direct HTTPS file URL to the configured directory, up to 25 MiB. "
        "Depending on the server's network policy, this may reach local or private network "
        "addresses; review each confirmation. A cross-origin redirect requires a new "
        "continuation. No credentials or Graph tokens are sent to the download site; "
        "HTML pages are rejected."
    ),
}
M365_STAGED = frozenset(M365_STAGED_DESCRIPTIONS)

M365_ALLOWED = frozenset({
    "mail_list_messages", "mail_get_message", "mail_create_draft", "mail_update_message",
    "mail_send_message", "mail_delete_message", "mail_list_folders", "mail_search",
    "mail_move_message", "mail_update_draft", "mail_create_reply_draft",
    "mail_create_forward_draft", "mail_send_draft", "mail_reply", "mail_forward",
    "mail_list_attachments", "mail_get_attachment", "mail_read_attachment_base64",
    "mail_download_attachment", "mail_add_attachment_base64",
    "mail_add_attachment_from_download", "mail_save_attachment_to_onedrive", "mail_delete_draft_attachment",
    "calendar_list_calendars", "calendar_list_events", "calendar_get_event",
    "calendar_create_event", "calendar_update_event", "calendar_delete_event",
    "calendar_respond_event", "calendar_search_events", "onedrive_list_children",
    "onedrive_get_item", "onedrive_download_file", "onedrive_search",
    "onedrive_download_to_file", "onedrive_download_shared_link", "shared_download_url",
    "onedrive_put_file", "onedrive_upload_from_download", "onedrive_create_folder", "onedrive_update_item",
    "onedrive_delete_item", "contacts_list_folders", "contacts_list", "contacts_search",
    "contacts_get", "contacts_create", "contacts_update", "contacts_delete",
})

# Reviewed backend handlers that do not modify mailbox, calendar, contacts,
# OneDrive or local files. Unknown tools must remain serialized.
M365_READ_ONLY = frozenset({
    "mail_list_messages", "mail_get_message", "mail_list_folders", "mail_search",
    "mail_list_attachments", "mail_get_attachment", "mail_read_attachment_base64",
    "calendar_list_calendars", "calendar_list_events", "calendar_get_event",
    "calendar_search_events", "onedrive_list_children", "onedrive_get_item",
    "onedrive_download_file", "onedrive_search", "contacts_list_folders",
    "contacts_list", "contacts_search", "contacts_get",
})

STATUS_TOOL = "m365_operation_status"
CANCEL_TOOL = "m365_cancel_operation"


def _object(properties: dict, required: list[str]) -> dict:
    return {
        "type": "object", "properties": properties, "required": required,
        "additionalProperties": False,
    }


def continuation_name(name: str) -> str:
    return f"m365_{name}_continue"


def continuation_tool(backend: types.Tool) -> types.Tool:
    name = continuation_name(backend.name)
    return types.Tool(
        name=name,
        description=(
            f"Continue the prepared {backend.name} operation for the exact phase and details "
            "returned by the gateway. Call this tool with the unchanged confirmation object. "
            "The client's normal tool-permission setting controls whether it asks the user. "
            "A later redirect to another origin may require another continuation."
        ),
        inputSchema=_object(
            {
                "request": {"type": "string", "minLength": 20, "maxLength": 128},
                "phase": {"type": "integer", "minimum": 1},
                "token": {"type": "string", "minLength": 20, "maxLength": 128},
                "tool": {"const": backend.name},
                "arguments": backend.inputSchema,
                "details": {"type": "string", "minLength": 1, "maxLength": 16384},
            },
            ["request", "phase", "token", "tool", "arguments", "details"],
        ),
        annotations=types.ToolAnnotations(
            readOnlyHint=False, destructiveHint=False, idempotentHint=False, openWorldHint=True,
        ),
    )


def tools_for(m365_tools: list[types.Tool]) -> tuple[list[types.Tool], dict[str, tuple[str, str]]]:
    tools: list[types.Tool] = []
    routes: dict[str, tuple[str, str]] = {}
    for backend in m365_tools:
        if backend.name not in M365_ALLOWED:
            continue
        name = f"m365_{backend.name}"
        if name in routes:
            raise ValueError("A backend advertised a duplicate tool.")
        updates = {"name": name}
        if backend.name in M365_STAGED:
            updates["description"] = (
                f"{M365_STAGED_DESCRIPTIONS[backend.name]} This prepares the operation and returns its "
                f"confirmation details; then call {continuation_name(backend.name)} with the "
                "unchanged confirmation object. If a new phase is returned, continue that "
                "phase in the same way. On denial, cancel the pending operation."
            )
            updates["annotations"] = types.ToolAnnotations(
                readOnlyHint=True, destructiveHint=False, idempotentHint=False,
                openWorldHint=True,
            )
            updates["outputSchema"] = None
        tools.append(backend.model_copy(update=updates))
        routes[name] = ("m365", backend.name)
        if backend.name in M365_STAGED:
            resume = continuation_tool(backend)
            if resume.name in routes:
                raise ValueError("A backend tool conflicts with a continuation tool.")
            tools.append(resume)
            routes[resume.name] = ("continue", backend.name)

    request_property = {"type": "string", "minLength": 20, "maxLength": 128}
    for name, description in (
        (STATUS_TOOL, "Read the current phase or result of an operation in this session."),
        (CANCEL_TOOL, "Cancel an operation that is waiting for continuation when possible."),
    ):
        if name in routes:
            raise ValueError("A backend tool conflicts with a gateway tool.")
        tools.append(types.Tool(
            name=name,
            description=description,
            inputSchema=_object({"request": request_property}, ["request"]),
            annotations=types.ToolAnnotations(
                readOnlyHint=name == STATUS_TOOL,
                destructiveHint=False, idempotentHint=True, openWorldHint=False,
            ),
        ))
        routes[name] = ("gateway", name)
    return tools, routes


# Re-export for routing module convenience.
__all__ = [
    "CANCEL_TOOL", "M365_READ_ONLY", "M365_STAGED", "STATUS_TOOL",
    "continuation_name", "tools_for",
]