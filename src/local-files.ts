import { constants } from "node:fs";
import { link, lstat, mkdir, open, realpath, unlink } from "node:fs/promises";
import { basename, isAbsolute, join, relative, resolve, sep } from "node:path";
import { randomBytes } from "node:crypto";
import { fileURLToPath } from "node:url";
import { AppError } from "./errors.js";

export const MAX_LOCAL_FILE_BYTES = 25 * 1024 * 1024;
export const UPLOAD_FRAGMENT_BYTES = 10 * 320 * 1024;
export const DEFAULT_DOWNLOAD_DIR = fileURLToPath(new URL("../downloads/", import.meta.url));

export interface UploadSource {
  readonly size: number;
  readChunk(start: number, length: number, signal?: AbortSignal): Promise<Buffer>;
  verify(): Promise<void>;
}

export interface LocalUploadSource extends UploadSource {
  close(): Promise<void>;
}

export function validLocalFilename(name: string): boolean {
  return name.length > 0 && name !== "." && name !== ".."
    && basename(name) === name && Buffer.byteLength(name, "utf8") <= 255
    && !/[<>:"/\\|?*\u0000-\u001f\u007f-\u009f\u200e\u200f\u2028-\u202e\u2066-\u2069]/.test(name)
    && !/^(?:con|prn|aux|nul|com[1-9¹²³]|lpt[1-9¹²³])(?:\..*)?$/i.test(name)
    && !/[. ]$/.test(name);
}

function requireNoFollow(): void {
  if (typeof constants.O_NOFOLLOW !== "number" || constants.O_NOFOLLOW === 0) {
    throw new AppError("UNSUPPORTED_LOCAL_PLATFORM", "This platform cannot safely reject symlink file access. Local file operations are disabled.");
  }
}

export class LocalFiles {
  readonly root: string;
  readonly stagingRoot?: string;

  constructor(root = DEFAULT_DOWNLOAD_DIR, stagingRoot?: string) {
    if (!isAbsolute(root) || resolve(root) === resolve(root, "..")) {
      throw new AppError("CONFIG_ERROR", "M365_DOWNLOAD_DIR must be an absolute non-root directory.");
    }
    this.root = resolve(root);
    if (stagingRoot !== undefined) {
      if (!isAbsolute(stagingRoot) || resolve(stagingRoot) === resolve(stagingRoot, "..")) {
        throw new AppError("CONFIG_ERROR", "M365_DOWNLOAD_STAGING_DIR must be an absolute non-root directory.");
      }
      this.stagingRoot = resolve(stagingRoot);
    }
  }

  private async directory(path: string, create: boolean, privateDirectory = false): Promise<string> {
    try {
      if (create) await mkdir(path, { recursive: true, mode: 0o700 });
      const info = await lstat(path);
      if (info.isSymbolicLink() || !info.isDirectory()) {
        throw new AppError(
          "UNSAFE_LOCAL_DIRECTORY",
          privateDirectory ? "The staging directory must be a real directory, not a symlink." : "The download directory must be a real directory, not a symlink.",
        );
      }
      if (privateDirectory
        && (typeof process.getuid !== "function" || info.uid !== process.getuid() || (info.mode & 0o077) !== 0)) {
        throw new AppError("UNSAFE_STAGING_DIRECTORY", "The staging directory must be private and owned by the current user.");
      }
      return await realpath(path);
    } catch (error) {
      if (error instanceof AppError) throw error;
      throw new AppError(
        privateDirectory ? "LOCAL_STAGING_DIRECTORY_ERROR" : "LOCAL_DIRECTORY_ERROR",
        privateDirectory ? "Cannot access the configured staging directory." : "Cannot access the configured download directory.",
      );
    }
  }

  async save(name: string, bytes: Buffer, signal?: AbortSignal): Promise<{ path: string; size: number }> {
    requireNoFollow();
    if (!validLocalFilename(name)) throw new AppError("INVALID_FILENAME", "Use a single safe filename, not a path.");
    if (bytes.length > MAX_LOCAL_FILE_BYTES) throw new AppError("FILE_TOO_LARGE", "Downloaded file exceeds the 25 MiB limit.");
    if (signal?.aborted) throw new AppError("OPERATION_CANCELLED", "The operation was cancelled before saving.");
    const root = await this.directory(this.root, true);
    const staging = this.stagingRoot ? await this.directory(this.stagingRoot, false, true) : root;
    if (this.stagingRoot) {
      const relativeStaging = relative(root, staging);
      if (!relativeStaging || (relativeStaging !== ".." && !relativeStaging.startsWith(`..${sep}`) && !isAbsolute(relativeStaging))) {
        throw new AppError("UNSAFE_STAGING_DIRECTORY", "The staging directory must be outside the download directory.");
      }
    }
    const target = join(root, name);
    const temporary = join(staging, `.m365-partial-${randomBytes(16).toString("hex")}`);
    let created = false;
    try {
      const file = await open(temporary, constants.O_WRONLY | constants.O_CREAT | constants.O_EXCL | constants.O_NOFOLLOW, 0o600);
      created = true;
      try {
        await file.writeFile(bytes);
        await file.sync();
      } finally {
        await file.close();
      }
      if (signal?.aborted) throw new AppError("OPERATION_CANCELLED", "The operation was cancelled before saving.");
      await link(temporary, target);
      return { path: target, size: bytes.length };
    } catch (error) {
      if (error instanceof AppError) throw error;
      if (error && typeof error === "object" && "code" in error && error.code === "EEXIST") {
        throw new AppError("FILE_EXISTS", "A file with that name already exists. Choose another filename; it was not overwritten.");
      }
      if (error && typeof error === "object" && "code" in error && error.code === "EXDEV") {
        throw new AppError("STAGING_CROSS_DEVICE", "The staging and download directories must be on the same filesystem.");
      }
      throw new AppError("LOCAL_WRITE_FAILED", "Could not save the file to the configured directory.");
    } finally {
      if (created) {
        try {
          await unlink(temporary);
        } catch {
          // A failed cleanup must not be reported as a successful download.
          throw new AppError("LOCAL_CLEANUP_FAILED", "Could not remove the temporary file. The destination may already exist; inspect the download directory before retrying.");
        }
      }
    }
  }

  async read(name: string): Promise<Buffer> {
    requireNoFollow();
    if (!validLocalFilename(name)) throw new AppError("INVALID_FILENAME", "Use a single safe filename, not a path.");
    const root = await this.directory(this.root, false);
    let file;
    try {
      file = await open(join(root, name), constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
      const info = await file.stat();
      if (!info.isFile()) throw new AppError("NOT_A_FILE", "Only regular files in the download directory are allowed.");
      if (info.size > MAX_LOCAL_FILE_BYTES) throw new AppError("FILE_TOO_LARGE", "File exceeds the 25 MiB limit.");
      const chunks: Buffer[] = [];
      let total = 0;
      for (;;) {
        const chunk = Buffer.allocUnsafe(64 * 1024);
        const { bytesRead } = await file.read(chunk, 0, chunk.length, null);
        if (!bytesRead) break;
        total += bytesRead;
        if (total > MAX_LOCAL_FILE_BYTES) throw new AppError("FILE_TOO_LARGE", "File grew beyond the 25 MiB limit.");
        chunks.push(chunk.subarray(0, bytesRead));
      }
      return Buffer.concat(chunks, total);
    } catch (error) {
      if (error instanceof AppError) throw error;
      throw new AppError("LOCAL_READ_FAILED", "Cannot read the file. It must exist as a regular non-symlink file in the configured directory.");
    } finally {
      if (file) await file.close();
    }
  }

  async openForUpload(name: string): Promise<LocalUploadSource> {
    requireNoFollow();
    if (!validLocalFilename(name)) throw new AppError("INVALID_FILENAME", "Use a single safe filename, not a path.");
    const root = await this.directory(this.root, false);
    const path = join(root, name);
    let file;
    try {
      file = await open(path, constants.O_RDONLY | constants.O_NOFOLLOW | constants.O_NONBLOCK);
      const handle = file;
      const initial = await handle.stat({ bigint: true });
      if (!initial.isFile()) throw new AppError("NOT_A_FILE", "Only regular files in the download directory are allowed.");
      if (initial.size > BigInt(Number.MAX_SAFE_INTEGER)) {
        throw new AppError("FILE_SIZE_UNSUPPORTED", "The file size cannot be represented safely by the upload protocol.");
      }
      const unchanged = (current: typeof initial) => current.isFile()
        && current.dev === initial.dev && current.ino === initial.ino && current.size === initial.size
        && current.mtimeNs === initial.mtimeNs && current.ctimeNs === initial.ctimeNs;
      const verify = async () => {
        try {
          const [current, entry] = await Promise.all([
            handle.stat({ bigint: true }), lstat(path, { bigint: true }),
          ]);
          if (!unchanged(current) || !unchanged(entry) || entry.isSymbolicLink()) {
            throw new AppError("LOCAL_FILE_CHANGED", "The local file changed or was replaced. The upload was stopped.");
          }
        } catch (error) {
          if (error instanceof AppError) throw error;
          throw new AppError("LOCAL_FILE_CHANGED", "The local file can no longer be verified. The upload was stopped.");
        }
      };
      await verify();
      return {
        size: Number(initial.size),
        verify,
        readChunk: async (start, length, signal) => {
          if (!Number.isSafeInteger(start) || !Number.isSafeInteger(length) || start < 0 || length < 1
            || length > UPLOAD_FRAGMENT_BYTES || start + length > Number(initial.size)) {
            throw new AppError("INVALID_ARGUMENT", "Invalid local upload fragment range.");
          }
          if (signal?.aborted) throw new AppError("OPERATION_CANCELLED", "The upload was cancelled.");
          await verify();
          const bytes = Buffer.allocUnsafe(length);
          let received = 0;
          while (received < length) {
            if (signal?.aborted) throw new AppError("OPERATION_CANCELLED", "The upload was cancelled.");
            const result = await handle.read(bytes, received, length - received, start + received);
            if (result.bytesRead === 0) throw new AppError("LOCAL_FILE_CHANGED", "The local file became shorter during upload.");
            received += result.bytesRead;
          }
          await verify();
          return bytes;
        },
        close: () => handle.close(),
      };
    } catch (error) {
      if (file) await file.close();
      if (error instanceof AppError) throw error;
      throw new AppError("LOCAL_READ_FAILED", "Cannot read the file. It must exist as a regular non-symlink file in the configured directory.");
    }
  }
}
