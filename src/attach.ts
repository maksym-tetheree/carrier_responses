import type { ReplyAttachment } from "./api";

/** Same encoding as inbox Reply all attachments. */
export async function fileToReplyAttachment(file: File): Promise<ReplyAttachment> {
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  let binary = "";
  const chunk = 0x8000;
  for (let i = 0; i < bytes.length; i += chunk) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
  }
  return {
    name: file.name,
    contentType: file.type || "application/octet-stream",
    size: file.size,
    contentBytes: btoa(binary),
  };
}
