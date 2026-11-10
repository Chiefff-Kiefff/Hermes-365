import { htmlToText } from "./util.js";

const TEXT_EXT = /\.(txt|md|markdown|csv|tsv|json|xml|yaml|yml|log|ini|cfg|conf|ps1|sh|py|js|ts|sql|eml|vtt|srt)$/i;

/** File types Graph can convert to PDF (`/content?format=pdf`). */
export const PDF_CONVERTIBLE = /\.(doc|docx|dot|dotx|odt|rtf|ppt|pptx|pps|ppsx|odp|xls|xlsx|xlsm|ods|csv|msg|eml|htm|html)$/i;

export function isTextLike(contentType: string, name: string): boolean {
  return (
    contentType.startsWith("text/") ||
    /json|xml|yaml|csv|javascript/.test(contentType) ||
    TEXT_EXT.test(name)
  );
}

/**
 * Best-effort text extraction. Returns undefined when the format is not supported
 * (callers may then ask Graph to convert the file to PDF and retry).
 */
export async function extractText(bytes: Uint8Array, contentType: string, name: string): Promise<string | undefined> {
  const ct = contentType.toLowerCase();
  if (ct.includes("pdf") || /\.pdf$/i.test(name)) {
    const { extractText: pdfText, getDocumentProxy } = await import("unpdf");
    const pdf = await getDocumentProxy(bytes);
    const { text } = await pdfText(pdf, { mergePages: false });
    return (text as string[]).map((t, i) => `--- page ${i + 1} ---\n${t}`).join("\n");
  }
  if (ct.includes("wordprocessingml") || /\.docx$/i.test(name)) {
    const mammoth = await import("mammoth");
    const { value } = await mammoth.extractRawText({ buffer: Buffer.from(bytes) });
    return value;
  }
  if (ct.includes("html") || /\.html?$/i.test(name)) {
    return htmlToText(new TextDecoder().decode(bytes));
  }
  if (isTextLike(ct, name)) {
    return new TextDecoder().decode(bytes);
  }
  return undefined;
}
