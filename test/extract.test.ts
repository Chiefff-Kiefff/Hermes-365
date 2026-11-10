import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { extractText } from "../src/tools/extract.js";

const fx = (n: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${n}`, import.meta.url)));

describe("extractText", () => {
  it("extracts PDF text per page", async () => {
    const t = await extractText(fx("sample.pdf"), "application/pdf", "sample.pdf");
    expect(t).toMatch(/page 1[\s\S]*budget approved[\s\S]*page 2[\s\S]*Second page/);
  });
  it("extracts DOCX text", async () => {
    const t = await extractText(fx("sample.docx"), "", "sample.docx");
    expect(t).toMatch(/Hermes Fixture[\s\S]*revenue grew 12 percent/);
  });
  it("handles html and text, rejects binary", async () => {
    const enc = (s: string) => new TextEncoder().encode(s);
    expect(await extractText(enc("<p>Hi&amp;bye</p><script>x</script>"), "text/html", "a.html")).toBe("Hi&bye");
    expect(await extractText(enc("a,b"), "", "x.csv")).toBe("a,b");
    expect(await extractText(new Uint8Array([0, 1, 2]), "image/png", "x.png")).toBeUndefined();
  });
});
