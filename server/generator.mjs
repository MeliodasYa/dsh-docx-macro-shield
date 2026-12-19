function parseKv(input) {
  const out = {};
  for (const part of String(input || "").trim().split(/\s+/)) {
    const idx = part.indexOf("=");
    if (idx > 0) out[part.slice(0, idx).trim()] = part.slice(idx + 1).trim();
  }
  return out;
}

export function generate({ input = "maxMb=15 maxXmlEntries=200" } = {}) {
  const kv = parseKv(input);
  const maxMb = Number(kv.maxMb || 15);
  const maxXmlEntries = Number(kv.maxXmlEntries || 200);
  if (!Number.isFinite(maxMb) || maxMb <= 0 || maxMb > 200 || !Number.isInteger(maxXmlEntries) || maxXmlEntries < 10) {
    return { ok: false, error: "maxMb must be 1..200 and maxXmlEntries >= 10." };
  }
  const lines = [
    "const ALLOWED_EXT = new Set([\".docx\", \".xlsx\", \".pptx\"]);",
    "export const OOXML_LIMITS = { maxBytes: " + Math.round(maxMb * 1024 * 1024) + ", maxEntries: " + maxXmlEntries + " };",
    "",
    "export function validateOfficeEntries(filename, entries) {",
    "  const ext = String(filename || \"\").toLowerCase().slice(String(filename || \"\").lastIndexOf(\".\"));",
    "  if (!ALLOWED_EXT.has(ext)) return { ok: false, reason: \"disallowed-extension\" };",
    "  if (entries.length > OOXML_LIMITS.maxEntries) return { ok: false, reason: \"too-many-entries\" };",
    "  let total = 0;",
    "  for (const e of entries) {",
    "    if (/vbaProject\\.bin$/i.test(e.name)) return { ok: false, reason: \"embedded-vba-macro\" };",
    "    total += Number(e.uncompressedSize || 0);",
    "    if (total > OOXML_LIMITS.maxBytes) return { ok: false, reason: \"zip-bomb\" };",
    "  }",
    "  return { ok: true };",
    "}",
  ];
  return { ok: true, maxMb, maxXmlEntries, code: lines.join("\n") + "\n" };
}
