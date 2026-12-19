import path from "node:path";

const EXTS = new Set([".js", ".mjs", ".cjs", ".jsx", ".ts", ".tsx", ".mts", ".cts", ".py", ".json", ".yml", ".yaml", ".xml", ".rels", ".html", ".conf"]);

export function isEligibleFile(filePath) {
  const norm = String(filePath || "").toLowerCase();
  const base = path.basename(norm);
  if (norm.endsWith(".d.ts") || norm.endsWith(".min.js") || base === "package-lock.json" || base === "last-scan.json") return false;
  return EXTS.has(path.extname(norm));
}

function codeLines(text, ext) {
  let src = String(text || "");
  const hashComment = ext === ".py" || ext === ".yml" || ext === ".yaml" || ext === ".conf";
  if (!hashComment) src = src.replace(/\/\*[\s\S]*?\*\//g, (m) => m.replace(/[^\n]/g, " "));
  return src.split(/\r?\n/).map((line) => (hashComment ? line.replace(/(^|\s)#.*$/, "$1") : line.replace(/(^|[^:"'\\])\/\/.*$/, "$1")));
}

export function scanText(rawText, fileLabel = "src/office.ts") {
  const ext = path.extname(String(fileLabel).toLowerCase());
  const rawLines = String(rawText || "").split(/\r?\n/);
  const lines = codeLines(rawText, ext);
  const full = lines.join("\n");
  const findings = [];
  const push = (ruleId, severity, i, col, message, fixHint) => {
    findings.push({ ruleId, severity, file: fileLabel, line: i + 1, column: Math.max(1, col + 1), snippet: String(rawLines[i] || "").trim().slice(0, 140), message, fixHint });
  };

  for (let i = 0; i < lines.length; i += 1) {
    const code = lines[i];
    if (!code.trim()) continue;
    if (/["']\.(?:docm|xlsm|pptm|dotm)["']/i.test(code)) {
      push("OFFICE_MACRO_EXTENSIONS_ALLOWED", "CRITICAL", i, 0,
        "Allowing macro-enabled Office formats (.docm/.xlsm/.pptm) exposes recipients to VBA malware.",
        "Accept only macro-free .docx/.xlsx/.pptx and reject archives containing vbaProject.bin.");
    }
    if (/TargetMode\s*=\s*["']External["']/i.test(code)) {
      push("OFFICE_EXTERNAL_TEMPLATE_RELS_SSRF", "CRITICAL", i, 0,
        "OOXML .rels entry with TargetMode='External' triggers remote SMB/HTTP template fetches (SSRF/NTLM leak).",
        "Reject external TargetMode relationship entries in uploaded Office packages.");
    }
    if (/(?:etree\.fromstring|xml\.etree\.ElementTree\.fromstring|DOMParser)\s*\(/.test(code) && !/defusedxml|resolve_entities\s*=\s*False/.test(full)) {
      push("OFFICE_OOXML_XXE_UNSAFE_XML_PARSE", "CRITICAL", i, 0,
        "Parsing OOXML XML entries without XXE/DTD disabling exposes server files and billion-laughs DoS.",
        "Use defusedxml or explicitly disable external entities and DTDs.");
    }
    if (/JSZip\.loadAsync|ZipFile\s*\(/.test(code) && !/maxSize|maxBytes|maxEntries/i.test(full)) {
      push("OFFICE_OOXML_ZIP_BOMB_UNBOUNDED", "HIGH", i, 0,
        "Unpacking OOXML zip containers without uncompressed size/entry caps risks zip-bomb OOM.",
        "Enforce cumulative uncompressed byte and entry limits.");
    }
    if (/application\/vnd\.openxmlformats/.test(code) && !/attachment/i.test(full)) {
      push("OFFICE_SERVE_MISSING_ATTACHMENT_HEADER", "MEDIUM", i, 0,
        "Serving user-uploaded Office files without Content-Disposition: attachment + nosniff risks inline execution.",
        "Emit Content-Disposition: attachment and X-Content-Type-Options: nosniff.");
    }
  }
  return findings;
}
