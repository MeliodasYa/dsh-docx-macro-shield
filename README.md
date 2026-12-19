# dsh-docx-macro-shield

Zero-token Office OOXML (DOCX/XLSX/PPTX) security auditor: flags macro-enabled .docm/.xlsm/.pptm uploads, OOXML XXE XML parsing, external TargetMode='External' attachedTemplate SSRF in .rels, uncapped zip inflation, and inline serving without attachment headers.

Built for **DeepSeek Harness (`dsh`)**: zero npm dependencies, zero LLM tokens, owner-only API routes.

## Agent tools

- `docx_macro_shield_scan`: Scan Office upload & XML parser code for .docm/.xlsm/.pptm macros, XXE parsing, external .rels TargetMode, zip bomb gaps, and inline serving.
- `docx_macro_shield_generate_validator`: Generate zero-dep macro-free OOXML extension/ZIP-entry & download-header guard from 'maxMb=15 maxXmlEntries=200'.

## Develop

```bash
npm run check
```

## License

MIT
