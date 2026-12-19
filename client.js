/**
 * dsh-docx-macro-shield — Browser UI (Apple HIG Office Macro Shield Workbench, zero external deps).
 */
window.__ModuleLoader__.load({
  id: "dsh-docx-macro-shield",
  factory: (require) => {
    const React = require("react");
    const { useState, useEffect, useCallback } = React;
    const h = React.createElement;

    const PANEL_ID = "dsh-docx-macro-shield-panel";
    const SIDE_ID = "dsh-docx-macro-shield-side";
    const API_BASE = "/dsh-docx-macro-shield/api";
    const STYLE_ID = "dsh-docx-macro-shield-style";

    const I18N = {
      "en": {
        "filesScanned": "Files",
        "critical": "Critical",
        "liveAlerts": "Live Alerts",
        "scanning": "Auditing...",
        "title": "Office Macro Shield",
        "subtitle": ".docm/.xlsm Macros · OOXML XXE · External .rels SSRF · Zip Inflation · Inline Serve",
        "auditTab": "Office Risks",
        "guardTab": "OOXML Guard Gen",
        "hits": "Office Risks",
        "scanBtn": "Audit Office Uploads",
        "genBtn": "Generate OOXML Guard",
        "noScan": "Click Audit Office Uploads to block VBA macros, external template SSRF, and XXE.",
        "cleanMsg": "Office handling bans macro extensions, rejects external .rels targets, and serves safely."
      },
      "zh": {
        "filesScanned": "已扫文件",
        "critical": "高危",
        "liveAlerts": "写入告警",
        "scanning": "正在审计...",
        "title": "Office Macro Shield 文档宏与 XML 盾",
        "subtitle": "放行带宏格式 · OOXML XXE · 外链模板 SSRF · 解压炸弹 · 内联响应头",
        "auditTab": "文档隐患",
        "guardTab": "OOXML 守卫生成",
        "hits": "Office 风险",
        "scanBtn": "审计 Office 处理",
        "genBtn": "生成文档安全校验器",
        "noScan": "点击「审计 Office 处理」，拦截伪装简历的 .docm 宏病毒与外链模板探测。",
        "cleanMsg": "已禁用宏扩展名、拦截外部 TargetMode 关系项并强制附件下载！"
      }
    };

    const CSS = `
.dx-root { --dx-bg:#f5f5f7; --dx-surface:#ffffff; --dx-glass:rgba(255,255,255,0.78); --dx-fill:rgba(118,118,128,0.12); --dx-border:rgba(60,60,67,0.12); --dx-text:#1d1d1f; --dx-text-2:rgba(29,29,31,0.68); --dx-blue:#0071e3; --dx-green:#248a3d; --dx-red:#d70015; --dx-red-tint:rgba(255,59,48,0.14); --dx-font:-apple-system,BlinkMacSystemFont,"SF Pro Display","SF Pro Text","PingFang SC",sans-serif; --dx-mono:ui-monospace,"SF Mono",Menlo,Consolas,monospace; font-family:var(--dx-font); color:var(--dx-text); background:var(--dx-bg); height:100%; display:flex; flex-direction:column; overflow:hidden; -webkit-font-smoothing:antialiased; }
html.dark .dx-root,[data-theme="dark"] .dx-root,[data-color-mode="dark"] .dx-root { --dx-bg:#000000; --dx-surface:#1c1c1e; --dx-glass:rgba(28,28,30,0.78); --dx-fill:rgba(118,118,128,0.24); --dx-border:rgba(255,255,255,0.12); --dx-text:#f5f5f7; --dx-text-2:rgba(245,245,247,0.70); --dx-blue:#0a84ff; --dx-green:#30d158; --dx-red:#ff453a; --dx-red-tint:rgba(255,69,58,0.18); }
@media (prefers-color-scheme:dark) { .dx-root { --dx-bg:#000000; --dx-surface:#1c1c1e; --dx-glass:rgba(28,28,30,0.78); --dx-fill:rgba(118,118,128,0.24); --dx-border:rgba(255,255,255,0.12); --dx-text:#f5f5f7; --dx-text-2:rgba(245,245,247,0.70); --dx-blue:#0a84ff; --dx-green:#30d158; --dx-red:#ff453a; --dx-red-tint:rgba(255,69,58,0.18); } }
.dx-num { font-variant-numeric:tabular-nums; }
.dx-bar { display:flex; align-items:center; justify-content:space-between; gap:10px; padding:12px 16px; background:var(--dx-glass); backdrop-filter:blur(20px) saturate(180%); border-bottom:1px solid var(--dx-border); flex-wrap:wrap; }
.dx-seg { display:inline-flex; padding:2px; gap:2px; background:var(--dx-fill); border-radius:10px; }
.dx-seg button { border:0; background:transparent; color:var(--dx-text-2); font-size:12px; font-weight:500; padding:4px 10px; border-radius:8px; cursor:pointer; }
.dx-seg button[aria-selected="true"] { background:var(--dx-surface); color:var(--dx-text); box-shadow:0 1px 3px rgba(0,0,0,0.12); }
.dx-btn { border:0; border-radius:9999px; font-size:12px; font-weight:500; padding:6px 13px; cursor:pointer; background:var(--dx-fill); color:var(--dx-text); }
.dx-btn-primary { background:var(--dx-blue); color:#fff; }
.dx-body { flex:1; overflow-y:auto; padding:14px 16px; display:flex; flex-direction:column; gap:12px; }
.dx-bento { display:grid; grid-template-columns:repeat(auto-fit,minmax(135px,1fr)); gap:10px; }
.dx-card { background:var(--dx-surface); border:1px solid var(--dx-border); border-radius:14px; padding:13px 15px; }
.dx-kpi-label { font-size:11px; color:var(--dx-text-2); font-weight:500; }
.dx-kpi-val { font-size:21px; font-weight:600; letter-spacing:-0.025em; margin-top:3px; }
.dx-pill { display:inline-flex; align-items:center; gap:6px; padding:3px 9px; border-radius:9999px; font-size:11px; font-weight:600; border:1px solid var(--dx-border); background:var(--dx-fill); cursor:pointer; }
.dx-badge { display:inline-flex; align-items:center; padding:2px 8px; border-radius:9999px; font-size:11px; font-weight:600; }
.dx-area { width:100%; min-height:110px; box-sizing:border-box; background:var(--dx-fill); border:1px solid transparent; border-radius:10px; padding:9px 11px; color:var(--dx-text); font-family:var(--dx-mono); font-size:12px; outline:none; resize:vertical; }
`;

    function ensureStyle() { if (typeof document !== "undefined" && !document.getElementById(STYLE_ID)) { const el = document.createElement("style"); el.id = STYLE_ID; el.textContent = CSS; document.head.appendChild(el); } }
    function GlyphIcon({ size = 18 }) {
      return h("svg", { width: size, height: size, viewBox: "0 0 24 24", fill: "none", stroke: "currentColor", strokeWidth: 1.75, strokeLinecap: "round", strokeLinejoin: "round" },
        h("path", { d: "M6 3L14 3L18 7L18 21L6 21L6 3M9 11L15 17M15 11L9 17" })
      );
    }
    async function apiFetch(route, opts = {}) { const res = await fetch(`${API_BASE}${route}`, { headers: { "Content-Type": "application/json", ...(opts.headers || {}) }, ...opts }); return res.json(); }
    class ErrorBoundary extends React.Component {
      constructor(props) { super(props); this.state = { error: null }; }
      static getDerivedStateFromError(error) { return { error }; }
      render() { return this.state.error ? h("div", { className: "dx-root", style: { padding: 16 } }, String(this.state.error.message || this.state.error)) : this.props.children; }
    }

    function MainPanel({ defaultLang = "zh" }) {
      const [lang, setLang] = useState(defaultLang);
      const t = I18N[lang] || I18N.en;
      const [tab, setTab] = useState("audit");
      const [state, setState] = useState(null);
      const [scan, setScan] = useState(null);
      const [ifaceIn, setIfaceIn] = useState("maxMb=15 maxXmlEntries=200");
      const [gRes, setGRes] = useState(null);
      const [busy, setBusy] = useState(false);

      useEffect(() => { ensureStyle(); }, []);
      const refresh = useCallback(async () => { try { const r = await apiFetch("/state"); if (r?.ok) { setState(r); if (r.lastScan) setScan(r.lastScan); } } catch {} }, []);
      useEffect(() => { refresh(); }, [refresh]);

      async function runScan() { setBusy(true); try { const r = await apiFetch("/scan", { method: "POST", body: JSON.stringify({}) }); if (r?.ok) setScan(r); } finally { setBusy(false); } }
      async function genGuard() { setBusy(true); try { setGRes(await apiFetch("/generate", { method: "POST", body: JSON.stringify({ input: ifaceIn }) })); } finally { setBusy(false); } }

      return h("div", { className: "dx-root" },
        h("div", { className: "dx-bar" },
          h("div", { style: { display: "flex", alignItems: "center", gap: 10 } }, h(GlyphIcon, { size: 19 }),
            h("div", null, h("div", { style: { fontSize: 14, fontWeight: 600, letterSpacing: "-0.02em" } }, t.title), h("div", { style: { fontSize: 11, color: "var(--dx-text-2)" } }, t.subtitle))
          ),
          h("div", { style: { display: "flex", alignItems: "center", gap: 8 } },
            h("div", { className: "dx-seg" },
              h("button", { "aria-selected": tab === "audit", onClick: () => setTab("audit") }, t.auditTab),
              h("button", { "aria-selected": tab === "guard", onClick: () => setTab("guard") }, t.guardTab)
            ),
            h("button", { className: "dx-btn", onClick: () => setLang(lang === "zh" ? "en" : "zh") }, lang === "zh" ? "EN" : "中文"),
            h("button", { className: "dx-btn dx-btn-primary", disabled: busy, onClick: runScan }, busy ? t.scanning : t.scanBtn)
          )
        ),
        h("div", { className: "dx-body" },
          h("div", { className: "dx-bento dx-num" },
            h("div", { className: "dx-card" }, h("div", { className: "dx-kpi-label" }, t.filesScanned), h("div", { className: "dx-kpi-val" }, scan?.filesScanned ?? 0)),
            h("div", { className: "dx-card" }, h("div", { className: "dx-kpi-label" }, t.hits), h("div", { className: "dx-kpi-val", style: { color: (scan?.totalFindings || 0) > 0 ? "var(--dx-red)" : "var(--dx-green)" } }, scan?.totalFindings ?? 0)),
            h("div", { className: "dx-card" }, h("div", { className: "dx-kpi-label" }, t.critical), h("div", { className: "dx-kpi-val", style: { color: (scan?.criticalCount || 0) > 0 ? "var(--dx-red)" : "var(--dx-text)" } }, scan?.criticalCount ?? 0)),
            h("div", { className: "dx-card" }, h("div", { className: "dx-kpi-label" }, t.liveAlerts), h("div", { className: "dx-kpi-val" }, state?.liveAlerts?.length ?? 0))
          ),
          tab === "audit" && (!scan ? h("div", { className: "dx-card", style: { color: "var(--dx-text-2)", fontSize: 13 } }, t.noScan)
            : scan.totalFindings === 0 ? h("div", { className: "dx-card", style: { color: "var(--dx-green)", fontSize: 13, fontWeight: 500 } }, t.cleanMsg)
            : h("div", { style: { display: "flex", flexDirection: "column", gap: 8 } },
                ...scan.findings.slice(0, 60).map((f, idx) => h("div", { key: idx, className: "dx-card" },
                  h("div", { style: { display: "flex", justifyContent: "space-between", alignItems: "center" } },
                    h("span", { style: { fontFamily: "var(--dx-mono)", fontWeight: 600, fontSize: 12.5 } }, `${f.file}:${f.line}:${f.column}`),
                    h("span", { className: "dx-badge", style: { background: "var(--dx-red-tint)", color: "var(--dx-red)" } }, `${f.severity} · ${f.ruleId}`)
                  ),
                  h("div", { style: { fontSize: 12, color: "var(--dx-text-2)", marginTop: 4 } }, f.message),
                  h("div", { style: { fontSize: 11.5, color: "var(--dx-green)", marginTop: 4 } }, f.fixHint)
                )))),
          tab === "guard" && h("div", { className: "dx-card", style: { display: "flex", flexDirection: "column", gap: 10 } },
            h("textarea", { className: "dx-area", value: ifaceIn, onChange: (e) => setIfaceIn(e.target.value) }),
            h("div", null, h("button", { className: "dx-btn dx-btn-primary", disabled: busy, onClick: genGuard }, t.genBtn)),
            gRes && h("pre", { style: { fontFamily: "var(--dx-mono)", fontSize: 11.5, background: "var(--dx-fill)", padding: "8px 10px", borderRadius: 10, margin: 0, overflowX: "auto" } }, gRes.code || JSON.stringify(gRes, null, 2))
          )
        )
      );
    }

    function HeaderPill({ onClick }) {
      const [scan, setScan] = useState(null);
      useEffect(() => { ensureStyle(); let a = true; const l = async () => { try { const r = await apiFetch("/state"); if (a && r?.ok) setScan(r.lastScan); } catch {} }; l(); const t = setInterval(l, 15000); return () => { a = false; clearInterval(t); }; }, []);
      const c = scan?.totalFindings ?? 0;
      return h("button", { className: "dx-pill dx-num", onClick, title: "Open Office Macro Shield" },
        h("span", { style: { width: 7, height: 7, borderRadius: "50%", background: !scan ? "#8e8e93" : c > 0 ? "#ff3b30" : "#34c759", display: "inline-block" } }),
        h("span", null, scan ? `OOXML · ${c} risks` : "OOXML · Ready")
      );
    }

    function apply(ctx) {
      const lang = String(ctx?.locale?.current || (typeof navigator !== "undefined" ? navigator.language : "zh")).toLowerCase().startsWith("zh") ? "zh" : "en";
      const wrap = () => () => h(ErrorBoundary, null, h(MainPanel, { defaultLang: lang }));
      try {
        ctx.slots?.inject?.("main", function* () { yield ctx.slots.register({ name: "main", key: PANEL_ID }, wrap()); });
        ctx.slots?.inject?.("sidebar.panellist", () => ctx.slots.register({ name: "sidebar.panellist", id: PANEL_ID, order: 202, label: () => "Office Macro Shield" }, () => h(GlyphIcon, { size: 18 })));
      } catch {}
      try {
        ctx.effect?.(() => ctx.sidebarRightTabs?.register?.({
          id: SIDE_ID, kind: SIDE_ID, priority: "extension", title: () => "Office Macro Shield",
          guide: [{ id: "dxguide", order: 192, title: () => "Office Macro Shield", description: () => "Office OOXML Macro, XXE & External-Template Auditor" }],
        }), "dsh-docx-macro-shield: side tab");
        ctx.slots?.inject?.("sidebar.right.pane.tab", () => ctx.slots.register({ name: "sidebar.right.pane.tab", key: SIDE_ID }, wrap()));
        ctx.slots?.inject?.("conversation.session.header.utilities", () => ctx.slots.register({ name: "conversation.session.header.utilities", id: "dsh-docx-macro-shield-hdr", order: 174 }, () =>
          h(HeaderPill, { onClick: () => ctx.sidebarRight?.open?.({ kind: SIDE_ID }) || ctx.layout?.openPanel?.(PANEL_ID) })
        ));
      } catch {}
    }

    return { apply, inject: ["slots", "locale", "sidebarRightTabs", "sidebarRight", "layout"] };
  },
});
