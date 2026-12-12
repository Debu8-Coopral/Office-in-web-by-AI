import { escapeHtml } from "@/lib/files";

/** Стили содержимого документа (используются и в редакторе, и при печати/экспорте в HTML) */
export const DOC_CSS = `
.doc-content{font-family:Arial,Helvetica,sans-serif;font-size:11pt;line-height:1.5;color:#111827;word-wrap:break-word}
.doc-content p{margin:0 0 8pt}
.doc-content h1{font-size:22pt;line-height:1.25;font-weight:700;margin:18pt 0 8pt}
.doc-content h2{font-size:16pt;line-height:1.3;font-weight:700;margin:14pt 0 6pt}
.doc-content h3{font-size:13pt;line-height:1.3;font-weight:700;margin:12pt 0 6pt}
.doc-content ul{list-style:disc;padding-left:24pt;margin:0 0 8pt}
.doc-content ol{list-style:decimal;padding-left:24pt;margin:0 0 8pt}
.doc-content li>p{margin:0 0 2pt}
.doc-content ul ul{list-style:circle}
.doc-content blockquote{border-left:3px solid #cbd5e1;padding-left:12pt;margin:0 0 8pt;color:#475569}
.doc-content pre{background:#f1f5f9;border-radius:6px;padding:10px 12px;font-family:"Courier New",monospace;font-size:10pt;margin:0 0 8pt;white-space:pre-wrap}
.doc-content code{background:#f1f5f9;border-radius:3px;padding:1px 4px;font-family:"Courier New",monospace;font-size:.92em}
.doc-content pre code{background:none;padding:0}
.doc-content table{border-collapse:collapse;width:100%;margin:8pt 0;table-layout:fixed}
.doc-content td,.doc-content th{border:1px solid #94a3b8;padding:4pt 6pt;vertical-align:top;min-width:1em;box-sizing:border-box}
.doc-content th{background:#f1f5f9;font-weight:700;text-align:left}
.doc-content td>p,.doc-content th>p{margin:0}
.doc-content img{max-width:100%;height:auto}
.doc-content a{color:#2563eb;text-decoration:underline}
.doc-content mark{border-radius:2px;padding:0 1px}
.doc-content hr{border:none;border-top:1px solid #94a3b8;margin:12pt 0}
`;

export function htmlDocument(title: string, body: string, print = false) {
  return `<!doctype html><html lang="ru"><head><meta charset="utf-8"><title>${escapeHtml(title)}</title><style>
${DOC_CSS}
body{margin:${print ? "0" : "32px auto"};${print ? "" : "max-width:820px;padding:0 24px"}}
${print ? "@page{size:A4;margin:20mm}" : ""}
</style></head><body><div class="doc-content">${body}</div></body></html>`;
}
