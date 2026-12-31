import type { TiptapDoc, TiptapNode } from "@edgeever/shared";
import { buildMarkdownFilename } from "@/lib/note-markdown-export";

/**
 * Word (.docx) and Excel (.xlsx) export for a single note.
 * DOCX is generated as minimal OOXML packed with a store-only ZIP writer,
 * so no extra dependency is needed. XLSX reuses the bundled SheetJS build.
 */

export type NoteOfficeExportInput = {
  document: TiptapDoc;
  title: string;
  notebook: string;
  tags: string[];
  updatedAt: string;
  fallbackTitle: string;
};

type Run = { text: string; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; code?: boolean; link?: string };
type Block =
  | { kind: "heading"; level: number; runs: Run[] }
  | { kind: "paragraph"; runs: Run[]; indent?: number; quote?: boolean }
  | { kind: "listItem"; runs: Run[]; indent: number; marker: string }
  | { kind: "code"; text: string }
  | { kind: "rule" }
  | { kind: "table"; rows: string[][] };

const textOf = (node: TiptapNode): string => {
  const own = (node as { text?: string }).text ?? "";
  return own + (node.content ?? []).map((child) => textOf(child as TiptapNode)).join("");
};

const runsOf = (node: TiptapNode): Run[] => {
  const runs: Run[] = [];
  const walk = (current: TiptapNode) => {
    if (current.type === "text") {
      const markList = (current as { marks?: Array<{ type: string; attrs?: { href?: string } }> }).marks ?? [];
      const marks = markList.map((mark) => mark.type);
      runs.push({
        text: (current as { text?: string }).text ?? "",
        bold: marks.includes("bold"),
        italic: marks.includes("italic"),
        underline: marks.includes("underline") || marks.includes("link"),
        strike: marks.includes("strike"),
        code: marks.includes("code"),
        link: markList.find((mark) => mark.type === "link")?.attrs?.href,
      });
      return;
    }
    if (current.type === "hardBreak") {
      runs.push({ text: "\n" });
      return;
    }
    if (current.type === "image") {
      const alt = String(current.attrs?.alt ?? current.attrs?.title ?? "");
      runs.push({ text: alt ? `[图片：${alt}]` : "[图片]" });
      return;
    }
    (current.content ?? []).forEach((child) => walk(child as TiptapNode));
  };
  (node.content ?? []).forEach((child) => walk(child as TiptapNode));
  return runs.length ? runs : [{ text: textOf(node) }];
};

const tableRows = (node: TiptapNode): string[][] => {
  const rows: TiptapNode[] = [];
  const walk = (current: TiptapNode) => {
    if (current.type === "tableRow") rows.push(current);
    (current.content ?? []).forEach((child) => walk(child as TiptapNode));
  };
  walk(node);
  return rows.map((row) =>
    (row.content ?? [])
      .filter((cell) => cell.type === "tableCell" || cell.type === "tableHeader")
      .map((cell) => textOf(cell as TiptapNode).trim()),
  );
};

const collectBlocks = (nodes: TiptapNode[], blocks: Block[], depth = 0) => {
  for (const node of nodes) {
    switch (node.type) {
      case "heading":
        blocks.push({ kind: "heading", level: Math.min(6, Math.max(1, Number(node.attrs?.level ?? 1))), runs: runsOf(node) });
        break;
      case "paragraph":
        blocks.push({ kind: "paragraph", runs: runsOf(node), indent: depth });
        break;
      case "blockquote":
        for (const child of node.content ?? []) {
          blocks.push({ kind: "paragraph", runs: runsOf(child as TiptapNode), indent: depth + 1, quote: true });
        }
        break;
      case "bulletList":
      case "orderedList":
      case "taskList": {
        let index = 1;
        for (const item of node.content ?? []) {
          const checked = (item as TiptapNode).attrs?.checked;
          const marker =
            node.type === "orderedList" ? `${index++}. ` : node.type === "taskList" ? (checked ? "☑ " : "☐ ") : "• ";
          const children = ((item as TiptapNode).content ?? []) as TiptapNode[];
          const first = children.find((child) => child.type === "paragraph") ?? children[0];
          if (first) blocks.push({ kind: "listItem", runs: runsOf(first), indent: depth, marker });
          collectBlocks(children.filter((child) => child !== first), blocks, depth + 1);
        }
        break;
      }
      case "listItem":
      case "taskItem":
        collectBlocks((node.content ?? []) as TiptapNode[], blocks, depth);
        break;
      case "codeBlock":
        blocks.push({ kind: "code", text: textOf(node) });
        break;
      case "horizontalRule":
        blocks.push({ kind: "rule" });
        break;
      case "table":
        blocks.push({ kind: "table", rows: tableRows(node) });
        break;
      case "image": {
        const alt = String(node.attrs?.alt ?? node.attrs?.title ?? "");
        blocks.push({ kind: "paragraph", runs: [{ text: alt ? `[图片：${alt}]` : "[图片]" }] });
        break;
      }
      default:
        if (node.content?.length) collectBlocks(node.content as TiptapNode[], blocks, depth);
        else if (textOf(node).trim()) blocks.push({ kind: "paragraph", runs: runsOf(node), indent: depth });
    }
  }
};

const blocksOf = (document: TiptapDoc): Block[] => {
  const blocks: Block[] = [];
  collectBlocks(document.content ?? [], blocks);
  return blocks;
};

const plainRuns = (runs: Run[]) => runs.map((run) => (run.link && run.link !== run.text ? `${run.text} (${run.link})` : run.text)).join("");

// ---------- minimal store-only ZIP (for DOCX) ----------

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

const crc32 = (data: Uint8Array) => {
  let crc = 0xffffffff;
  for (const byte of data) crc = CRC_TABLE[(crc ^ byte) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
};

const zipStore = (files: Array<{ name: string; data: Uint8Array }>): Uint8Array => {
  const encoder = new TextEncoder();
  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;
  for (const file of files) {
    const name = encoder.encode(file.name);
    const crc = crc32(file.data);
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true);
    local.setUint16(6, 0x0800, true); // UTF-8 filenames
    local.setUint32(14, crc, true);
    local.setUint32(18, file.data.length, true);
    local.setUint32(22, file.data.length, true);
    local.setUint16(26, name.length, true);
    chunks.push(new Uint8Array(local.buffer), name, file.data);

    const entry = new DataView(new ArrayBuffer(46));
    entry.setUint32(0, 0x02014b50, true);
    entry.setUint16(4, 20, true);
    entry.setUint16(6, 20, true);
    entry.setUint16(8, 0x0800, true);
    entry.setUint32(16, crc, true);
    entry.setUint32(20, file.data.length, true);
    entry.setUint32(24, file.data.length, true);
    entry.setUint16(28, name.length, true);
    entry.setUint32(42, offset, true);
    central.push(new Uint8Array(entry.buffer), name);
    offset += 30 + name.length + file.data.length;
  }
  const centralSize = central.reduce((sum, chunk) => sum + chunk.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, files.length, true);
  end.setUint16(10, files.length, true);
  end.setUint32(12, centralSize, true);
  end.setUint32(16, offset, true);
  const all = [...chunks, ...central, new Uint8Array(end.buffer)];
  const out = new Uint8Array(all.reduce((sum, chunk) => sum + chunk.length, 0));
  let position = 0;
  for (const chunk of all) {
    out.set(chunk, position);
    position += chunk.length;
  }
  return out;
};

// ---------- DOCX ----------

const xmlEscape = (value: string) =>
  value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

const runXml = (run: Run) => {
  const props = [
    run.bold ? "<w:b/>" : "",
    run.italic ? "<w:i/>" : "",
    run.underline ? '<w:u w:val="single"/>' : "",
    run.strike ? "<w:strike/>" : "",
    run.code ? '<w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/>' : "",
  ].join("");
  const parts = (run.link && run.link !== run.text ? `${run.text} (${run.link})` : run.text).split("\n");
  const body = parts
    .map((part, index) => `${index ? "<w:br/>" : ""}<w:t xml:space="preserve">${xmlEscape(part)}</w:t>`)
    .join("");
  return `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ""}${body}</w:r>`;
};

const paragraphXml = (runs: Run[], options: { style?: string; indent?: number; quote?: boolean } = {}) => {
  const props = [
    options.style ? `<w:pStyle w:val="${options.style}"/>` : "",
    options.indent ? `<w:ind w:left="${options.indent * 420}"/>` : "",
    options.quote ? '<w:pBdr><w:left w:val="single" w:sz="12" w:space="8" w:color="CBD5E1"/></w:pBdr>' : "",
  ].join("");
  return `<w:p>${props ? `<w:pPr>${props}</w:pPr>` : ""}${runs.map(runXml).join("")}</w:p>`;
};

const tableXml = (rows: string[][]) => {
  const borders = ["top", "left", "bottom", "right", "insideH", "insideV"]
    .map((edge) => `<w:${edge} w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>`)
    .join("");
  const body = rows
    .map(
      (row, rowIndex) =>
        `<w:tr>${row
          .map(
            (cell) =>
              `<w:tc>${rowIndex === 0 ? '<w:tcPr><w:shd w:fill="F1F5F9"/></w:tcPr>' : ""}${paragraphXml([
                { text: cell, bold: rowIndex === 0 },
              ])}</w:tc>`,
          )
          .join("")}</w:tr>`,
    )
    .join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr>${body}</w:tbl>${paragraphXml([{ text: "" }])}`;
};

export const buildNoteDocx = (input: NoteOfficeExportInput): Blob => {
  const title = input.title.trim() || input.fallbackTitle;
  const meta = [input.notebook, input.tags.length ? input.tags.map((tag) => `#${tag}`).join(" ") : "", input.updatedAt]
    .filter(Boolean)
    .join(" · ");
  const parts: string[] = [paragraphXml([{ text: title, bold: true }], { style: "Title" })];
  if (meta) parts.push(paragraphXml([{ text: meta, italic: true }]));
  for (const block of blocksOf(input.document)) {
    if (block.kind === "heading") parts.push(paragraphXml(block.runs, { style: `Heading${block.level}` }));
    else if (block.kind === "paragraph")
      parts.push(paragraphXml(block.runs, { indent: block.indent, quote: block.quote }));
    else if (block.kind === "listItem")
      parts.push(paragraphXml([{ text: block.marker }, ...block.runs], { indent: block.indent + 1 }));
    else if (block.kind === "code")
      for (const line of block.text.split("\n")) parts.push(paragraphXml([{ text: line, code: true }], { indent: 1 }));
    else if (block.kind === "rule") parts.push(paragraphXml([{ text: "─".repeat(24) }]));
    else if (block.kind === "table") parts.push(tableXml(block.rows));
  }
  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${parts.join("")}` +
    `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr></w:body></w:document>`;
  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/><w:sz w:val="22"/></w:rPr></w:style>` +
    `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:rPr><w:b/><w:sz w:val="44"/></w:rPr></w:style>` +
    [1, 2, 3, 4, 5, 6]
      .map(
        (level) =>
          `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/><w:rPr><w:b/><w:sz w:val="${38 - level * 4}"/></w:rPr></w:style>`,
      )
      .join("") +
    `</w:styles>`;
  const contentTypes =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    `</Types>`;
  const rels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`;
  const documentRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `</Relationships>`;
  const encoder = new TextEncoder();
  const bytes = zipStore([
    { name: "[Content_Types].xml", data: encoder.encode(contentTypes) },
    { name: "_rels/.rels", data: encoder.encode(rels) },
    { name: "word/document.xml", data: encoder.encode(documentXml) },
    { name: "word/styles.xml", data: encoder.encode(stylesXml) },
    { name: "word/_rels/document.xml.rels", data: encoder.encode(documentRels) },
  ]);
  return new Blob([bytes.buffer as ArrayBuffer], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
};

// ---------- XLSX ----------

export const buildNoteXlsx = async (input: NoteOfficeExportInput): Promise<Blob> => {
  const { utils, write } = await import("xlsx");
  const title = input.title.trim() || input.fallbackTitle;
  const rows: string[][] = [
    ["标题", title],
    ["笔记本", input.notebook],
    ["标签", input.tags.join(", ")],
    ["更新时间", input.updatedAt],
    [],
  ];
  const tables: string[][][] = [];
  for (const block of blocksOf(input.document)) {
    if (block.kind === "table") {
      tables.push(block.rows);
      rows.push([`[表格 ${tables.length}，见工作表「表格${tables.length}」]`]);
    } else if (block.kind === "heading") rows.push([`${"#".repeat(block.level)} ${plainRuns(block.runs)}`]);
    else if (block.kind === "listItem") rows.push([`${"  ".repeat(block.indent)}${block.marker}${plainRuns(block.runs)}`]);
    else if (block.kind === "code") rows.push([block.text]);
    else if (block.kind === "rule") rows.push(["─".repeat(24)]);
    else rows.push([plainRuns(block.runs)]);
  }
  const workbook = utils.book_new();
  const sheet = utils.aoa_to_sheet(rows);
  sheet["!cols"] = [{ wch: 18 }, { wch: 90 }];
  sheet["!merges"] = rows
    .map((row, index) => (index >= 5 && row.length === 1 ? { s: { r: index, c: 0 }, e: { r: index, c: 1 } } : null))
    .filter(Boolean) as Array<{ s: { r: number; c: number }; e: { r: number; c: number } }>;
  sheet["!rows"] = rows.map((row) => {
    const text = row.join(" ");
    const lines = text.split("\n").reduce((sum, line) => sum + Math.max(1, Math.ceil(line.length / 52)), 0);
    return { hpt: Math.min(220, Math.max(15, lines * 15)) };
  });
  utils.book_append_sheet(workbook, sheet, "笔记");
  tables.forEach((table, index) => {
    const tableSheet = utils.aoa_to_sheet(table);
    const width = Math.max(1, ...table.map((row) => row.length));
    tableSheet["!cols"] = Array.from({ length: width }, () => ({ wch: 24 }));
    tableSheet["!rows"] = table.map((row) => {
      const lines = Math.max(1, ...row.map((cell) => Math.ceil(String(cell).length / 22)));
      return { hpt: Math.min(220, Math.max(15, lines * 15)) };
    });
    utils.book_append_sheet(workbook, tableSheet, `表格${index + 1}`);
  });
  const data = write(workbook, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
  return new Blob([data], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
};

// ---------- download ----------

const downloadBlob = (blob: Blob, title: string, fallback: string, extension: string) => {
  const filename = buildMarkdownFilename(title, fallback).replace(/\.md$/i, `.${extension}`);
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  link.hidden = true;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 0);
};

export const downloadNoteDocx = (input: NoteOfficeExportInput) =>
  downloadBlob(buildNoteDocx(input), input.title, input.fallbackTitle, "docx");

export const downloadNoteXlsx = async (input: NoteOfficeExportInput) =>
  downloadBlob(await buildNoteXlsx(input), input.title, input.fallbackTitle, "xlsx");
