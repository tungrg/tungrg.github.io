import { MAX_FILE_BYTES, parseXml } from "./gradebook.js";

export function parseCsv(source) {
  const rows = [];
  let row = [];
  let field = "";
  let quoted = false;
  let closed = false;
  const input = source.replace(/^\uFEFF/, "");
  for (let index = 0; index < input.length; index++) {
    const character = input[index];
    if (quoted) {
      if (character !== '"') field += character;
      else if (input[index + 1] === '"') {
        field += '"';
        index++;
      } else {
        quoted = false;
        closed = true;
      }
    } else if (character === "," || character === "\r" || character === "\n") {
      row.push(field);
      field = "";
      closed = false;
      if (character === ",") continue;
      if (character === "\r" && input[index + 1] === "\n") index++;
      rows.push(row);
      row = [];
    } else if (closed) {
      throw new Error("Unexpected text after a quoted CSV field.");
    } else if (character === '"' && !field) {
      quoted = true;
    } else {
      field += character;
    }
  }
  if (quoted) throw new Error("Unclosed quoted CSV field.");
  if (row.length || field || closed) rows.push([...row, field]);
  return rows.filter(values => values.some(value => value.trim()));
}

export function makeCsv(rows) {
  return "\uFEFF" + rows.map(row => row.map(value => {
    let field = String(value ?? "");
    // Spreadsheet apps can interpret CSV fields beginning with formula operators.
    if (/^(?:\s*[=+\-@]|[\t\r\n])/.test(field)) field = "'" + field;
    return /[",\r\n]/.test(field) ? '"' + field.replaceAll('"', '""') + '"' : field;
  }).join(",")).join("\r\n");
}

const ZIP_END = 0x06054b50;
const ZIP_CENTRAL = 0x02014b50;
const ZIP_LOCAL = 0x04034b50;
const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const decoder = new TextDecoder("utf-8", { fatal: true });

function archive(buffer) {
  const view = new DataView(buffer);
  let end = buffer.byteLength - 22;
  const lower = Math.max(0, end - 65535);
  while (end >= lower &&
    (view.getUint32(end, true) !== ZIP_END || end + 22 + view.getUint16(end + 20, true) !== buffer.byteLength)) {
    end--;
  }
  if (end < lower || view.getUint16(end + 4, true) || view.getUint16(end + 6, true)) {
    throw new Error("Invalid or unsupported Excel workbook.");
  }
  const count = view.getUint16(end + 10, true);
  let offset = view.getUint32(end + 16, true);
  const files = new Map();
  for (let index = 0; index < count; index++) {
    if (offset + 46 > end || view.getUint32(offset, true) !== ZIP_CENTRAL) {
      throw new Error("Invalid Excel archive directory.");
    }
    const filenameSize = view.getUint16(offset + 28, true);
    const next = offset + 46 + filenameSize + view.getUint16(offset + 30, true) + view.getUint16(offset + 32, true);
    if (next > end) throw new Error("Invalid Excel archive entry.");
    const name = decoder.decode(new Uint8Array(buffer, offset + 46, filenameSize));
    files.set(name, {
      method: view.getUint16(offset + 10, true),
      compressed: view.getUint32(offset + 20, true),
      size: view.getUint32(offset + 24, true),
      local: view.getUint32(offset + 42, true)
    });
    offset = next;
  }
  return async name => {
    const file = files.get(name);
    if (!file) return null;
    if (file.size > MAX_FILE_BYTES) throw new Error("An Excel worksheet or metadata file is too large.");
    if (file.local + 30 > end || view.getUint32(file.local, true) !== ZIP_LOCAL) {
      throw new Error("Invalid Excel archive file.");
    }
    const start = file.local + 30 + view.getUint16(file.local + 26, true) + view.getUint16(file.local + 28, true);
    if (start + file.compressed > end) throw new Error("Truncated Excel archive file.");
    const bytes = new Uint8Array(buffer, start, file.compressed);
    if (file.method === 0 && bytes.length === file.size) return decoder.decode(bytes);
    if (file.method !== 8) throw new Error("Unsupported Excel compression.");
    let stream;
    try {
      stream = new DecompressionStream("deflate-raw");
    } catch {
      throw new Error("This browser cannot open compressed Excel files. Import a CSV copy instead.");
    }
    const reader = new Blob([bytes]).stream().pipeThrough(stream).getReader();
    const chunks = [];
    let length = 0;
    for (;;) {
      const { value, done } = await reader.read();
      if (done) break;
      length += value.length;
      if (length > file.size) {
        await reader.cancel();
        throw new Error("Invalid Excel file size.");
      }
      chunks.push(value);
    }
    if (length !== file.size) throw new Error("Invalid Excel file size.");
    return decoder.decode(await new Blob(chunks).arrayBuffer());
  };
}

function elements(node, name) {
  return Array.from(node.getElementsByTagNameNS("*", name));
}

function inlineText(node) {
  return elements(node, "t").filter(element => element.parentElement.localName !== "rPh")
    .map(element => element.textContent).join("");
}

function columnIndex(reference) {
  const match = /^([A-Z]{1,3})[1-9][0-9]*$/i.exec(reference ?? "");
  if (!match) throw new Error("The Excel workbook has an invalid cell reference.");
  let index = 0;
  for (const letter of match[1].toUpperCase()) index = index * 26 + letter.charCodeAt(0) - 64;
  if (index > 16384) throw new Error("The Excel workbook has an invalid column.");
  return index - 1;
}

export async function readXlsx(buffer) {
  const entry = archive(buffer);
  const [book, links, shared] = await Promise.all([
    entry("xl/workbook.xml"), entry("xl/_rels/workbook.xml.rels"), entry("xl/sharedStrings.xml")
  ]);
  if (!book || !links) throw new Error("Could not read the Excel workbook metadata.");
  const sheet = elements(parseXml(book), "sheet")[0];
  const id = sheet?.getAttributeNS(OFFICE_RELS, "id") ?? sheet?.getAttribute("r:id");
  const link = elements(parseXml(links), "Relationship").find(node => node.getAttribute("Id") === id);
  const target = link?.getAttribute("Target");
  if (!target || link.getAttribute("TargetMode") === "External") {
    throw new Error("Could not find the first worksheet in this Excel file.");
  }
  const path = new URL(target, "https://workbook.invalid/xl/workbook.xml").pathname.slice(1);
  const worksheet = await entry(path);
  if (!worksheet) throw new Error("Could not read the first worksheet.");
  const strings = shared ? elements(parseXml(shared), "si").map(inlineText) : [];
  return elements(parseXml(worksheet), "row").map(row => {
    const values = [];
    for (const cell of Array.from(row.children).filter(element => element.localName === "c")) {
      const column = cell.hasAttribute("r") ? columnIndex(cell.getAttribute("r")) : values.length;
      const value = elements(cell, "v")[0]?.textContent ?? "";
      const type = cell.getAttribute("t");
      if (type === "s") values[column] = strings[Number(value)] ?? "";
      else if (type === "inlineStr") values[column] = inlineText(cell);
      else values[column] = value;
    }
    return values;
  });
}

function columnName(index) {
  let name = "";
  for (let number = index + 1; number > 0; number = Math.floor((number - 1) / 26)) {
    name = String.fromCharCode(65 + (number - 1) % 26) + name;
  }
  return name;
}

function xmlEscape(value) {
  return value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll("\r", "&#13;");
}

const crcTable = Array.from({ length: 256 }, (_, value) => {
  for (let bit = 0; bit < 8; bit++) {
    value = (value >>> 1) ^ (value & 1 ? 0xedb88320 : 0);
  }
  return value >>> 0;
});

function makeZip(files) {
  const encoder = new TextEncoder();
  const parts = [];
  const directory = [];
  let offset = 0;
  for (const [path, content] of Object.entries(files)) {
    const name = encoder.encode(path);
    const data = encoder.encode(content);
    let crc = 0xffffffff;
    for (const byte of data) crc = (crc >>> 8) ^ crcTable[(crc ^ byte) & 255];
    crc = (crc ^ 0xffffffff) >>> 0;

    const local = new DataView(new ArrayBuffer(30 + name.length));
    local.setUint32(0, ZIP_LOCAL, true);
    local.setUint16(4, 20, true);
    local.setUint32(14, crc, true);
    local.setUint32(18, data.length, true);
    local.setUint32(22, data.length, true);
    local.setUint16(26, name.length, true);
    new Uint8Array(local.buffer).set(name, 30);
    parts.push(local.buffer, data);

    const central = new DataView(new ArrayBuffer(46 + name.length));
    central.setUint32(0, ZIP_CENTRAL, true);
    central.setUint16(4, 20, true);
    central.setUint16(6, 20, true);
    central.setUint32(16, crc, true);
    central.setUint32(20, data.length, true);
    central.setUint32(24, data.length, true);
    central.setUint16(28, name.length, true);
    central.setUint32(42, offset, true);
    new Uint8Array(central.buffer).set(name, 46);
    directory.push(central.buffer);
    offset += local.byteLength + data.length;
  }
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, ZIP_END, true);
  end.setUint16(8, directory.length, true);
  end.setUint16(10, directory.length, true);
  end.setUint32(12, directory.reduce((size, entry) => size + entry.byteLength, 0), true);
  end.setUint32(16, offset, true);
  return new Blob([...parts, ...directory, end.buffer], { type: XLSX_TYPE });
}

export function makeXlsx(rows) {
  const data = rows.map((row, rowIndex) => {
    const number = rowIndex + 1;
    const cells = row.map((field, column) => {
      const ref = columnName(column) + number;
      const value = String(field ?? "");
      if (rowIndex > 0 && column >= 3 && /^\d+(?:\.\d+)?$/.test(value)) {
        return '<c r="' + ref + '"><v>' + value + '</v></c>';
      }
      return '<c r="' + ref + '" t="inlineStr"><is><t xml:space="preserve">' +
        xmlEscape(value) + '</t></is></c>';
    }).join("");
    return '<row r="' + number + '">' + cells + '</row>';
  }).join("");

  return makeZip({
    "[Content_Types].xml": `<Types xmlns="${CONTENT_TYPES}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
    "_rels/.rels": `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${SHEET_NS}" xmlns:r="${OFFICE_RELS}"><sheets><sheet name="Gradebook" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${SHEET_NS}"><sheetData>${data}</sheetData></worksheet>`
  });
}
