const XSI = "http://www.w3.org/2001/XMLSchema-instance";
export const MAX_FILE_BYTES = 16 * 1024 * 1024;

export function children(element, name) {
  return Array.from(element?.children ?? []).filter(child =>
    child.localName === name && child.namespaceURI === element.namespaceURI
  );
}

export function first(element, name) {
  return children(element, name)[0];
}

export function text(element, name) {
  return first(element, name)?.textContent ?? "";
}

export function parseXml(source) {
  const document = new DOMParser().parseFromString(source, "application/xml");
  if (document.doctype || document.querySelector("parsererror")) {
    throw new Error("The file contains invalid or unsupported XML.");
  }
  return document;
}

function readXml(document) {
  const root = document.documentElement;
  if (root.localName !== "TeacherGrade") {
    throw new Error("This is not a FuGrade gradebook.");
  }
  if (Array.from(root.children).some(node =>
    node.localName.toLowerCase() === "password" && node.textContent.trim()
  )) {
    throw new Error("This gradebook is password-protected. The web editor accepts unprotected gradebooks.");
  }
  const classes = children(first(root, "SubjectClassGrades"), "SubjectClassGrade");
  if (!classes.length) {
    throw new Error("This gradebook has no classes to edit.");
  }
  return { document, classes };
}

function decodeXmlBytes(bytes) {
  const utf16 = bytes[0] === 255 && bytes[1] === 254 ? "utf-16le"
    : bytes[0] === 254 && bytes[1] === 255 ? "utf-16be"
    : "utf-8";
  return new TextDecoder(utf16, { fatal: true }).decode(bytes);
}

export function readGradebook(bytes) {
  const source = decodeXmlBytes(bytes).trim();
  if (source.startsWith("<")) {
    return readXml(parseXml(source));
  }
  // The legacy web editor writes a text representation with one hex byte per token.
  if (!source || /[^\da-f \t\r\n]|[\da-f]{3}|(?:^|[ \t\r\n])[\da-f](?=[ \t\r\n]|$)/i.test(source)) {
    throw new Error("Choose a valid FuGrade .fg or XML gradebook.");
  }
  const result = new Uint8Array((source.length + 1) / 3);
  const tokens = source.matchAll(/[\da-f]{2}/gi);
  let length = 0;
  for (const token of tokens) {
    result[length++] = Number.parseInt(token[0], 16);
  }
  return readXml(parseXml(decodeXmlBytes(result.subarray(0, length))));
}

export function writeGradebook(book) {
  // Serializing the document element preserves unknown fields and existing whitespace.
  const xml = new XMLSerializer().serializeToString(book.document.documentElement);
  const bytes = new TextEncoder().encode('<?xml version="1.0" encoding="utf-8"?>\n' + xml);
  const hex = Array.from({ length: 256 }, (_, value) => value.toString(16).padStart(2, "0"));
  const lines = [];
  for (let offset = 0; offset < bytes.length; offset += 16384) {
    lines.push(Array.from(bytes.subarray(offset, offset + 16384), value => hex[value]).join(" "));
  }
  return lines.join(" ");
}

function append(parent, name, value) {
  const qualifiedName = parent.prefix ? parent.prefix + ":" + name : name;
  const element = parent.ownerDocument.createElementNS(parent.namespaceURI, qualifiedName);
  if (value !== undefined) element.textContent = value;
  return parent.appendChild(element);
}

function ensure(parent, name) {
  return first(parent, name) ?? append(parent, name);
}

export function setText(parent, name, value) {
  ensure(parent, name).textContent = value;
}

export function students(group) {
  return children(first(group, "Students"), "Student");
}

export function grades(student) {
  return new Map(children(first(student, "Grades"), "GradeComponent").map(component =>
    [text(component, "Component"), component]
  ));
}

export function components(group) {
  const names = new Set(children(first(group, "Components"), "string").map(node => node.textContent));
  for (const student of students(group)) {
    for (const name of grades(student).keys()) names.add(name);
  }
  names.delete("");
  return [...names];
}

export function gradeValue(component) {
  const grade = first(component, "Grade");
  return ["true", "1"].includes(grade?.getAttributeNS(XSI, "nil")) ? "" : grade?.textContent ?? "";
}

export function normalizeGrade(raw, name) {
  const value = String(raw ?? "").trim();
  if (!value) return "";
  if (name.toLowerCase() === "status") {
    if (value === "0" || value === "1") return value;
    throw new Error("Enter 0 for fail, 1 for pass, or leave the status blank.");
  }
  const decimal = value.replace(",", ".");
  if (!/^(?:\d+(?:\.\d+)?|\.\d+)$/.test(decimal) || Number(decimal) > 10) {
    throw new Error("Enter a grade from 0 to 10 or leave it blank.");
  }
  return decimal.startsWith(".") ? "0" + decimal : decimal;
}

export function setGrade(student, name, value) {
  const list = ensure(student, "Grades");
  let component = grades(student).get(name);
  if (!component) {
    component = append(list, "GradeComponent");
    append(component, "Component", name);
  }
  const grade = ensure(component, "Grade");
  if (value === "") grade.setAttributeNS(XSI, "xsi:nil", "true");
  else grade.removeAttributeNS(XSI, "nil");
  grade.textContent = value;
}

export function addComponent(group, name) {
  append(ensure(group, "Components"), "string", name);
  for (const student of students(group)) setGrade(student, name, "");
}

export function rollKey(value) {
  return value.trim().toUpperCase();
}

export function addStudent(group, roll, name, names = components(group)) {
  const student = append(ensure(group, "Students"), "Student");
  append(student, "Roll", roll);
  append(student, "Name", name);
  append(student, "Grades");
  for (const component of names) setGrade(student, component, "");
  return student;
}

export function applyImport(group, rows) {
  if (rows.length < 2) throw new Error("Include a header and at least one student row.");
  const headers = Array.from(rows[0], cell => String(cell ?? "").trim());
  const keys = headers.map(name => name.toLowerCase());
  const nonempty = keys.filter(Boolean);
  if (new Set(nonempty).size !== nonempty.length) throw new Error("Column headers must be unique.");
  const rollColumn = keys.findIndex(name => ["roll", "roll number", "student id"].includes(name));
  const nameColumn = keys.findIndex(name => ["student", "name", "student name"].includes(name));
  const commentColumn = keys.indexOf("comment");
  if (rollColumn < 0 || nameColumn < 0) throw new Error("Include Roll and Student columns.");
  const existingNames = components(group);
  const existingByName = new Map(existingNames.map(name => [name.toLowerCase(), name]));
  const columns = headers.flatMap((name, index) =>
    name && ![rollColumn, nameColumn, commentColumn].includes(index)
      ? [{ name: existingByName.get(keys[index]) ?? name, index }]
      : []
  );
  const seen = new Set();
  const updates = [];
  for (const row of rows.slice(1)) {
    if (!row.some(value => String(value ?? "").trim())) continue;
    const roll = String(row[rollColumn] ?? "").trim();
    const name = String(row[nameColumn] ?? "").trim();
    const key = rollKey(roll);
    if (!key || !name) throw new Error("Every imported row needs a roll number and a student name.");
    if (seen.has(key)) throw new Error("The spreadsheet contains duplicate roll number " + roll + ".");
    seen.add(key);
    const marks = columns.map(column => {
      try {
        return normalizeGrade(row[column.index], column.name);
      } catch (error) {
        throw new Error(column.name + " for " + roll + ". " + error.message);
      }
    });
    updates.push({ roll, name, key, comment: row[commentColumn] ?? "", marks });
  }
  if (!updates.length) throw new Error("No students to import.");

  const roster = new Map();
  for (const student of students(group)) {
    const key = rollKey(text(student, "Roll"));
    if (seen.has(key) && roster.has(key)) {
      throw new Error("The gradebook has more than one student with roll number " + key + ".");
    }
    roster.set(key, student);
  }
  for (const column of columns) {
    if (!existingNames.includes(column.name)) addComponent(group, column.name);
  }
  const names = components(group);
  for (const update of updates) {
    const student = roster.get(update.key) ?? addStudent(group, update.roll, update.name, names);
    setText(student, "Name", update.name);
    if (commentColumn >= 0) setText(student, "Comment", update.comment);
    columns.forEach((column, index) => setGrade(student, column.name, update.marks[index]));
  }
  return updates.length;
}

export function exportRows(group) {
  const names = components(group);
  return [
    ["Roll", "Student", "Comment", ...names],
    ...students(group).map(student => {
      const marks = grades(student);
      return [text(student, "Roll"), text(student, "Name"), text(student, "Comment"),
        ...names.map(name => gradeValue(marks.get(name)))];
    })
  ];
}

export function exampleGradebook() {
  const xml = '<TeacherGrade><Semester>Example semester</Semester><SubjectClassGrades>' +
    '<SubjectClassGrade><Subject>Web Development</Subject><Class>WD-01</Class></SubjectClassGrade>' +
    '<SubjectClassGrade><Subject>Programming</Subject><Class>CS-02</Class></SubjectClassGrade>' +
    '</SubjectClassGrades></TeacherGrade>';
  const book = readXml(parseXml(xml));
  applyImport(book.classes[0], [
    ["Roll", "Student", "Comment", "Lab 1", "Lab 2", "Final", "Status"],
    ["DEMO01", "Linh Nguyen", "Good progress", "9", "8.5", "9", "1"],
    ["DEMO02", "Alex Rivera", "", "7.5", "8", "8", "1"],
    ["DEMO03", "Sam Lee", "", "8", "9", "", ""]
  ]);
  applyImport(book.classes[1], [
    ["Roll", "Student", "Project"],
    ["DEMO04", "Mina Park", "9"]
  ]);
  return book;
}
