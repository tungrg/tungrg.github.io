import {
  MAX_FILE_BYTES, addComponent, addStudent, applyImport, components, exampleGradebook,
  exportRows, gradeValue, grades, normalizeGrade, readGradebook, rollKey, setGrade,
  setText, students, text, writeGradebook
} from "./gradebook.js";
import { makeCsv, makeXlsx, parseCsv, readXlsx } from "./spreadsheets.js";

const get = id => document.getElementById(id);
let book;
let filename;
let dirty = false;
let openRequest = 0;

function activeClass() {
  return book.classes[Number(get("class-select").value)];
}

function className(group) {
  return [text(group, "Subject"), text(group, "Class")].filter(Boolean).join(" · ") || "Unnamed class";
}

function showNotice(message = "", error = false) {
  const notice = get("notice");
  notice.textContent = message;
  notice.hidden = !message;
  notice.classList.toggle("error", error);
}

function markDirty() {
  dirty = true;
  get("save-state").textContent = "Unsaved changes";
}

function loadBook(next, name) {
  book = next;
  filename = name;
  dirty = false;
  get("class-select").replaceChildren(...book.classes.map((group, index) => new Option(className(group), index)));
  get("merge").checked = false;
  get("merge").disabled = book.classes.length < 2;
  get("search").value = "";
  get("filename").textContent = filename;
  get("semester").textContent = text(book.document.documentElement, "Semester");
  get("save-state").textContent = "Ready to edit";
  get("welcome").hidden = true;
  get("editor").hidden = false;
  get("open-again").hidden = false;
  get("save").hidden = false;
  showNotice();
  render();
}

async function openFile(file) {
  const request = ++openRequest;
  try {
    if (file.size > MAX_FILE_BYTES) throw new Error("Choose a gradebook smaller than 16 MB.");
    const next = readGradebook(new Uint8Array(await file.arrayBuffer()));
    if (request !== openRequest || (dirty && !confirm("Discard the unsaved changes in this gradebook?"))) return;
    loadBook(next, file.name);
  } catch (error) {
    if (request === openRequest) showNotice(error.message, true);
  }
}

function cell(value, tag = "td", className = "") {
  const node = document.createElement(tag);
  node.textContent = value;
  node.className = className;
  if (tag === "th") node.scope = "col";
  return node;
}

function editCell(student, label, value, className, commit) {
  const td = cell("");
  const input = document.createElement("input");
  input.type = "text";
  input.className = "cell " + className;
  input.setAttribute("aria-label", label + " for " + text(student, "Roll"));
  if (className === "grade") input.inputMode = "decimal";
  input.value = value;
  input.addEventListener("change", () => {
    try {
      input.value = commit(input.value);
      value = input.value;
      showNotice();
      markDirty();
    } catch (error) {
      input.value = value;
      showNotice(error.message, true);
    }
  });
  input.addEventListener("keydown", event => {
    if (event.key === "Enter") input.blur();
  });
  td.append(input);
  return td;
}

function requiredText(value, label) {
  const trimmed = value.trim();
  if (!trimmed) throw new Error("Enter " + label + ".");
  return trimmed;
}

function editRoll(group, student, value) {
  const roll = requiredText(value, "a roll number");
  if (students(group).some(other => other !== student && rollKey(text(other, "Roll")) === rollKey(roll))) {
    throw new Error("This class already contains that roll number.");
  }
  setText(student, "Roll", roll);
  return roll;
}

function render() {
  const selected = activeClass();
  const combined = get("merge").checked;
  const groups = combined ? book.classes : [selected];
  const columns = new Map(groups.map(group => [group, components(group)]));
  const names = [...new Set([...columns.values()].flat())];
  const query = get("search").value.trim().toLocaleLowerCase();
  const rows = groups.flatMap(group => students(group).map(student => ({ group, student })));
  const visible = rows.filter(({ student }) =>
    (text(student, "Name") + " " + text(student, "Roll")).toLocaleLowerCase().includes(query)
  );
  get("class-title").textContent = combined ? "All classes" : className(selected);
  get("class-select").disabled = combined;
  get("class-actions").hidden = combined;
  get("merge-note").hidden = !combined;
  get("student-count").textContent = visible.length + " of " + rows.length + " students";
  const heads = [...(combined ? ["Class"] : []), "Roll", "Student", "Comment"];
  const header = document.createElement("tr");
  header.append(...heads.map(label => cell(label, "th")), ...names.map(name => cell(name, "th", "grade-head")));
  get("table-head").replaceChildren(header);

  const fragment = document.createDocumentFragment();
  for (const { group, student } of visible) {
    const row = fragment.appendChild(document.createElement("tr"));
    if (combined) row.append(cell(className(group)));
    row.append(
      editCell(student, "Roll", text(student, "Roll"), "roll", value => editRoll(group, student, value)),
      editCell(student, "Student name", text(student, "Name"), "student-name", value => {
        const name = requiredText(value, "a student name");
        setText(student, "Name", name);
        return name;
      }),
      editCell(student, "Comment", text(student, "Comment"), "comment", value => {
        setText(student, "Comment", value);
        return value;
      })
    );
    const marks = grades(student);
    const available = columns.get(group);
    for (const name of names) {
      if (!available.includes(name)) {
        const absent = cell("—", "td", "absent");
        absent.title = "Grade column unavailable in this class";
        row.append(absent);
        continue;
      }
      row.append(editCell(student, name, gradeValue(marks.get(name)), "grade", value => {
        const grade = normalizeGrade(value, name);
        setGrade(student, name, grade);
        return grade;
      }));
    }
  }
  if (!visible.length) {
    const row = fragment.appendChild(document.createElement("tr"));
    const empty = row.appendChild(cell(rows.length ? "No students match your search." : "This class has no students."));
    empty.colSpan = heads.length + names.length;
  }
  get("table-body").replaceChildren(fragment);
  const clearColumn = get("clear-column");
  const previous = clearColumn.value;
  const selectedColumns = columns.get(selected) ?? [];
  clearColumn.replaceChildren(...selectedColumns.map(name => new Option(name, name)));
  if (selectedColumns.includes(previous)) clearColumn.value = previous;
  clearColumn.disabled = !selectedColumns.length;
  get("clear").disabled = !selectedColumns.length;
}

function download(data, name, type) {
  const blob = data instanceof Blob ? data : new Blob([data], { type });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function basename() {
  return filename.replace(/\.(?:fg|xml)$/i, "");
}

function saveGradebook() {
  try {
    download(writeGradebook(book), basename() + ".fg", "text/plain;charset=utf-8");
    dirty = false;
    get("save-state").textContent = "Download started";
  } catch (error) {
    showNotice(error.message, true);
  }
}

function exportSpreadsheet(kind) {
  const group = activeClass();
  const name = (basename() + "-" + (text(group, "Class") || "class")).replace(/[\\/:*?"<>|]/g, "-");
  const rows = exportRows(group);
  if (kind === "csv") download(makeCsv(rows), name + ".csv", "text/csv;charset=utf-8");
  else download(makeXlsx(rows), name + ".xlsx");
}

function startDialog(id) {
  const dialog = get(id);
  dialog.querySelector("form").reset();
  dialog.querySelector(".form-error").textContent = "";
  dialog.showModal();
}

function submitDialog(event, submit) {
  event.preventDefault();
  const form = event.target;
  const error = form.querySelector(".form-error");
  error.textContent = "";
  try {
    submit(activeClass());
    form.closest("dialog").close();
    showNotice();
    markDirty();
    render();
  } catch (issue) {
    error.textContent = issue.message;
  }
}

get("choose").addEventListener("click", () => get("open-file").click());
get("open-again").addEventListener("click", () => get("open-file").click());
get("open-file").addEventListener("change", ({ target }) => {
  if (target.files[0]) openFile(target.files[0]);
  target.value = "";
});
get("example").addEventListener("click", () => {
  openRequest++;
  loadBook(exampleGradebook(), "Example gradebook.fg");
});

const drop = get("drop-zone");
drop.addEventListener("dragover", event => {
  event.preventDefault();
  drop.classList.add("dragging");
});
drop.addEventListener("dragleave", event => {
  if (!drop.contains(event.relatedTarget)) drop.classList.remove("dragging");
});
drop.addEventListener("drop", event => {
  event.preventDefault();
  drop.classList.remove("dragging");
  if (event.dataTransfer.files[0]) openFile(event.dataTransfer.files[0]);
});
window.addEventListener("dragover", event => {
  if (event.dataTransfer.types.includes("Files")) event.preventDefault();
});
window.addEventListener("drop", event => {
  if (event.dataTransfer.files.length) event.preventDefault();
});
window.addEventListener("beforeunload", event => {
  if (dirty) {
    event.preventDefault();
    event.returnValue = "";
  }
});

get("save").addEventListener("click", saveGradebook);
get("class-select").addEventListener("change", render);
get("merge").addEventListener("change", render);
get("search").addEventListener("input", render);
get("csv").addEventListener("click", () => exportSpreadsheet("csv"));
get("xlsx").addEventListener("click", () => exportSpreadsheet("xlsx"));
get("add-student").addEventListener("click", () => startDialog("student-dialog"));
get("add-column").addEventListener("click", () => startDialog("column-dialog"));
get("import").addEventListener("click", () => startDialog("import-dialog"));
document.querySelectorAll("[data-cancel]").forEach(button => {
  button.addEventListener("click", () => button.closest("dialog").close());
});
get("student-form").addEventListener("submit", event => submitDialog(event, group => {
  const roll = requiredText(get("roll").value, "a roll number");
  const name = requiredText(get("name").value, "a student name");
  if (students(group).some(student => rollKey(text(student, "Roll")) === rollKey(roll))) {
    throw new Error("This class already contains that roll number.");
  }
  addStudent(group, roll, name);
}));
get("column-form").addEventListener("submit", event => submitDialog(event, group => {
  const name = requiredText(get("column").value, "a column name");
  if (components(group).some(column => column.toLowerCase() === name.toLowerCase())) {
    throw new Error("This class already contains that grade column.");
  }
  if (["roll", "roll number", "student id", "student", "name", "student name", "comment"].includes(name.toLowerCase())) {
    throw new Error("Choose a name other than a student information column.");
  }
  addComponent(group, name);
}));
get("import-form").addEventListener("submit", async event => {
  event.preventDefault();
  const form = event.target;
  const dialog = form.closest("dialog");
  const group = activeClass();
  const file = get("import-file").files[0];
  const submit = get("import-submit");
  submit.disabled = true;
  try {
    if (file.size > MAX_FILE_BYTES) throw new Error("Choose a spreadsheet smaller than 16 MB.");
    const rows = /\.xlsx$/i.test(file.name)
      ? await readXlsx(await file.arrayBuffer())
      : parseCsv(await file.text());
    if (!dialog.open || get("import-file").files[0] !== file || group !== activeClass()) return;
    const count = applyImport(group, rows);
    dialog.close();
    showNotice("Imported " + count + (count === 1 ? " student." : " students."));
    markDirty();
    render();
  } catch (error) {
    form.querySelector(".form-error").textContent = error.message;
  } finally {
    submit.disabled = false;
  }
});
get("clear").addEventListener("click", () => {
  const name = get("clear-column").value;
  const group = activeClass();
  if (!name || !confirm("Clear all marks in " + name + " for " + className(group) + "?")) return;
  for (const student of students(group)) {
    if (grades(student).has(name)) setGrade(student, name, "");
  }
  showNotice();
  markDirty();
  render();
});
