// PPTX читается в памяти. Из архива распаковываются только XML презентации,
// самих слайдов, заметок и связей. Для поиска можно отдельно собрать
// цифровые записи без окружающего текста. Пути из файла не возвращаем.
const MiB = 1024 * 1024;
const invalid = "Не удалось прочитать структуру PPTX. Сохраните копию в PowerPoint и выберите её.";
const locked = "Поддерживается только PPTX без пароля. Выберите другой файл.";
const tooLarge = "Слишком сложный PPTX. Разделите презентацию на части и проверьте их отдельно.";

class FileError extends Error {}
function check(ok, message = invalid) {
  if (!ok) throw new FileError(message);
}

const utf8 = new TextDecoder("utf-8", { fatal: true });
const crcTable = Uint32Array.from({ length: 256 }, (_, n) => {
  for (let i = 0; i < 8; i++) n = (n >>> 1) ^ ((n & 1) ? 0xedb88320 : 0);
  return n;
});
function crc32(bytes) {
  let crc = 0xffffffff;
  for (const x of bytes) crc = crcTable[(crc ^ x) & 255] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

async function inflate(data, size) {
  let stream;
  try { stream = new DecompressionStream("deflate-raw"); }
  catch { throw new FileError("Браузер не поддерживает распаковку PPTX. Обновите браузер и повторите проверку."); }
  const reader = new Blob([data]).stream().pipeThrough(stream).getReader();
  const bytes = new Uint8Array(size);
  let offset = 0;
  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      // Размер из оглавления ZIP нельзя считать гарантией.
      check(offset + value.length <= size);
      bytes.set(value, offset);
      offset += value.length;
    }
  } finally {
    await reader.cancel().catch(() => {});
  }
  check(offset === size);
  return bytes;
}

function archive(buffer) {
  const view = new DataView(buffer);
  const u16 = i => view.getUint16(i, true);
  const u32 = i => view.getUint32(i, true);
  check(buffer.byteLength >= 22);
  check(u32(0) !== 0xe011cfd0, "Это старый формат Office или файл под паролем. Выберите обычный PPTX без пароля.");
  check(u32(0) === 0x04034b50, "Выберите файл PowerPoint в формате PPTX.");
  let end = buffer.byteLength - 22;
  const start = Math.max(0, end - 65535);
  while (end >= start && !(u32(end) === 0x06054b50 && end + 22 + u16(end + 20) === buffer.byteLength)) end--;
  check(end >= start);
  const count = u16(end + 10);
  const directory = u32(end + 16);
  check(count <= 8000, tooLarge);
  check(!u32(end + 4) && u16(end + 8) === count && directory + u32(end + 12) === end);

  const entries = new Map();
  let pos = directory;
  for (let i = 0; i < count; i++) {
    check(pos + 46 <= end && u32(pos) === 0x02014b50);
    check(!(u16(pos + 8) & 0x2041), locked);
    const length = u16(pos + 28);
    const next = pos + 46 + length + u16(pos + 30) + u16(pos + 32);
    check(length && length <= 1024 && next <= end && !u16(pos + 34));
    const name = utf8.decode(new Uint8Array(buffer, pos + 46, length));
    check(!entries.has(name));
    entries.set(name, pos);
    pos = next;
  }
  check(pos === end && entries.has("ppt/presentation.xml"), "В файле нет презентации PowerPoint. Выберите PPTX.");

  let remaining = 40 * MiB;
  return async function xml(path, optional = false) {
    const entry = entries.get(path);
    if (entry === undefined && optional) return null;
    check(entry !== undefined);
    const local = u32(entry + 42);
    check(local + 30 <= directory && u32(local) === 0x04034b50);
    check(!(u16(local + 6) & 0x2041), locked);
    const method = u16(entry + 10);
    const packed = u32(entry + 20);
    const size = u32(entry + 24);
    check(size <= 4 * MiB && packed <= 5 * MiB && size <= remaining, tooLarge);
    remaining -= size;
    const length = u16(local + 26);
    const offset = local + 30 + length + u16(local + 28);
    check(offset + packed <= directory && method === u16(local + 8));
    check(length === u16(entry + 28) && utf8.decode(new Uint8Array(buffer, local + 30, length)) === path);
    check(method === 8 || (method === 0 && packed === size));
    const data = new Uint8Array(buffer, offset, packed);
    const bytes = method === 8 ? await inflate(data, size) : data;
    check(crc32(bytes) === u32(entry + 16));
    const text = utf8.decode(bytes);
    check(!/<!DOCTYPE|<!ENTITY|<\?xml-stylesheet/i.test(text));
    const doc = new DOMParser().parseFromString(text, "application/xml");
    check(doc.documentElement && !doc.getElementsByTagNameNS("*", "parsererror").length);
    return doc.documentElement;
  };
}

const p = ["http://schemas.openxmlformats.org/presentationml/2006/main", "http://purl.oclc.org/ooxml/presentationml/main"];
const a = ["http://schemas.openxmlformats.org/drawingml/2006/main", "http://purl.oclc.org/ooxml/drawingml/main"];
const c = ["http://schemas.openxmlformats.org/drawingml/2006/chart", "http://purl.oclc.org/ooxml/drawingml/chart",
  "http://schemas.microsoft.com/office/drawing/2014/chartex"];
const r = ["http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships"];
const rels = ["http://schemas.openxmlformats.org/package/2006/relationships"];
const mc = ["http://schemas.openxmlformats.org/markup-compatibility/2006"];

const is = (e, ns, name) => e?.localName === name && ns.includes(e.namespaceURI);
const children = e => Array.from(e?.childNodes ?? []).filter(node => node.nodeType === 1);
const child = (e, ns, name) => children(e).find(node => is(node, ns, name));
const folder = path => path.slice(0, path.lastIndexOf("/") + 1);

// Цели связей — только пути внутри ZIP. Даже ссылки на изображения не открываем.
function resolvePart(source, target) {
  check(target && target.length <= 2048);
  const path = decodeURIComponent(target);
  check(!/[:\\\0?#]/.test(path) && !path.startsWith("//"));
  const parts = path.startsWith("/") ? [] : folder(source).split("/").filter(Boolean);
  for (const part of path.split("/")) {
    if (!part || part === ".") continue;
    if (part === "..") check(parts.pop());
    else parts.push(part);
  }
  check(parts.length && parts.at(-1).endsWith(".xml"));
  return parts.join("/");
}

async function relationships(xml, source, kind) {
  const dir = folder(source);
  const root = await xml(dir + "_rels/" + source.slice(dir.length) + ".rels", kind === "notesSlide");
  const results = new Map();
  if (!root) return results;
  check(is(root, rels, "Relationships"));
  for (const rel of children(root)) {
    if (!is(rel, rels, "Relationship")) continue;
    if (!r.some(ns => rel.getAttribute("Type") === ns + "/" + kind)) continue;
    const id = rel.getAttribute("Id");
    check(id && !results.has(id) && (!rel.hasAttribute("TargetMode") || rel.getAttribute("TargetMode") === "Internal"));
    results.set(id, resolvePart(source, rel.getAttribute("Target")));
  }
  return results;
}

// Вложенные группы допустимы. У AlternateContent две версии одного объекта,
// поэтому считаем только первую основную ветвь или единственную запасную.
function objects(root) {
  const tree = child(child(root, p, "cSld"), p, "spTree");
  check(tree);
  const pending = children(tree), found = [];
  while (pending.length) {
    const item = pending.pop();
    if (is(item, p, "grpSp")) {
      for (const e of children(item)) pending.push(e);
    } else if (is(item, mc, "AlternateContent")) {
      for (const e of children(child(item, mc, "Choice") || child(item, mc, "Fallback"))) pending.push(e);
    } else {
      found.push(item);
    }
  }
  return found;
}

// Пробел в числе может быть обычным, тонким или неразрывным.
// Строки разных ячеек и абзацев не должны склеиваться в одно число.
const groups = /\d{1,3}(?:[ \u00a0\u2009\u202f]\d{3}(?!\d))+(?:[.,]\d+)?|\d+(?:[.,]\d+)?/g;
function key(s) {
  return s.replace(/[ \u00a0\u2009\u202f]/g, "").replace(",", ".");
}

export function numberKey(input) {
  const value = input.trim();
  const match = value.match(groups);
  return match?.[0] === value ? key(value) : "";
}

function readNumbers(body, target, budget, notes = false) {
  if (!body || !target) return;
  for (const para of children(body)) {
    if (!is(para, a, "p")) continue;
    const text = children(para).map(run => {
      if (is(run, a, "r") || (!notes && is(run, a, "fld"))) return child(run, a, "t")?.textContent ?? "";
      return "\n";
    }).join("").replace(/[\u200b\u2060\ufeff]/g, "");
    for (const [token] of text.matchAll(groups)) {
      if (token.length > 48) continue;
      if (--budget.left < 0) return;
      target.add(key(token));
    }
  }
}

function hasText(shape, notes = false, target, budget) {
  if (!is(shape, p, "sp")) return false;
  if (notes) {
    const ph = child(child(child(shape, p, "nvSpPr"), p, "nvPr"), p, "ph");
    if (ph && ph.getAttribute("type") !== "body") return false;
  }
  const body = child(shape, p, "txBody");
  if (!body) return false;
  const runs = Array.from(body.getElementsByTagNameNS("*", "t"))
    .filter(t => is(t, a, "t") && !(notes && is(t.parentNode, a, "fld")));
  const text = runs.map(t => t.textContent).join("").replace(/[\u200b\u2060\ufeff]/g, "").trim();
  if (!text || (notes && /^(?:click to add notes|щ[её]лкните,? чтобы добавить заметки|заметки к слайду)$/i.test(text))) return false;
  readNumbers(body, target, budget, notes);
  return true;
}

async function inspectSlide(xml, path, number, budget) {
  const slide = await xml(path);
  check(is(slide, p, "sld"));
  const result = { number, text: 0, tables: 0, charts: 0, pictures: 0, notes: false,
    hidden: /^(?:0|false|off)$/i.test(slide.getAttribute("show")) };
  const numbers = budget && {text: new Set(), table: new Set(), notes: new Set()};
  if (numbers) result.numbers = numbers;
  for (const shape of objects(slide)) {
    if (hasText(shape, false, numbers?.text, budget)) result.text++;
    else if (is(shape, p, "pic")) result.pictures++;
    else if (is(shape, p, "graphicFrame")) {
      const content = child(child(shape, a, "graphic"), a, "graphicData");
      const table = child(content, a, "tbl");
      if (table) {
        result.tables++;
        if (numbers) {
          for (const cell of table.getElementsByTagNameNS("*", "tc")) {
            if (is(cell, a, "tc")) readNumbers(child(cell, a, "txBody"), numbers.table, budget);
          }
        }
      }
      if (child(content, c, "chart")) result.charts++;
    }
  }
  const parts = await relationships(xml, path, "notesSlide");
  check(parts.size <= 1);
  if (parts.size) {
    const notes = await xml(parts.values().next().value);
    check(is(notes, p, "notes"));
    for (const shape of objects(notes)) {
      if (hasText(shape, true, numbers?.notes, budget)) result.notes = true;
    }
  }
  return result;
}

/** @param {Blob} file Локальный файл PPTX, до 40 МиБ и 200 слайдов. */
export async function inspectPptx(file, {withNumbers = false} = {}) {
  try {
    check(file?.size && typeof file.arrayBuffer === "function", "Выберите непустой файл PPTX.");
    check(file.size <= 40 * MiB, "Выберите PPTX размером до 40 МиБ.");
    const xml = archive(await file.arrayBuffer());
    const main = "ppt/presentation.xml";
    const presentation = await xml(main);
    check(is(presentation, p, "presentation"));
    const list = children(child(presentation, p, "sldIdLst")).filter(e => is(e, p, "sldId"));
    check(list.length, "В презентации нет слайдов.");
    check(list.length <= 200, "Выберите презентацию, в которой не больше 200 слайдов.");
    const targets = await relationships(xml, main, "slide");
    const slides = [];
    const budget = withNumbers ? {left: 100000} : null;
    for (const item of list) {
      const id = r.map(ns => item.getAttributeNS(ns, "id")).find(Boolean);
      const path = targets.get(id);
      check(path && targets.delete(id));
      slides.push(await inspectSlide(xml, path, slides.length + 1, budget));
    }
    if (budget && budget.left < 0) for (const s of slides) delete s.numbers;
    return slides;
  } catch (error) {
    // Не показываем ни фрагментов содержимого, ни путей из файла.
    throw error instanceof FileError ? error : new FileError(invalid);
  }
}
