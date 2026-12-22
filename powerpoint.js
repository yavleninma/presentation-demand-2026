import { inspectPptx, numberKey } from "./pptx-reader.js?v=3";

const el = id => document.getElementById(id);
const columns = ["Слайд", "Текст", "Таблицы", "Диаграммы", "Картинки", "Заметки"];
const needCheck = s => s.pictures > 0 && !s.tables && !s.charts && !s.text;
const test = {
  all: () => true,
  tables: s => s.tables > 0,
  noNotes: s => !s.notes,
  check: needCheck,
};
let slides = [];

function node(tag, value, parent) {
  const n = document.createElement(tag);
  if (value !== null) n.textContent = String(value);
  parent.append(n);
  return n;
}

function show(filter) {
  const list = slides.filter(test[filter]);
  for (const button of el("filters").querySelectorAll("button")) {
    button.setAttribute("aria-pressed", String(button.dataset.show === filter));
  }
  const holder = el("rows");
  holder.replaceChildren();
  holder.scrollTop = 0;
  holder.removeAttribute("tabindex");
  el("count").textContent = list.length
    ? "Показано слайдов — " + list.length + " из " + slides.length
    : "Таких слайдов нет. Выберите другой фильтр.";
  if (!list.length) return;
  const table = node("table", null, holder);
  table.setAttribute("aria-label", "Объекты PowerPoint по слайдам");
  const head = node("tr", null, node("thead", null, table));
  for (const name of columns) node("th", name, head).scope = "col";
  const body = node("tbody", null, table);
  for (const s of list) {
    const row = node("tr", null, body);
    node("th", "№ " + s.number + (s.hidden ? " · скрыт" : ""), row).scope = "row";
    [s.text, s.tables, s.charts, s.pictures, s.notes ? "Есть" : "Нет"].forEach((v, i) => {
      const cell = node("td", v, row);
      cell.dataset.label = columns[i + 1];
      if (i === 1 && s.tables > 0) cell.className = "hit";
    });
  }
  if (holder.scrollHeight > holder.clientHeight) holder.tabIndex = 0;
}

function findNumber() {
  const input = el("number");
  const out = el("matches");
  out.textContent = "";
  out.removeAttribute("tabindex");
  out.scrollTop = 0;
  if (!slides.length) return;
  if (!slides[0].numbers) {
    out.textContent = "В файле больше 100 000 чисел. Для поиска выберите часть презентации.";
    return;
  }
  if (!input.value.trim()) return;
  const key = numberKey(input.value);
  if (!key) {
    out.textContent = "Введите одно число без знака и единиц измерения.";
    return;
  }
  const hits = [];
  for (const s of slides) {
    const where = [];
    if (s.numbers.text.has(key)) where.push("текст");
    if (s.numbers.table.has(key)) where.push("таблица");
    if (s.numbers.notes.has(key)) where.push("заметки");
    if (where.length) hits.push("№ " + s.number + (s.hidden ? " (скрыт)" : "") + " — " + where.join(", "));
  }
  out.textContent = hits.length ? hits.join(". ") + "." : "В тексте, таблицах и заметках совпадений нет. Проверьте единицы и округление.";
  if (out.scrollHeight > out.clientHeight) out.tabIndex = 0;
}

function render(demo) {
  const tables = slides.filter(test.tables);
  const drawings = slides.filter(needCheck);
  el("resultTitle").textContent = demo === "word" ? "Занятие по инструкции Word" :
    demo === "pdf" ? "Две страницы из PDF" : demo ? "Отчёт с таблицей" : "Ваш PPTX";
  el("totals").textContent = "Всего слайдов — " + slides.length +
    ". С таблицами — " + tables.length + ". С заметками — " + slides.filter(s => s.notes).length + ".";
  const parts = [];
  if (tables.length) {
    parts.push("На слайде № " + tables[0].number + " есть таблица PowerPoint. Откройте копию и попробуйте изменить " +
      (demo ? "план за июнь с 1 450 на 1 460." : "содержимое одной ячейки."));
  } else {
    parts.push("Таблиц PowerPoint не найдено. Если на слайде видны строки и столбцы, проверьте, можно ли поставить курсор в отдельную ячейку.");
  }
  if (drawings.length) parts.push("Начните проверку картинок со слайда № " + drawings[0].number +
    ". Есть изображение, но текстовых фигур, таблиц и диаграмм не найдено.");
  if (demo === "pdf" && drawings.length === 2 && !tables.length) {
    parts.length = 0;
    parts.push("Обе страницы — картинки. План за июнь виден на первом слайде, но курсор в ячейку поставить нельзя. Откройте заметки к слайду, чтобы скопировать число.");
  }
  if (demo === "word") {
    parts.length = 0;
    parts.push("На пятом слайде порог 100 000 должен остаться в заметках. Введите 99 000 и проверьте, видна ли слушателям сумма из вопроса.");
  }
  el("compareFiles").hidden = !demo || demo === "word";
  el("advice").textContent = parts.join(" ");
  el("results").hidden = false;
  el("number").disabled = !slides[0].numbers;
  el("number").value = demo === "word" ? "100 000" : demo ? "1 450" : "";
  findNumber();
  show("all");
  el("resultTitle").focus({preventScroll: true});
  el("results").scrollIntoView({block: "start"});
}

function clear() {
  slides = [];
  el("number").value = "";
  findNumber();
  el("pick").value = "";
  el("results").hidden = true;
  el("rows").replaceChildren();
  for (const id of ["totals", "advice", "count", "status"]) el(id).textContent = "";
  el("status").className = "";
}

async function run(file, demo) {
  clear();
  const status = el("status");
  const controls = [el("try"), el("choose"), el("pdfDemo"), el("tableDemo"), el("wordDemo")];
  for (const b of controls) b.disabled = true;
  status.textContent = "Читаем структуру слайдов…";
  try {
    if (demo) {
      try {
        const example = {pdf: "quarter-review", table: "otchet-po-zametkam", word: "soglasovanie-scheta"}[demo];
        const response = await fetch("./" + example + ".pptx", {credentials:"omit", signal:AbortSignal.timeout(18000)});
        if (!response.ok) throw Error();
        file = await response.blob();
      } catch {
        throw Error("Не получилось открыть пример. Скачайте учебный PPTX ниже и выберите его с устройства.");
      }
    } else if (!/\.pptx$/i.test(file.name)) {
      throw Error("Выберите презентацию с расширением .pptx. Старый файл .ppt сохраните в PowerPoint как .pptx.");
    }
    slides = await inspectPptx(file, {withNumbers: true});
    status.textContent = "";
    render(demo);
  } catch (error) {
    status.className = "error";
    status.textContent = error.message;
    if (demo) status.scrollIntoView({block:"center"});
  } finally {
    for (const b of controls) b.disabled = false;
  }
}

el("clear").onclick = () => { clear(); el("choose").focus(); };
el("choose").onclick = () => el("pick").click();
el("pick").onchange = event => {
  const file = event.target.files[0];
  if (file) run(file, false);
};
el("try").onclick = el("tableDemo").onclick = () => run(null, "table");
el("pdfDemo").onclick = () => run(null, "pdf");
el("number").oninput = findNumber;
el("wordDemo").onclick = () => run(null, "word");
el("wordDemo").hidden = false;
el("examples").hidden = false;
el("filters").onclick = event => {
  const filter = event.target.dataset.show;
  if (filter) show(filter);
};
el("fallback").hidden = true;
el("actions").hidden = false;
