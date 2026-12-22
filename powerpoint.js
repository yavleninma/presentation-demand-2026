import { inspectPptx } from "./pptx-reader.js";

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

function render(demo) {
  const tables = slides.filter(test.tables);
  const drawings = slides.filter(needCheck);
  el("resultTitle").textContent = demo === "pdf" ? "Две страницы из PDF" : demo ? "Отчёт с таблицей" : "Ваш PPTX";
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
  el("compareFiles").hidden = !demo;
  el("advice").textContent = parts.join(" ");
  el("results").hidden = false;
  show("all");
  el("resultTitle").focus({preventScroll: true});
  el("results").scrollIntoView({block: "start"});
}

function clear() {
  slides = [];
  el("pick").value = "";
  el("results").hidden = true;
  el("rows").replaceChildren();
  for (const id of ["totals", "advice", "count", "status"]) el(id).textContent = "";
  el("status").className = "";
}

async function run(file, demo) {
  clear();
  const status = el("status");
  const controls = [el("try"), el("choose"), el("pdfDemo"), el("tableDemo")];
  for (const b of controls) b.disabled = true;
  status.textContent = "Читаем структуру слайдов…";
  try {
    if (demo) {
      try {
        const response = await fetch(demo === "pdf" ? "./quarter-review.pptx" : "./otchet-po-zametkam.pptx", {credentials:"omit", signal:AbortSignal.timeout(18000)});
        if (!response.ok) throw Error();
        file = await response.blob();
      } catch {
        throw Error("Не получилось открыть пример. Скачайте учебный отчёт ниже и выберите его с устройства.");
      }
    } else if (!/\.pptx$/i.test(file.name)) {
      throw Error("Выберите презентацию с расширением .pptx. Старый файл .ppt сохраните в PowerPoint как .pptx.");
    }
    slides = await inspectPptx(file);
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
el("examples").hidden = false;
el("filters").onclick = event => {
  const filter = event.target.dataset.show;
  if (filter) show(filter);
};
el("fallback").hidden = true;
el("actions").hidden = false;
