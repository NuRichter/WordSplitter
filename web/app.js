// The interface of WordSplitter. It draws and listens, nothing more. Every rule
// and every byte of the result comes from the Rust core.
//
// The same page runs in two places. Inside the desktop program NATIVE holds the
// saved settings, and a small server on this computer opens files, asks Word
// and saves results. In a plain browser NATIVE is null and the core, compiled
// to WebAssembly, does all the work inside this page. The Android app shows the
// same page and offers a way to save files, because its browser has none.
"use strict";

const VERSION = "{{version}}";
const NATIVE = /*native*/null;
const LOCALES = {{locales}};
const CORE = "{{core}}";

const LANGUAGES = [
  ["en", "English"], ["id", "Bahasa Indonesia"], ["ms", "Bahasa Melayu"], ["jv", "Basa Jawa"], ["de", "Deutsch"],
  ["es", "Español"], ["fil", "Filipino"], ["fr", "Français"], ["it", "Italiano"], ["sw", "Kiswahili"],
  ["nl", "Nederlands"], ["pl", "Polski"], ["pt-BR", "Português (Brasil)"], ["vi", "Tiếng Việt"], ["tr", "Türkçe"],
  ["ru", "Русский"], ["uk", "Українська"], ["ar", "العربية"], ["fa", "فارسی"], ["ur", "اردو"], ["hi", "हिन्दी"],
  ["mr", "मराठी"], ["bn", "বাংলা"], ["ta", "தமிழ்"], ["te", "తెలుగు"], ["th", "ไทย"], ["zh-CN", "简体中文"],
  ["zh-TW", "繁體中文"], ["ja", "日本語"], ["ko", "한국어"],
];
const RTL = ["ar", "fa", "ur"];
// Fonts for the practice document. The page itself uses the system font.
const FONTS = {
  hi: "Nirmala UI", mr: "Nirmala UI", bn: "Nirmala UI", ta: "Nirmala UI", te: "Nirmala UI", th: "Leelawadee UI",
  "zh-CN": "Microsoft YaHei", "zh-TW": "Microsoft JhengHei", ja: "Yu Gothic", ko: "Malgun Gothic",
};

const $ = (id) => document.getElementById(id);
const ANDROID = window.WordSplitterAndroid;
const settings = NATIVE || stored();
let native = NATIVE !== null;
let language = "en";
let core = null;
let source = null; // { path } in the desktop program, { file } in a browser
let info = null; // what is known about the open document
let folder = null; // chosen save folder, or null for the folder of the document
let cut = null; // first page of File 2
let names = null; // both file names when they are valid
let busy = false;
let status = ["status.select_first"];

// -- texts --------------------------------------------------------------------

function t(key, params = {}) {
  const text = LOCALES[language][key] || LOCALES.en[key] || key;
  return text.replace(/\{(\w+)\}/g, (hole, name) => {
    if (!(name in params)) return hole;
    return name === "label" ? t(params[name]) : String(params[name]);
  });
}

const message = (error) => t(error.key, error.params);
const pages = (from, to) => (from === to ? t("preview.single", { page: from }) : t("preview.range", { start: from, end: to }));

function size(bytes) {
  const units = ["unit.b", "unit.kb", "unit.mb", "unit.gb"];
  let unit = 0;
  for (; bytes >= 1024 && unit < 3; unit++) bytes /= 1024;
  return (unit ? bytes.toFixed(2).replace(".", t("num.decimal")) : bytes) + " " + t(units[unit]);
}

/** Maps the language tags of the browser, such as zh-Hant-HK, to a locale. */
function preferredLanguage() {
  const aliases = { pt: "pt-BR", tl: "fil", in: "id" };
  for (const tag of navigator.languages || [navigator.language || "en"]) {
    const parts = tag.toLowerCase().split("-");
    if (parts[0] === "zh") return parts.some((p) => ["tw", "hk", "mo", "hant"].includes(p)) ? "zh-TW" : "zh-CN";
    const code = aliases[parts[0]] || parts[0];
    if (LOCALES[code]) return code;
  }
  return "en";
}

// -- settings -----------------------------------------------------------------

function stored() {
  try {
    return JSON.parse(localStorage.getItem("wordsplitter")) || {};
  } catch {
    return {}; // private windows and some local files have no storage
  }
}

function remember(change) {
  Object.assign(settings, change);
  if (NATIVE) return void api("settings", change);
  try {
    localStorage.setItem("wordsplitter", JSON.stringify(settings));
  } catch {} // the choice then lasts until the page is closed
}

// -- the core and the desktop program -----------------------------------------
// Both answer { ok }, { error: { key, params, detail } } or { cancelled }.

async function startCore() {
  const bytes = Uint8Array.from(atob(CORE), (c) => c.charCodeAt(0));
  core = (await WebAssembly.instantiate(bytes)).instance.exports;
}

const memory = (at, length) => new Uint8Array(core.memory.buffer, at >>> 0, length);

function give(bytes) {
  const at = core.input(bytes.length); // may move the memory, so it goes first
  memory(at, bytes.length).set(bytes);
}

const answer = () => JSON.parse(new TextDecoder().decode(memory(core.output(), core.output_len())));
const result = (index) => memory(core.file(index), core.file_len(index)).slice();

function ask(op, args) {
  give(new TextEncoder().encode(JSON.stringify({ op, ...args })));
  core.call();
  return answer();
}

/** Runs the core on a large input. A crash there must not end the page. */
async function guarded(work) {
  try {
    return work();
  } catch (error) {
    await startCore(); // the memory of a crashed core cannot be trusted
    return { error: { key: "err.unexpected", params: {}, detail: String(error) } };
  }
}

async function api(operation, args = {}) {
  try {
    return await (await fetch(operation, { method: "POST", body: JSON.stringify(args) })).json();
  } catch (error) {
    return { error: { key: "err.worker_crashed", params: {}, detail: String(error) } };
  }
}

// -- drawing --------------------------------------------------------------------

function say(key, params) {
  status = [key, params];
  $("status").textContent = t(key, params);
}

/** Puts everything on the page that depends on the language or the state. */
function draw() {
  document.documentElement.lang = language;
  document.documentElement.dir = RTL.includes(language) ? "rtl" : "ltr";
  for (const element of document.querySelectorAll("[data-t]")) element.textContent = t(element.dataset.t);
  for (const element of document.querySelectorAll(".native")) element.hidden = !native;
  const dark = document.documentElement.dataset.theme === "dark";
  $("theme").textContent = dark ? "☀" : "☾";
  $("theme").title = t(dark ? "theme.light" : "theme.dark");
  $("theme").setAttribute("aria-label", $("theme").title);

  $("file").textContent = info ? info.name : source ? source.name : t("file.none");
  $("about").hidden = !info;
  if (info) {
    const facts = [`${t("label.total_pages")}: ${info.pages}`, `${t("label.size")}: ${size(info.size)}`];
    if (info.folder) facts.push(`${t("label.location")}: ⁨${info.folder}⁩`);
    $("about").textContent = facts.join(" · ");
  }
  $("folder").textContent = folder || (info && info.folder) || "–";
  say(...status);
  check();
}

/** Checks the form while people type, and shows where the cut falls. */
function check() {
  const [a, b] = [$("a").value, $("b").value];
  let note = "";
  let tone = "muted";
  cut = null;
  if (!info) {
    note = source ? "" : t("preview.need_file");
  } else if (info.pages > 1 && (!a.trim() || !b.trim())) {
    note = t("preview.waiting");
  } else {
    const page = ask("page", { a, b, total: info.pages });
    if (page.ok) cut = page.ok;
    else [note, tone] = [message(page.error), "danger"];
  }
  if (cut && !info.by_word && !info.trusted) [note, tone] = [t("warn.stored_pages"), "warning"];
  $("page-note").textContent = note;
  $("page-note").hidden = !note;
  $("page-note").className = tone;

  $("bar").className = busy ? "busy" : cut ? "cut" : "";
  $("bar").firstElementChild.style.width = cut ? `${((cut - 1) / info.pages) * 100}%` : "0";
  $("parts").hidden = !cut;
  if (cut) {
    $("parts").querySelector(".one").textContent = `${t("preview.file1")} · ${pages(1, cut - 1)}`;
    $("parts").querySelector("span").textContent = `${t("preview.file2")} · ${pages(cut, info.pages)}`;
    $("parts").querySelector("q").textContent = info.starts[cut - 2];
  }

  const checked = ask("names", { one: $("one").value.normalize("NFC"), two: $("two").value.normalize("NFC") });
  names = checked.ok || null;
  $("name-note").textContent = names ? "" : message(checked.error);
  $("name-note").hidden = !!names;

  for (const id of ["guide", "language", "select", "a", "b", "one", "two", "change", "delete"]) $(id).disabled = busy;
  $("change").disabled = busy || !info;
  $("split").disabled = busy || !cut || !names;
  $("cancel").hidden = !busy || !native;
}

function work(on) {
  busy = on;
  check();
}

// -- dialogs --------------------------------------------------------------------

function element(tag, text, className) {
  const made = document.createElement(tag);
  if (text) made.textContent = text;
  if (className) made.className = className;
  return made;
}

/** Shows a dialog and waits for the value of the pressed button. */
function dialog({ title, body = [], tone = "accent", buttons }) {
  const box = $("dialog");
  const actions = element("div", "", "actions");
  let chosen = "cancel";
  for (const [key, value, primary] of buttons) {
    const button = element("button", t(key), primary ? "primary" : "");
    button.type = "button";
    button.autofocus = !!primary;
    button.onclick = () => {
      chosen = value;
      box.close();
    };
    actions.append(button);
  }
  box.style.setProperty("--tone", `var(--${tone})`);
  box.replaceChildren(element("h2", title), ...body, actions);
  return new Promise((done) => {
    box.onclose = () => done(chosen);
    box.showModal();
    box.scrollTop = 0;
  });
}

function showError(title, error) {
  const body = [element("p", message(error))];
  if (error.detail) body.push(element("p", `${t("dlg.details")}: ${error.detail}`, "detail"));
  return dialog({ title: t(title), body, tone: "danger", buttons: [["dlg.ok", "ok", true]] });
}

async function showGuide() {
  const list = (tag, items) => {
    const made = element(tag);
    made.append(...items.map((text) => element("li", text)));
    return made;
  };
  const examples = [[10, 11], [10, 12], [10, 13]].map(([a, b]) => {
    const start2 = ask("page", { a: String(a), b: String(b), total: 40 }).ok;
    return t("guide.example", { a, b, end1: start2 - 1, start2 });
  });
  const choice = await dialog({
    title: t("guide.title"),
    body: [
      element("p", t("guide.intro")),
      element("h3", t("guide.steps.title")),
      list("ol", [t("guide.step1"), t("guide.step2"), t("guide.step3"), t("guide.step4")]),
      element("h3", t("guide.rule.title")),
      element("p", t("guide.rule.body")),
      list("ul", examples),
      element("h3", t("guide.tips.title")),
      list("ul", [t("guide.tip1"), t("guide.tip2"), t("guide.tip3"), t("guide.tip4")]),
      element("h3", t("guide.sample.title")),
      element("p", t("guide.sample.body")),
      element("p", `WordSplitter ${VERSION}`, "muted"),
    ],
    buttons: [["guide.sample.button", "sample", true], ["dlg.close", "cancel"]],
  });
  if (choice === "sample") trySample();
}

// -- actions --------------------------------------------------------------------

async function select() {
  if (busy) return;
  if (native) {
    const args = { title: t("dlg.pick_file"), kind: t("dlg.filetype"), folder: settings.last_folder };
    work(true);
    const picked = await api("pick_file", args);
    work(false);
    if (picked.error) return showError("dlg.error.title", picked.error);
    if (!picked.unavailable) return picked.ok && open({ path: picked.ok, name: picked.ok.split(/[\\/]/).pop() });
    native = false; // no file dialog on this system, so the browser takes over
    draw();
  }
  $("picker").click();
}

/** Opens a document and counts its pages. */
async function open(next, { keep = false, done = "status.analyzed" } = {}) {
  source = next;
  info = null;
  if (!keep) {
    folder = null;
    $("a").value = $("b").value = "";
  }
  status = ["progress.paginating"];
  busy = true;
  draw();
  const opened = next.path ? await api("open", { path: next.path }) : await openHere(next.file);
  busy = false;
  if (opened.ok) {
    info = opened.ok;
    if (info.folder) remember({ last_folder: info.folder });
    if (info.pages > 1 && !$("a").value && !$("b").value) {
      const middle = Math.max(1, Math.floor(info.pages / 2));
      $("a").value = middle;
      $("b").value = middle + 1;
    }
    status = [done];
  } else {
    source = null;
    status = [opened.cancelled ? "status.cancelled" : "status.failed"];
  }
  draw();
  if (opened.error) showError("dlg.analysis_error.title", opened.error);
}

async function openHere(file) {
  // Some Android file pickers give names without an extension. The core still
  // checks what the file really is.
  if (/\.\w{1,5}$/.test(file.name) && !/\.docx$/i.test(file.name)) {
    return { error: { key: "err.not_docx_ext", params: {} } };
  }
  let bytes;
  try {
    bytes = new Uint8Array(await file.arrayBuffer());
  } catch (error) {
    return { error: { key: "err.read_failed", params: {}, detail: String(error) } };
  }
  const opened = await guarded(() => {
    give(bytes);
    core.open();
    return answer();
  });
  if (opened.ok) Object.assign(opened.ok, { name: file.name, size: bytes.length });
  return opened;
}

async function split() {
  if (busy || !cut || !names) return;
  const remove = native && $("delete").checked;
  if (remove) {
    const body = [element("p", t("dlg.delete.body")), element("p", info.name)];
    const buttons = [["dlg.delete.confirm", "yes", true], ["dlg.cancel", "cancel"]];
    if ((await dialog({ title: t("dlg.delete.title"), body, tone: "warning", buttons })) !== "yes") return;
  }
  say("status.splitting");
  work(true);
  const request = {
    a: $("a").value, b: $("b").value, one: names[0], two: names[1], folder, page: cut, path: info.path,
    delete_original: remove,
  };
  const send = () => (native ? api("split", request) : guarded(() => ask("split", request)));
  let reply = await send();
  if (reply.error && reply.error.key === "err.outputs_exist") {
    work(false);
    const choice = await askToReplace(reply.error.params.list);
    if (choice !== "replace") {
      say(choice === "rename" ? "status.rename" : "status.analyzed");
      if (choice === "rename") $("one").focus();
      return;
    }
    work(true);
    reply = await send(Object.assign(request, { overwrite: true }));
  }
  work(false);
  if (reply.ok) return showResult(reply.ok);
  if (reply.error.key === "err.source_changed") {
    await showError("dlg.error.title", reply.error);
    return open(source, { keep: true });
  }
  say("status.failed");
  showError("dlg.error.title", reply.error);
}

function askToReplace(existing) {
  const list = element("ul");
  list.append(...existing.map((name) => element("li", name)));
  return dialog({
    title: t("dlg.conflict.title"),
    body: [element("p", t("dlg.conflict.body")), list],
    tone: "warning",
    buttons: [["dlg.conflict.replace", "replace"], ["dlg.conflict.rename", "rename", true], ["dlg.cancel", "cancel"]],
  });
}

async function showResult(done) {
  const links = [];
  const row = (label, index, range) => {
    const made = element("div", "", "result");
    made.append(element("span", `${t(label)}: ⁨${names[index]}⁩ · ${range}`));
    if (!native) {
      const link = element("a", t("btn.download"), "button primary");
      const type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
      link.href = URL.createObjectURL(new Blob([result(index)], { type }));
      link.download = names[index];
      links.push(link.href);
      if (ANDROID) link.onclick = (event) => saveOnAndroid(event, link, index);
      made.append(link);
    }
    return made;
  };
  const body = [
    element("p", t("dlg.success.body")),
    row("result.file1", 0, pages(1, cut - 1)),
    row("result.file2", 1, pages(cut, info.pages)),
  ];
  if (native) {
    const original = { recycled: "result.recycled", deleted: "result.deleted" }[done.original] || "result.kept";
    body.push(element("p", t(original)));
  }
  body.push(...done.notes.map((key) => element("p", "⚠ " + t(key))));
  if (done.original === "recycled" || done.original === "deleted") {
    source = info = null;
    $("delete").checked = false;
  }
  const notes = done.notes.length > 0;
  // In a browser nothing is saved before the user presses the buttons.
  status = [!native ? "dlg.success.body" : notes ? "status.done_notes" : "status.done"];
  draw();
  const choice = await dialog({
    title: t(notes ? "dlg.notes.title" : "dlg.success.title"),
    body,
    tone: notes ? "warning" : "success",
    buttons: [...(native ? [["dlg.open_folder", "show"]] : []), ["dlg.close", "cancel", native]],
  });
  if (choice === "show") api("show", { path: done.one });
  // Some browsers still read the file when the click is long over.
  setTimeout(() => links.forEach((link) => URL.revokeObjectURL(link)), 60000);
}

/** Hands a result to the Android app, which asks where to save it. */
function saveOnAndroid(event, link, index) {
  event.preventDefault();
  const bytes = result(index);
  let text = "";
  for (let at = 0; at < bytes.length; at += 32768) text += String.fromCharCode(...bytes.subarray(at, at + 32768));
  window.androidSaved = (saved) => {
    const row = link.parentElement;
    if (row.nextElementSibling?.classList.contains("danger")) row.nextElementSibling.remove();
    if (saved) return void (link.textContent = "✓ " + t("btn.download"));
    // The dialog stays open, so the file can be saved again somewhere else.
    const error = { key: "err.commit_failed", params: { label: `result.file${index + 1}`, name: names[index] } };
    row.after(element("p", message(error), "danger"));
  };
  ANDROID.save(names[index], btoa(text));
}

/** From a web address the page can be installed like an app and works offline. */
function becomeInstallable() {
  if (NATIVE || ANDROID || !window.isSecureContext || location.protocol === "file:" || !navigator.serviceWorker) return;
  for (const [rel, href] of [["manifest", "manifest.webmanifest"], ["apple-touch-icon", "apple-touch-icon.png"]]) {
    const link = document.createElement("link");
    Object.assign(link, { rel, href });
    document.head.append(link);
  }
  navigator.serviceWorker.register("sw.js").catch(() => {}); // a page without it still works
}

async function trySample() {
  const texts = {
    name: t("sample.file_name"), title: t("sample.title"), heading: t("sample.page_heading"),
    body: t("sample.page_body"), file1: t("sample.goes_file1"), file2: t("sample.goes_file2"),
    font: FONTS[language] || "Calibri", lang: language, rtl: RTL.includes(language),
  };
  let next;
  if (native) {
    const made = await api("sample", texts);
    if (made.error) return showError("dlg.error.title", made.error);
    next = { path: made.ok, name: made.ok.split(/[\\/]/).pop() };
  } else {
    ask("sample", texts);
    const name = texts.name + ".docx";
    next = { file: new File([result(2)], name), name };
  }
  folder = null;
  $("one").value = t("sample.name1");
  $("two").value = t("sample.name2");
  $("delete").checked = false;
  [$("a").value, $("b").value] = ["6", "7"];
  open(next, { keep: true, done: "status.sample_ready" });
}

function setLanguage(code) {
  for (const [id, key] of [["one", "default.name1"], ["two", "default.name2"]]) {
    // A name the user typed stays. A suggested one follows the language.
    if (!$(id).value || $(id).value === t(key)) $(id).value = LOCALES[code][key];
  }
  language = code;
  $("language").value = code;
  draw();
}

// -- start --------------------------------------------------------------------

function listen() {
  $("language").append(...LANGUAGES.map(([code, name]) => new Option(name, code)));
  $("language").onchange = (event) => {
    setLanguage(event.target.value);
    remember({ language });
  };
  $("theme").onclick = () => {
    const theme = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
    document.documentElement.dataset.theme = theme;
    remember({ theme });
    draw();
  };
  $("guide").onclick = showGuide;
  $("select").onclick = select;
  $("cancel").onclick = () => api("cancel");
  $("picker").onchange = () => {
    const [file] = $("picker").files;
    $("picker").value = ""; // the same file can then be chosen again
    if (file) open({ file, name: file.name });
  };
  $("change").onclick = async () => {
    const picked = await api("pick_folder", { title: t("dlg.pick_folder"), folder: folder || info.folder });
    if (picked.ok) folder = picked.ok;
    draw();
  };
  for (const id of ["a", "b", "one", "two"]) $(id).oninput = check;
  $("form").onsubmit = (event) => {
    event.preventDefault();
    split();
  };
  document.onkeydown = (event) => {
    if ($("dialog").open) return;
    const open = (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "o";
    if (!open && event.key !== "F1" && event.key !== "Escape") return;
    event.preventDefault();
    if (event.key === "Escape") return void (busy && native && api("cancel"));
    if (!busy) open ? select() : showGuide();
  };
  // Without this a dropped file would replace the page.
  document.ondragover = (event) => {
    event.preventDefault();
    event.dataTransfer.dropEffect = native || busy ? "none" : "copy";
  };
  document.ondrop = (event) => {
    event.preventDefault();
    const [file] = event.dataTransfer.files;
    if (file && !native && !busy && !$("dialog").open) open({ file, name: file.name });
  };
}

/** The desktop program lives as long as this connection. */
function stayConnected() {
  const line = new EventSource("alive");
  let lost;
  line.onopen = () => clearTimeout(lost);
  line.onerror = () => {
    clearTimeout(lost);
    lost = setTimeout(() => {
      line.close();
      busy = true;
      say("err.worker_crashed");
      check();
      $("cancel").hidden = true;
    }, 8000);
  };
}

(async () => {
  const dark = window.matchMedia("(prefers-color-scheme: dark)").matches;
  document.documentElement.dataset.theme = ["light", "dark"].includes(settings.theme) ? settings.theme : dark ? "dark" : "light";
  listen();
  await startCore();
  setLanguage(LOCALES[settings.language] ? settings.language : preferredLanguage());
  if (native) stayConnected();
  becomeInstallable();
})();
