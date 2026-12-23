(() => {
  "use strict";

  const $ = id => document.getElementById(id);
  const { normalize } = StockImport;
  const partInput = $("partNo");
  const binInput = $("location");
  const binPlaceholder = binInput.placeholder;
  const systemInput = $("systemQty");
  const actualInput = $("actual");
  const calculator = $("calcDialog");
  const calcButton = $("openCalculator");
  const calcExpression = $("calcExpression");
  const dateSelect = $("scope");
  const pad = n => String(n).padStart(2, "0");
  const dayKey = (d = new Date()) => [d.getFullYear(), pad(d.getMonth() + 1), pad(d.getDate())].join("-");
  const clock = d => pad(d.getHours()) + ":" + pad(d.getMinutes());
  const dateTime = d => dayKey(d).replace(/-/g, "/") + " " + clock(d);
  const tableDate = day => Number(day.slice(5, 7)) + "/" + day.slice(-2);
  const milli = number => Math.round(number * 1000);
  const difference = (actual, system) => (milli(actual) - milli(system)) / 1000;
  const format = new Intl.NumberFormat("zh-TW", { maximumFractionDigits: 3 }).format;
  const signed = number => (number > 0 ? "+" : "") + format(number);
  const tone = number => number < 0 ? "loss" : number > 0 ? "gain" : "";
  const flagMissing = "查無料號";
  const flagWrong = "儲位不符";
  const locationLabel = location => location || "（無儲位）";

  let stock = null;
  let records = [];
  let editing = null;
  let saving = false;
  let today = dayKey();
  let recordLimit = 30;
  let stockLimit = 100;
  let toastTimer;
  let shownChoices;
  let autoLocation = false;
  const byPart = new Map();
  const byLocation = new Map();

  function el(tag, text, className) {
    const node = document.createElement(tag);
    if (text != null) node.textContent = text;
    if (className) node.className = className;
    return node;
  }

  function message(id, text = "") {
    $(id).textContent = text;
    $(id).hidden = !text;
  }

  // A scrolled form can put any of its fields at the top of the screen.
  function positionToast() {
    const banner = $("toast");
    if (banner.hidden) return;
    const start = parseFloat(getComputedStyle(banner).top);
    const height = banner.offsetHeight;
    let y = start;
    for (const control of document.querySelectorAll("#countForm .input-with-action, #locationChoices:not([hidden]), #save")) {
      const { top, bottom } = control.getBoundingClientRect();
      if (y < bottom && y + height > top) y = bottom + 8;
    }
    banner.style.marginTop = (y - start) + "px";
  }
  window.addEventListener("scroll", positionToast, { passive: true });
  window.addEventListener("resize", positionToast);

  function toast(text) {
    clearTimeout(toastTimer);
    message("toast", text);
    positionToast();
    toastTimer = setTimeout(() => message("toast"), 2800);
  }

  // Scope browser data to this installation, including subdirectory deployments.
  const namespace = "warehouse-count:" + new URL(".", location.href).pathname;
  let db;
  let revision;
  let useLocal = false;
  const changedElsewhere = new Error("其他分頁已更新資料。已載入最新清單和紀錄，請確認後再操作。");
  const localKeys = ["stock", "records"].map(key => namespace + ":" + key);
  let localSnapshot;

  function openDatabase() {
    return new Promise((resolve, reject) => {
      const request = indexedDB.open(namespace, 1);
      request.onupgradeneeded = () => request.result.createObjectStore("data");
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error);
    });
  }

  async function readSnapshot() {
    if (useLocal) {
      localSnapshot = localKeys.map(key => localStorage.getItem(key));
      return localSnapshot.map(data => JSON.parse(data));
    }
    return new Promise((resolve, reject) => {
      const tx = db.transaction("data");
      const store = tx.objectStore("data");
      const requests = ["stock", "records", "revision"].map(key => store.get(key));
      tx.oncomplete = () => resolve(requests.map(req => req.result));
      tx.onabort = () => reject(tx.error);
    });
  }

  async function write(key, value) {
    if (useLocal) {
      if (localKeys.some((name, i) => localStorage.getItem(name) !== localSnapshot[i])) throw changedElsewhere;
      const name = namespace + ":" + key;
      const data = JSON.stringify(value);
      localStorage.setItem(name, data);
      localSnapshot[localKeys.indexOf(name)] = data;
      return;
    }
    // Check the revision and write in one transaction so a stale tab cannot
    // replace records that another tab just saved.
    return new Promise((resolve, reject) => {
      const tx = db.transaction("data", "readwrite");
      const store = tx.objectStore("data");
      const check = store.get("revision");
      const expected = revision;
      const next = (expected || 0) + 1;
      let conflict = false;
      check.onsuccess = () => {
        if (check.result !== expected) {
          conflict = true;
          tx.abort();
          return;
        }
        store.put(value, key);
        store.put(next, "revision");
      };
      tx.oncomplete = () => {
        revision = next;
        resolve();
      };
      tx.onabort = () => reject(conflict ? changedElsewhere : tx.error);
    });
  }

  async function loadData() {
    [stock, records, revision] = await readSnapshot();
    records = records || [];
    refreshStock();
    refreshDay();
    renderRecords();
  }

  async function writeError(error, target, fallback) {
    if (error === changedElsewhere) {
      try {
        if (editing) resetForm();
        await loadData();
        message(target, error.message);
        toast("其他分頁已更新資料，請確認後再操作");
      } catch {
        message(target, "無法讀取其他分頁更新的資料，請重新整理頁面。");
      }
      return;
    }
    message(target, fallback);
    toast("儲存失敗，請再試一次");
  }

  async function initialize() {
    try {
      try {
        db = await openDatabase();
      } catch {
        useLocal = true;
      }
      await loadData();
      $("save").disabled = $("chooseFile").disabled = false;
    } catch {
      $("storageText").textContent = "無法讀取";
      message("storageWarning", "無法讀取本機資料。請允許網站儲存資料，並以相同瀏覽器及網址重新開啟。");
    }
  }

  // A repeated part + bin represents one balance for counting. Retain all
  // original rows for the searchable stock list and sum in thousandths.
  function indexStock() {
    byPart.clear();
    byLocation.clear();
    for (const { part, location, warehouse, qty } of stock?.rows || []) {
      if (!byPart.has(part)) byPart.set(part, new Map());
      if (!byLocation.has(location)) byLocation.set(location, { parts: new Set(), warehouses: new Set() });
      const bin = byLocation.get(location);
      bin.parts.add(part);
      if (warehouse) bin.warehouses.add(warehouse);
      const locations = byPart.get(part);
      if (!locations.has(location)) locations.set(location, { units: 0, warehouses: new Set() });
      const item = locations.get(location);
      item.units += milli(qty);
      if (warehouse) item.warehouses.add(warehouse);
    }
  }

  function showImport() {
    document.querySelector(".import-panel").classList.toggle("imported", !!stock);
    $("importHint").hidden = !!stock;
    $("viewStock").hidden = !stock;
    $("chooseFile").querySelector("span").textContent = stock ? "重新匯入" : "選擇檔案";
    if (stock) {
      $("importMeta").hidden = false;
      $("fileName").textContent = $("fileName").title = stock.filename;
      $("rowCount").textContent = stock.count + " 筆";
      $("importTime").textContent = "匯入時間 " + dateTime(new Date(stock.importedAt));
      message("importWarning", stock.warnings.join(" "));
    }
  }

  function refreshStock() {
    indexStock();
    issues.lookup();
    showImport();
    hideOptions();
    if (editing || (binInput.value && !autoLocation)) lookup();
    else setPartNo(partInput.value);
  }

  function showImportDiagnostic(error) {
    const { filename, size, format, sheets } = error.diagnostic;
    const box = $("importWarning");
    box.replaceChildren(
      el("strong", error.message),
      el("p", "檔名　" + filename),
      el("p", "大小　" + size.toLocaleString("zh-TW") + " 位元組"),
      el("p", "格式　" + format)
    );
    for (const { name, rowCount, rows } of sheets) {
      box.append(el("h3", name + "（共 " + rowCount + " 列）"));
      if (rows.length) box.append(el("pre", rows.join("\n")));
    }
    box.hidden = false;
  }

  $("chooseFile").onclick = () => $("stockFile").click();
  $("stockFile").onchange = async event => {
    const file = event.target.files[0];
    if (!file) return;
    event.target.value = "";
    message("importWarning", stock?.warnings.join(" "));
    const trigger = $("chooseFile");
    const label = trigger.querySelector("span");
    const originalLabel = label.textContent;
    trigger.disabled = true;
    label.textContent = "讀取中…";
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const { rows, warnings } = StockImport.parse(bytes, file.name);
      if (stock && !confirm(`要用「${file.name}」的 ${rows.length} 筆資料取代目前的庫存清單嗎？\n原有盤點紀錄會保留。`)) return;
      const next = { rows, warnings, filename: file.name, importedAt: Date.now(), count: rows.length };
      try {
        await write("stock", next);
      } catch (error) {
        await writeError(error, "importWarning", "無法儲存新清單，原有資料未變更。請檢查瀏覽器的可用空間及儲存權限。");
        return;
      }
      stock = next;
      refreshStock();
      toast(`已匯入 ${stock.count} 筆庫存資料`);
    } catch (error) {
      if (error.diagnostic) showImportDiagnostic(error);
      else message("importWarning", error.message && /[\u4e00-\u9fff]/.test(error.message) ? error.message : "無法讀取檔案，請確認檔案格式及內容。");
    } finally {
      trigger.disabled = false;
      if (label.textContent === "讀取中…") label.textContent = originalLabel;
    }
  };

  function showDialog(dialog) {
    if (dialog.showModal) dialog.showModal();
    else dialog.setAttribute("open", "");
  }
  function closeDialog(dialog) {
    if (dialog.close) dialog.close();
    else dialog.removeAttribute("open");
  }
  document.querySelectorAll("dialog .close").forEach(button => {
    button.onclick = () => closeDialog(button.closest("dialog"));
  });

  function displayStock() {
    const search = normalize($("search").value);
    const blankLabel = normalize(locationLabel(""));
    const filtered = search ? stock.rows.filter(row =>
      [row.part, row.warehouse, row.location || blankLabel].some(x => x.includes(search))) : stock.rows;
    $("stockRows").replaceChildren();
    for (const row of filtered.slice(0, stockLimit)) {
      const tr = el("tr");
      for (const value of [row.part, row.warehouse, locationLabel(row.location), format(row.qty)]) tr.append(el("td", value));
      $("stockRows").append(tr);
    }
    $("results").textContent = `共 ${filtered.length} 筆`;
    $("moreStock").hidden = filtered.length <= stockLimit;
  }
  $("viewStock").onclick = () => {
    $("search").value = "";
    $("search").oninput();
    showDialog($("stockDialog"));
  };
  $("search").oninput = () => {
    stockLimit = 100;
    document.querySelector(".stock-list").scrollTop = 0;
    displayStock();
  };
  $("moreStock").onclick = () => {
    stockLimit += 100;
    displayStock();
  };

  function countTarget() {
    const part = normalize(partInput.value);
    const location = normalize(binInput.value);
    const locationRequired = !byPart.get(part)?.has("");
    const ready = !!part && (!!location || !locationRequired);
    return { part, location, locationRequired, ready };
  }

  function matchStock(part, location) {
    const locations = byPart.get(part);
    const item = locations?.get(location);
    const warehouses = location ? byLocation.get(location)?.warehouses : null;
    // Only infer the warehouse for an exception if the bin identifies it uniquely.
    const warehouse = item ? Array.from(item.warehouses).join("、")
      : warehouses?.size === 1 ? warehouses.values().next().value : "";
    const flag = !part ? "" : !locations ? flagMissing : location && !item ? flagWrong : "";
    return { warehouse, flag, system: item ? item.units / 1000 : 0 };
  }

  const quantityError = "請輸入大於或等於 0 的實際盤點數，最多 3 位小數。";
  const unfinished = "算式尚未完成，請檢查";
  const badFormula = "算式看不懂，請檢查";

  // Keep decimal literals as exact fractions. Round only the final count,
  // including when division or a half-thousandth is involved.
  function calculate(text) {
    if (text.length > 512) throw new RangeError("算式太長，請分段計算");
    const tokens = text.replace(/[X×]/g, "*").replace(/÷/g, "/").replace(/−/g, "-")
      .match(/\d+(?:\.\d*)?|\.\d+|\S/g);
    let pos = 0;

    function factor() {
      const token = tokens[pos++];
      if (token === undefined) throw new SyntaxError(unfinished);
      if (token === "(") {
        const value = expression();
        if (tokens[pos] !== ")") throw new SyntaxError(pos === tokens.length ? unfinished : badFormula);
        pos++;
        return value;
      }
      if (!/\d/.test(token)) throw new SyntaxError(badFormula);
      const [whole, fraction = ""] = token.split(".");
      return [BigInt(whole + fraction), 10n ** BigInt(fraction.length)];
    }

    function term() {
      let [n, d] = factor();
      while (tokens[pos] === "*" || tokens[pos] === "/") {
        const op = tokens[pos++];
        const [a, b] = factor();
        if (op === "/" && a === 0n) throw new RangeError("不能除以 0");
        n *= op === "*" ? a : b;
        d *= op === "*" ? b : a;
      }
      return [n, d];
    }

    function expression() {
      const negative = tokens[pos] === "-";
      if (negative) pos++;
      let [n, d] = term();
      if (negative) n = -n;
      while (tokens[pos] === "+" || tokens[pos] === "-") {
        const op = tokens[pos++];
        const [a, b] = term();
        n = n * b + (op === "+" ? a : -a) * d;
        d *= b;
      }
      return [n, d];
    }

    let [n, d] = expression();
    if (pos !== tokens.length) throw new SyntaxError(badFormula);
    if (d < 0n) { n = -n; d = -d; }
    if (n < 0n) throw new RangeError("實際盤點數不能是負數");
    const units = (n * 1000n + d / 2n) / d;
    if (units > Number.MAX_SAFE_INTEGER) throw new RangeError("實際盤點數過大，請檢查");
    return Number(units) / 1000;
  }

  function decimalQuantity(text) {
    if (!/^(?:\d+(?:\.\d{0,3})?|\.\d{1,3})$/.test(text)) return NaN;
    const units = Number(text + "e3");
    return Number.isSafeInteger(units) ? units / 1000 : NaN;
  }

  function readActual() {
    const text = normalize(actualInput.value);
    if (/^[\d.]*$/.test(text)) {
      const value = decimalQuantity(text);
      return Number.isNaN(value) ? { error: quantityError } : { value };
    }
    try {
      return { formula: true, value: calculate(text) };
    } catch (error) {
      return { formula: true, error: error.message };
    }
  }

  function showActual(result, final = false) {
    // A trailing operator or open parenthesis is normal during entry.
    const showError = final || (result.formula && result.error !== unfinished);
    const error = showError ? result.error : "";
    const preview = result.formula && !result.error ? "= " + result.value : "";
    message("actualPreview", preview);
    message("actualError", error);
    actualInput.setAttribute("aria-invalid", error ? "true" : "false");
    if (!calculator.hasAttribute("open")) return;
    calcExpression.value = actualInput.value;
    calcExpression.setSelectionRange(actualInput.selectionStart, actualInput.selectionEnd);
    if (calcExpression.selectionEnd === calcExpression.value.length) {
      calcExpression.scrollLeft = calcExpression.scrollWidth;
    }
    $("calcPreview").textContent = error === quantityError ? "請輸入數量，最多 3 位小數" : error || preview;
    $("calcPreview").classList.toggle("loss", !!error);
    $("calcSystem").textContent = systemInput.value || "—";
    $("calcDiff").textContent = $("diff").textContent;
    $("calcDiff").className = $("diff").className;
  }

  function commitActual(onBlur = false) {
    const result = readActual();
    if (onBlur && !result.formula) return;
    if (result.error) {
      showActual(result, true);
      return;
    }
    if (result.formula || calculator.hasAttribute("open")) actualInput.value = String(result.value);
    showActual({ value: result.value });
    return result.value;
  }

  function showLocations(choices, location) {
    const rows = $("locationRows");
    // Keep buttons mounted between pointerdown and click, even if an input blurs.
    if (shownChoices !== choices) {
      shownChoices = choices;
      $("locationChoices").hidden = !choices;
      rows.replaceChildren();
      if (!choices) return;
      for (const [bin, item] of choices) {
        const button = el("button");
        button.type = "button";
        button.value = bin;
        const qty = format(item.units / 1000);
        const label = locationLabel(bin);
        button.append(el("span", label), el("span", qty));
        button.setAttribute("aria-label", `儲位 ${label}，帳上數 ${qty}`);
        button.onclick = () => {
          hideOptions();
          setLocation(bin);
          actualInput.focus();
        };
        rows.append(button);
      }
    }
    for (const button of rows.children) {
      button.setAttribute("aria-pressed", button.value === location);
    }
  }

  function lookup(snapshot) {
    const { part, location, locationRequired, ready } = countTarget();
    const { warehouse, flag, system } = snapshot ?? matchStock(part, location);
    binInput.required = locationRequired;
    binInput.placeholder = locationRequired ? binPlaceholder : locationLabel("");
    const result = readActual();
    const delta = ready && !result.error ? difference(result.value, system) : null;
    $("warehouse").textContent = ready && warehouse ? warehouse : "—";
    systemInput.value = ready || flag === flagMissing ? format(system) : "";
    $("diff").textContent = delta === null ? "—" : signed(delta);
    $("diffLabel").textContent = delta > 0 ? "盤盈" : delta < 0 ? "盤虧" : "盤盈虧";
    $("diff").className = $("diffLabel").className = tone(delta);
    showActual(result);
    message("flag", flag);
    message("formError");
    showLocations(byPart.get(part), location);
  }

  // Manual entry, list selection and scans all share the same stock lookup.
  function setPartNo(value, { keepLocation, record } = {}) {
    if (partInput.value !== value) partInput.value = value;
    // Only new part entry can auto-select a bin. Preserve manual and saved bins.
    if (!keepLocation) {
      const choices = byPart.get(normalize(value));
      autoLocation = !record && choices?.size === 1;
      binInput.value = record?.location ?? (autoLocation ? choices.keys().next().value : "");
    }
    lookup(record);
  }
  function setLocation(value) {
    autoLocation = false;
    if (binInput.value !== value) binInput.value = value;
    lookup();
  }

  // The two custom lists share keyboard controls and keep focus on the input.
  let activeInput = null;
  let activeIndex = -1;
  const listFor = input => $(input.getAttribute("aria-controls"));

  function hideOptions() {
    if (!activeInput) return;
    listFor(activeInput).hidden = true;
    if (activeInput === partInput && $("flag").textContent === flagMissing) {
      $("flag").hidden = false;
      systemInput.value = "0";
    }
    activeInput.setAttribute("aria-expanded", "false");
    activeInput.removeAttribute("aria-activedescendant");
    activeInput = null;
    activeIndex = -1;
  }

  function showOptions(input, expand = false) {
    hideOptions();
    const isPart = input === partInput;
    const index = isPart ? byPart : byLocation;
    const query = normalize(input.value);
    if (!index.size && expand) toast("請先匯入庫存清單，才能顯示選項");
    if (!index.size || (!expand && index.has(query))) return;
    const list = listFor(input);
    list.replaceChildren();
    const bin = normalize(binInput.value);
    const preferred = isPart ? bin && byLocation.get(bin)?.parts
      : byPart.get(normalize(partInput.value));
    const keys = new Set();
    for (const source of [preferred, index]) {
      if (!source) continue;
      for (const key of source.keys()) {
        if (keys.size >= 50) break;
        if (expand || key.includes(query)) keys.add(key);
      }
    }
    if (!keys.size) return;
    for (const key of keys) {
      const button = el("button", isPart ? key : locationLabel(key));
      button.type = "button";
      button.id = list.id + "-" + list.childElementCount;
      button.setAttribute("role", "option");
      button.tabIndex = -1;
      if (isPart) button.append(el("small", "儲位 " + Array.from(byPart.get(key).keys(), locationLabel).join("、")));
      button.onmousedown = event => event.preventDefault();
      button.onclick = () => {
        hideOptions();
        if (isPart) setPartNo(key);
        else setLocation(key);
        if (countTarget().ready) actualInput.focus();
        else if (!isPart) partInput.focus();
        else input.blur();
      };
      list.append(button);
    }
    list.hidden = false;
    if (isPart && query && !index.has(query)) {
      $("flag").hidden = true;
      systemInput.value = "";
    }
    input.setAttribute("aria-expanded", "true");
    activeInput = input;
  }

  function chooseNext() {
    hideOptions();
    const { part, ready } = countTarget();
    if (!part) partInput.focus();
    else if (!ready) binInput.focus();
    else actualInput.focus();
  }

  for (const input of [partInput, binInput]) {
    const setValue = input === partInput ? setPartNo : setLocation;
    const list = listFor(input);
    const toggle = input.parentElement.querySelector(".disclose");
    toggle.onmousedown = event => event.preventDefault();
    toggle.onclick = () => activeInput === input ? hideOptions() : showOptions(input, true);
    input.oninput = () => {
      setValue(input.value);
      showOptions(input);
    };
    input.onclick = () => showOptions(input);
    input.onblur = () => {
      const value = normalize(input.value);
      if (value !== input.value) setValue(value, { keepLocation: true });
    };
    input.onkeydown = event => {
      if (event.isComposing) return;
      if (event.key === "Escape") hideOptions();
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        if (activeInput !== input) showOptions(input, true);
        if (!activeInput) return;
        const options = list.children;
        if (activeIndex >= 0) options[activeIndex].setAttribute("aria-selected", "false");
        activeIndex = event.key === "ArrowDown" ? (activeIndex + 1) % options.length
          : (activeIndex <= 0 ? options.length : activeIndex) - 1;
        const current = options[activeIndex];
        current.setAttribute("aria-selected", "true");
        input.setAttribute("aria-activedescendant", current.id);
        current.scrollIntoView({ block: "nearest" });
      }
      if (event.key === "Enter") {
        event.preventDefault();
        if (activeInput === input && activeIndex >= 0) list.children[activeIndex].click();
        else chooseNext();
      }
    };
  }

  function closeOutside(event) {
    if (activeInput && !activeInput.parentElement.contains(event.target)) hideOptions();
  }
  document.addEventListener("pointerdown", closeOutside);
  document.addEventListener("focusin", closeOutside);

  const issues = setupIssues({ $, el, byPart, namespace, decimalQuantity, milli, difference, signed, tone, toast, copyTable, hasStock: () => !!stock });
  PartScanner.attach({
    byPart,
    open(dialog) {
      hideOptions();
      $(issues.active() ? "issueScan" : "scanPart").focus({ preventScroll: true });
      showDialog(dialog);
    },
    close: closeDialog,
    onScan(part) {
      if (issues.active()) return issues.scan(part);
      setPartNo(part);
      if (autoLocation) actualInput.focus();
      else if (!$("locationChoices").hidden) $("locationChoices").scrollIntoView({ block: "nearest" });
      toast("已掃描料號 " + part);
    }
  });

  let openingCalculator = false;
  let calcOpenedAt, backdropDown;
  actualInput.oninput = () => lookup();
  actualInput.onblur = () => {
    if (!openingCalculator) commitActual(true);
  };
  // A long preview can wrap. Keep the button in place until submit commits
  // the value, including taps near the bottom edge of the button.
  $("save").onpointerdown = event => {
    if (document.activeElement === actualInput) event.preventDefault();
  };

  // Preserve the expression on the way in. Return focus to the button on
  // close so the phone keyboard stays dismissed.
  calcButton.onpointerdown = event => event.preventDefault();
  calcButton.onclick = () => {
    openingCalculator = true;
    actualInput.blur();
    calcButton.focus({ preventScroll: true });
    openingCalculator = false;
    backdropDown = false;
    calcOpenedAt = performance.now();
    showDialog(calculator);
    showActual(readActual());
  };
  calculator.onpointerdown = event => {
    backdropDown = event.target === calculator;
  };
  calculator.onpointercancel = () => { backdropDown = false; };
  calculator.onclick = event => {
    if (backdropDown && event.target === calculator && performance.now() - calcOpenedAt > 400) {
      closeDialog(calculator);
    }
    backdropDown = false;
  };

  function pressKey(key) {
    if (key === "確定") {
      if (commitActual() !== undefined) closeDialog(calculator);
      return;
    }
    let start = calcExpression.selectionStart ?? actualInput.value.length;
    const end = calcExpression.selectionEnd ?? actualInput.value.length;
    if (key === "C") {
      actualInput.value = "";
    } else {
      if (key === "⌫" && start === end) start = Math.max(0, start - 1);
      actualInput.setRangeText(key === "⌫" ? "" : key, start, end, "end");
    }
    lookup();
  }

  for (const button of calculator.querySelectorAll(".calc-keys button")) {
    button.onclick = () => pressKey(button.textContent);
  }
  calculator.onkeydown = event => {
    if (event.isComposing || event.ctrlKey || event.metaKey || event.altKey) return;
    const key = event.key;
    if (key === "Escape") closeDialog(calculator);
    else if (key === "=" || (key === "Enter" && event.target === calcExpression)) pressKey("確定");
    else if (key === "Backspace") pressKey("⌫");
    else if (/^[0-9.+*/()xX×÷−-]$/.test(key)) pressKey(key);
    else return;
    event.preventDefault();
  };

  function resetForm() {
    hideOptions();
    editing = null;
    $("formTitle").textContent = "盤點";
    $("resetForm").querySelector("span").textContent = "清空欄位";
    $("save").querySelector("span").textContent = "登記";
    actualInput.value = "";
    setPartNo("");
  }

  $("resetForm").onclick = resetForm;

  function edit(record) {
    hideOptions();
    editing = record;
    $("formTitle").textContent = "修改紀錄";
    $("resetForm").querySelector("span").textContent = "取消修改";
    $("save").querySelector("span").textContent = "儲存修改";
    actualInput.value = String(record.actual);
    setPartNo(record.part, { record });
    $("countTitle").scrollIntoView({ block: "nearest" });
    actualInput.focus();
    actualInput.select();
  }

  function invalid(input, text) {
    input.focus();
    hideOptions();
    message("formError", text);
  }

  async function saveRecords(next) {
    if (saving) return false;
    saving = true;
    $("save").disabled = true;
    try {
      await write("records", next);
      records = next;
      return true;
    } catch (error) {
      await writeError(error, "formError", "無法儲存盤點紀錄，請檢查瀏覽器的可用空間及儲存權限。");
      return false;
    } finally {
      saving = false;
      $("save").disabled = false;
    }
  }

  $("countForm").onsubmit = async event => {
    event.preventDefault();
    if (saving || $("save").disabled) return;
    hideOptions();
    const { part, location, ready } = countTarget();
    if (!part) return invalid(partInput, "請輸入料號。");
    if (!ready) return invalid(binInput, "請輸入儲位。");
    const actual = commitActual();
    if (actual === undefined) return actualInput.focus();

    const now = new Date();
    const date = editing?.date || dayKey(now);
    const duplicate = records.some(r =>
      r.id !== editing?.id && r.date === date && r.part === part && r.location === location);
    if (duplicate && !confirm(`「${part}」在儲位「${locationLabel(location)}」於 ${date.replace(/-/g, "/")} 已登記過，仍要重複登記嗎？`)) return;
    const { warehouse, system, flag } = matchStock(part, location);
    const record = {
      id: editing?.id || (globalThis.crypto?.randomUUID?.() || Date.now() + "-" + Math.random()),
      createdAt: editing?.createdAt ?? now.getTime(),
      date, part, location, warehouse, system, actual, diff: difference(actual, system), flag
    };
    const wasEditing = !!editing;
    const next = wasEditing ? records.map(r => r.id === record.id ? record : r) : [...records, record];
    if (!await saveRecords(next)) return;
    if (!wasEditing && dateSelect.value !== "all") dateSelect.value = "today";
    resetForm();
    refreshDay();
    renderRecords();
    $("records").scrollTop = 0;
    partInput.focus();
    toast(wasEditing ? "已更新盤點紀錄" : "已登記盤點紀錄");
  };

  async function removeRecord(record) {
    if (!confirm(`確定要刪除「${record.part}」在儲位「${locationLabel(record.location)}」的這筆紀錄嗎？`)) return;
    if (!await saveRecords(records.filter(r => r.id !== record.id))) return;
    if (record.id === editing?.id) resetForm();
    renderRecords();
    toast("已刪除紀錄");
  }

  $("clearAll").onclick = async () => {
    if (!confirm(`確定要清除所有日期共 ${records.length} 筆盤點紀錄嗎？\n清除後無法復原，庫存清單會保留。`)) return;
    if (!await saveRecords([])) return;
    if (editing) resetForm();
    dateSelect.value = "today";
    renderRecords();
    toast("已清除全部盤點紀錄");
  };

  function refreshDay() {
    const now = new Date();
    const changed = today !== dayKey(now);
    today = dayKey(now);
    $("today").dateTime = today;
    $("today").textContent = today.replace(/-/g, "/") + " 週" + "日一二三四五六"[now.getDay()];
    if (changed) renderRecords();
  }
  window.addEventListener("focus", refreshDay);
  setInterval(refreshDay, 60000);

  function scopeDate() {
    return dateSelect.value === "today" ? dayKey() : dateSelect.value;
  }
  function scopedRecords() {
    const date = scopeDate();
    return date === "all" ? records : records.filter(r => r.date === date);
  }

  function recordItem(record) {
    const item = el("li");
    const title = el("div", null, "record-title");
    title.append(el("strong", record.part), el("span", locationLabel(record.location), "location-tag"));
    if (record.flag) title.append(el("span", record.flag, "flag"));
    const numbers = el("div", null, "record-values");
    for (const [label, value, color] of [
      ["帳上", format(record.system)], ["實盤", format(record.actual)], ["盤盈虧", signed(record.diff), tone(record.diff)]
    ]) {
      const valueGroup = el("span", label + " ");
      valueGroup.append(el("b", value, color));
      numbers.append(valueGroup);
    }
    const tools = el("div", null, "record-tools");
    const time = el("time", dateTime(new Date(record.createdAt)));
    time.dateTime = new Date(record.createdAt).toISOString();
    const modify = el("button", "修改", "plain edit");
    const remove = el("button", "刪除", "plain danger");
    modify.onclick = () => edit(record);
    remove.onclick = () => removeRecord(record);
    tools.append(time, modify, remove);
    item.append(title, numbers, tools);
    return item;
  }

  function renderRecords() {
    const current = dateSelect.value;
    const dates = [...new Set(records.map(r => r.date))].filter(date => date !== today).sort().reverse();
    dateSelect.replaceChildren(new Option("今天", "today"), new Option("全部", "all"));
    for (const date of dates) dateSelect.add(new Option(date.replace(/-/g, "/"), date));
    dateSelect.value = current === "all" || dates.includes(current) ? current : "today";
    const history = dateSelect.value !== "today";
    dateSelect.classList.toggle("dated", history && dateSelect.value !== "all");
    $("scopeTitle").textContent = history ? dateSelect.value === "all" ? "全部紀錄" : "盤點紀錄" : "今日紀錄";
    const rows = scopedRecords();
    $("recordCount").textContent = rows.length + " 筆";
    $("export").disabled = $("copyRecords").disabled = !rows.length;
    $("empty").hidden = rows.length > 0;
    $("clearAll").hidden = !records.length;
    $("moreRecords").hidden = recordLimit >= rows.length;
    $("records").replaceChildren(...rows.slice(-recordLimit).reverse().map(recordItem));
  }
  dateSelect.onchange = () => {
    recordLimit = 30;
    renderRecords();
    $("records").scrollTop = 0;
  };
  $("moreRecords").onclick = () => {
    recordLimit += 30;
    renderRecords();
  };

  function exportTable() {
    const rows = scopedRecords();
    return [
      ["項次", "日期", "料號", "倉庫", "儲位", "系統帳上數", "實際盤點數", "盤盈虧", "備註"],
      ...rows.map((r, i) => [i + 1, tableDate(r.date), r.part, r.warehouse, r.location,
        r.system, r.actual, difference(r.actual, r.system), r.flag])
    ];
  }

  $("export").onclick = () => {
    refreshDay();
    if (!scopedRecords().length) return;
    try {
      const sheet = XLSX.utils.aoa_to_sheet(exportTable());
      sheet["!cols"] = [7, 10, 25, 13, 14, 16, 16, 14, 15].map(wch => ({ wch }));
      const book = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(book, sheet, "盤點紀錄");
      const data = XLSX.write(book, { type: "array", bookType: "xlsx" });
      const file = new Blob([data], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const link = document.createElement("a");
      const url = URL.createObjectURL(file);
      link.href = url;
      link.download = "盤點紀錄_" + (scopeDate() === "all" ? "全部" : scopeDate().replace(/-/g, "")) + ".xlsx";
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 60000);
    } catch {
      toast("匯出失敗，請改用複製到剪貼簿");
    }
  };

  function selectAll(input) {
    input.focus();
    input.select();
    input.setSelectionRange(0, input.value.length);
  }

  $("selectText").onclick = () => selectAll($("copyText"));
  $("copyRecords").onclick = async () => {
    refreshDay();
    if (!scopedRecords().length) return;
    await copyTable(exportTable());
  };
  async function copyTable(table) {
    const text = table.map(row => row.map(cell => String(cell ?? "").replace(/[\r\n\t]/g, " ")).join("\t")).join("\r\n");
    let copied = false;
    try {
      if (navigator.clipboard?.writeText) {
        await navigator.clipboard.writeText(text);
        copied = true;
      }
    } catch { /* 剪貼簿權限被拒絕，改用選取文字。 */ }
    if (!copied) {
      const input = el("textarea");
      input.readOnly = true;
      input.value = text;
      input.style.cssText = "position:fixed;top:0;left:0;width:1px;height:1px;opacity:0";
      document.body.append(input);
      try {
        selectAll(input);
        copied = document.execCommand("copy");
      } catch { /* 顯示手動複製視窗。 */ }
      input.remove();
    }
    if (copied) toast("已複製到剪貼簿");
    else {
      $("copyText").value = text;
      showDialog($("copyDialog"));
      selectAll($("copyText"));
    }
  };

  if (location.protocol === "https:" || location.protocol === "http:") {
    const manifest = document.createElement("link");
    manifest.rel = "manifest";
    manifest.href = "./manifest.webmanifest";
    document.head.append(manifest);
    if (window.isSecureContext && "serviceWorker" in navigator) {
      navigator.serviceWorker.register("./sw.js").catch(() => {
        toast("離線快取未啟用，目前仍可使用盤點功能");
      });
    }
  }

  initialize();
})();
