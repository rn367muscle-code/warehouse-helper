"use strict";

function setupIssues({ $, el, byPart, namespace, decimalQuantity, milli, signed, toast, copyTable, hasStock }) {
  const key = namespace + ":issues";
  const part = $("issuePart");
  const form = $("issueForm");
  const picker = $("returnOrders");
  let loaded;
  let data = { orders: [], index: -1 };
  let snapshot;
  const current = () => data.orders[data.index];
  const unfinished = () => current() && !current().completed ? data.index :
    data.orders.findIndex(order => !order.completed);

  const pages = ["count", "issue", "return"];
  for (const page of pages) {
    $(page + "Tab").onclick = () => {
      $("saveState").hidden = page === "count";
      if (page === "issue" && $("issuePage").hidden) openOrder(unfinished(), false);
      if (page === "return") listCompleted();
      for (const id of pages) {
        $(id + "Page").hidden = id !== page;
        $(id + "Tab").setAttribute("aria-pressed", id === page);
      }
    };
  }

  function save() {
    try {
      if (localStorage.getItem(key) !== snapshot) {
        $("saveState").textContent = "工單已在其他視窗變更，尚未儲存。請先複製明細再重新整理。";
        return;
      }
      const next = JSON.stringify(data);
      localStorage.setItem(key, next);
      snapshot = next;
      $("saveState").textContent = "已自動儲存";
    } catch {
      $("saveState").textContent = "儲存失敗，請檢查瀏覽器空間。";
    }
  }

  const normalize = StockImport.normalize;
  const headers = ["工單", "材料料號", "列印數量", "庫存數量", "主要庫存儲位"];
  const heading = value => normalize(value).replace(/[\s*:]/g, "");

  function* sheets(bytes) {
    const binary = (bytes[0] === 0x50 && bytes[1] === 0x4b) ||
      (bytes[0] === 0xd0 && bytes[1] === 0xcf);
    const encodings = bytes[0] === 0xff && bytes[1] === 0xfe ? ["utf-16le"] :
      bytes[0] === 0xfe && bytes[1] === 0xff ? ["utf-16be"] : ["utf-8", "big5"];
    for (const encoding of binary ? [null, 950] : encodings) {
      let book;
      try {
        let input = bytes;
        if (!binary) {
          input = new TextDecoder(encoding, { fatal: encoding === "utf-8" }).decode(bytes);
          if (/<frameset\b|Excel Workbook Frameset|<x:WorksheetSource/i.test(input)) {
            input = input.replace(/<\/?noframes\b[^>]*>/gi, "");
            if (!/<tr\b/i.test(input)) {
              const sheet = input.match(/sheet\d+\.html?/i)?.[0] || "sheet001.htm";
              yield { shell: "這是 Excel 網頁外殼，請選擇旁邊資料夾中的 " + sheet + "，或用 Excel 另存為 .xlsx 再匯入。" };
              return;
            }
          }
          if (/<tr\b/i.test(input)) {
            const start = input.search(/<table\b/i);
            input = start < 0 ? "<table>" + input + "</table>" : input.slice(start);
          }
        }
        book = XLSX.read(input, { type: binary ? "array" : "string", raw: true,
          cellFormula: false, cellHTML: false, ...(encoding === 950 ? { codepage: 950 } : {}) });
      } catch { continue; }
      const preferred = name => heading(name) === "工單明細";
      for (const name of book.SheetNames.sort((a,b) => preferred(b) - preferred(a))) {
        yield { rows: XLSX.utils.sheet_to_json(book.Sheets[name], { header: 1, defval: "" }) };
      }
    }
  }

  function parseDetail(bytes) {
    for (const { rows, shell } of sheets(bytes)) {
      if (shell) throw Error(shell);
      for (const [index, row] of rows.entries()) {
        const names = row.map(heading);
        const cols = headers.map(name => names.indexOf(name));
        if (cols.includes(-1)) continue;
        return mergeDetail(rows.slice(index + 1), cols);
      }
    }
    throw Error("找不到工單明細必要欄位，請確認同一列包含：" + headers.join("、"));
  }

  function mergeDetail(records, cols) {
    const numbers = new Set(), parts = new Map();
    function units(value, code) {
      if (!value) return null;
      if (!/^[+-]?(?:(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d*)?|\.\d+)$/.test(value))
        throw Error(code + " 的數量格式錯誤。");
      const n = Math.round(Number(value.replace(/,/g, "") + "e3"));
      if (!Number.isSafeInteger(n)) throw Error(code + " 的數量超出範圍。");
      return n;
    }
    for (const record of records) {
      const [number, code, plan, stock, bin] = cols.map(i => normalize(record[i]));
      if (!code) continue;
      if (number) numbers.add(number);
      if (!parts.has(code)) parts.set(code, { bins: new Set(), totals: new Map(), system: null });
      const item = parts.get(code);
      if (item.system == null && stock) item.system = units(stock, code) / 1000;
      if (bin) item.bins.add(bin);
      item.totals.set(number, (item.totals.get(number) || 0) + (units(plan, code) ?? 0));
    }
    if (!parts.size) throw Error("工單明細中沒有材料料號。");
    const rows = Array.from(parts, ([part, { bins, totals, system }]) => ({
      part, system, location: [...bins].join("、"), actual: null, returned: null,
      plan: [...totals.values()].reduce((a,b) => a+b, 0) / 1000,
      details: Array.from(totals, ([number, qty]) => ({ number, plan: qty / 1000 }))
    }));
    const name = (numbers.values().next().value || "工單明細") + (numbers.size > 1 ? " 等" + numbers.size + "張" : "");
    return { name, numbers: [...numbers], rows, imported: true };
  }

  const sort = $("issueSort");
  const lines = new Map();
  function replaceBatch(order) {
    sort.value = "original";
    if (current() && !current().completed) data.orders.splice(data.index, 1);
    if (order) {
      const base = order.name;
      let suffix = 1;
      while (data.orders.some(o => o.name === order.name)) order.name = base + " (" + ++suffix + ")";
      data.orders.unshift({ completed: false, ...order });
    }
    openOrder(order ? 0 : -1);
  }
  function canReplace() {
    const order = current();
    return !order || order.completed || (!order.rows.length && !order.imported) ||
      confirm("目前工單尚未完成，確定清除並開始新工單？");
  }
  $("newBatch").onclick = () => { if (canReplace()) replaceBatch(); };
  $("clearDetail").onclick = () => {
    if (confirm("確定清除目前匯入的工單明細並回到手動發料？")) replaceBatch();
  };
  $("importDetail").onclick = () => $("detailFile").click();
  async function confirmDuplicates(order) {
    const known = new Set();
    for (const existing of data.orders) {
      for (const number of existing.numbers) known.add(normalize(number));
      if (!existing.imported) known.add(normalize(existing.name));
    }
    const duplicates = order.numbers.filter(number => known.has(number));
    if (!duplicates.length) return true;

    const dialog = $("duplicateDialog");
    $("duplicateNumbers").textContent = duplicates.slice(0, 5).join("、") +
      (duplicates.length > 5 ? "…（共 " + duplicates.length + " 張）" : "");
    dialog.returnValue = "";
    dialog.showModal();
    await new Promise(resolve => dialog.addEventListener("close", resolve, { once: true }));
    return dialog.returnValue === "import";
  }

  $("detailFile").onchange = async event => {
    const file = event.target.files[0];
    event.target.value = "";
    if (!file) return;
    $("importError").hidden = true;
    try {
      const order = parseDetail(new Uint8Array(await file.arrayBuffer()));
      if (await confirmDuplicates(order) && canReplace()) replaceBatch(order);
    } catch (error) {
      $("importError").textContent = "匯入失敗：" + error.message;
      $("importError").hidden = false;
    }
  };

  function openOrder(index, persist = true) {
    data.index = index;
    if (persist) save();
    const order = current();
    $("outputName").textContent = order?.name ?? "";
    $("clearDetail").disabled = !order?.imported;
    $("detailHint").textContent = order?.imported ? "已合併為 " + order.rows.length + " 筆料號。" : "沒有 ERP 明細？直接在下方加入料號。";
    $("importError").hidden = $("unfinishedPrompt").hidden = true;
    hideOptions();
    form.reset();
    renderRows();
  }

  function lookup() {
    $("issueStockLink").textContent = hasStock()
      ? "已連動盤點庫存清單（可用於儲位比對與查帳數）"
      : "尚未匯入庫存清單，如需儲位比對可先至「盤點」頁匯入";
    $("stockHint").textContent = current()?.imported ? "掃描或輸入料號，跳至該筆實發量。" :
      hasStock() ? "帳數包含所有儲位，含空白儲位。" : "可手動輸入料號與發料量。";
  }
  const options = $("issuePartOptions");
  function hideOptions() {
    options.hidden = true;
    part.setAttribute("aria-expanded", "false");
    part.removeAttribute("aria-activedescendant");
    options.replaceChildren();
  }
  function showOptions() {
    hideOptions();
    const query = normalize(part.value);
    const order = current();
    if (!query || order?.completed) return;
    function addOption(code, detail) {
      const button = el("button", code);
      button.type = "button";
      button.tabIndex = -1;
      button.id = options.id + "-" + options.childElementCount;
      button.setAttribute("role", "option");
      if (detail) button.append(el("small", detail));
      button.onpointerdown = button.onmousedown = event => event.preventDefault();
      button.onclick = () => register(code);
      options.append(button);
    }
    for (const row of order?.rows ?? []) {
      if (!row.part.toUpperCase().includes(query)) continue;
      const location = locationInfo(row).label.split("、")[0] || "儲位 —";
      addOption(row.part, location + " · 應發量 " + (row.plan ?? "—"));
      if (options.childElementCount >= 50) break;
    }
    if (!order?.imported && hasStock()) {
      for (const code of byPart.keys()) {
        if (options.childElementCount >= 50) break;
        if (!lines.has(code) && code.toUpperCase().includes(query)) addOption(code);
      }
    }
    if (!options.childElementCount) return;
    options.hidden = false;
    options.scrollTop = 0;
    part.setAttribute("aria-expanded", "true");
  }
  part.oninput = () => {
    const { value, selectionStart, selectionEnd } = part;
    const upper = value.toUpperCase();
    if (upper !== value) {
      part.value = upper;
      part.setSelectionRange(value.slice(0, selectionStart).toUpperCase().length,
        value.slice(0, selectionEnd).toUpperCase().length);
    }
    showOptions();
  };
  part.onblur = hideOptions;
  document.addEventListener("pointerdown", event => {
    if (!options.hidden && event.target !== part && !options.contains(event.target)) hideOptions();
  });
  part.onkeydown = event => {
    if (event.isComposing || options.hidden) return;
    const active = options.querySelector('[aria-selected="true"]');
    if (event.key === "Escape") hideOptions();
    else if (event.key === "Enter" && active) active.click();
    else if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      const next = event.key === "ArrowDown" ? active?.nextElementSibling || options.firstElementChild :
        active?.previousElementSibling || options.lastElementChild;
      active?.removeAttribute("aria-selected");
      next.setAttribute("aria-selected", "true");
      part.setAttribute("aria-activedescendant", next.id);
      next.scrollIntoView({ block: "nearest" });
    } else return;
    event.preventDefault();
  };

  let highlightTimer;
  function register(value) {
    const code = normalize(value);
    if (!code) return toast("請輸入料號。");
    hideOptions();
    form.reset();
    $("unfinishedPrompt").hidden = true;
    if (current()?.completed) return toast("發料已完成，請先新增工單。");
    if (!current()) {
      replaceBatch({ name: "手動發料 " + new Date().toLocaleString("zh-TW"), numbers: [], rows: [] });
    }
    const order = current();
    if (!lines.has(code)) {
      if (order.imported) {
        $("unfinishedPrompt").textContent = "此料號不在目前工單明細中";
        $("unfinishedPrompt").hidden = false;
        $("unfinishedPrompt").scrollIntoView({ block: "nearest" });
        return;
      }
      const bins = byPart.get(code);
      const system = bins ? [...bins.values()].reduce((sum, bin) => sum + bin.units, 0) / 1000 : null;
      const location = bins ? [...bins.keys()].filter(Boolean).join("、") : "";
      order.rows.push({ part: code, system, location, actual: null, plan: null, returned: null });
      save();
      renderRows();
    }
    const line = lines.get(code);
    clearTimeout(highlightTimer);
    $("issueRows").querySelector(".located")?.classList.remove("located");
    line.classList.add("located");
    line.querySelector("label:last-child input").focus();
    line.scrollIntoView({ block: "center" });
    highlightTimer = setTimeout(() => line.classList.remove("located"), 1800);
  }
  form.onsubmit = event => {
    event.preventDefault();
    register(part.value);
  };

  function progress() {
    const order = current();
    const rows = order?.rows ?? [];
    const done = rows.filter(row => row.actual != null).length;
    $("orderProgress").textContent = (order?.completed ? "發料已完成，" : "") +
      "已填實發量 " + done + " / " + rows.length + " 筆";
    $("finishOrderBtn").disabled = !rows.length || !!order?.completed;
    $("copyIssue").disabled = $("exportIssue").disabled = !rows.length;
  }
  function stockStatus(row) {
    if (row.system == null) return "";
    if (row.actual != null && row.actual > row.system) return "surplus";
    if (row.plan != null && row.plan > row.system) return "shortage";
    return "";
  }
  $("finishOrderBtn").onclick = () => {
    const rows = current()?.rows;
    if (!rows?.length) return;
    const pending = rows.filter(row => row.actual == null);
    const shortages = rows.filter(row => stockStatus(row) === "shortage");
    const surpluses = rows.filter(row => stockStatus(row) === "surplus");
    const codes = list => list.map(row => row.part).join("、");
    const summary = $("finishSummary");
    summary.replaceChildren(
      el("div", "未完成筆數：" + pending.length + (pending.length ? "（" + codes(pending) + "）" : ""))
    );
    if (shortages.length) summary.append(el("div", "庫存不足：" + codes(shortages), "loss"));
    if (surpluses.length) {
      summary.append(el("div", surpluses.length + " 筆實發大於帳數（需盤盈）：" + codes(surpluses), "surplus"));
    }
    if (!shortages.length && !surpluses.length) summary.append(el("div", "庫存全數足夠"));
    $("finishDialog").showModal();
  };
  $("revise").onclick = () => $("finishDialog").close();
  $("completeIssue").onclick = () => {
    $("finishDialog").close();
    $("unfinishedPrompt").hidden = true;
    current().completed = true;
    save();
    renderRows();
  };

  function quantityField(row, field, title, onChange = progress) {
    const label = el("label", title);
    const input = el("input");
    input.inputMode = "decimal";
    input.value = row[field] ?? "";
    input.oninput = () => {
      const text = StockImport.normalize(input.value);
      const value = text ? decimalQuantity(text) : null;
      const invalid = Number.isNaN(value);
      input.setCustomValidity(invalid ? "請輸入大於或等於 0 的數量，最多 3 位小數。" : "");
      if (invalid) return;
      row[field] = value;
      onChange();
      save();
    };
    input.onblur = () => {
      if (!input.validity.valid) toast(input.validationMessage + "已還原原值。");
      input.value = row[field] ?? "";
      input.setCustomValidity("");
    };
    label.append(input);
    return label;
  }
  function locationInfo(row) {
    const locations = new Set((row.location || "").split("、").map(normalize).filter(Boolean));
    const label = locations.size ? "儲位 " + [...locations].join("、") : "";
    if (!hasStock()) return { label };
    const bins = byPart.get(row.part);
    if (!bins) return { label, hint: "盤點清單無此料號" };
    const stock = [...new Set([...bins.keys()].map(normalize).filter(Boolean))];
    if (!stock.length) return { label };
    if (!locations.size) return { label: "儲位 " + stock.join("、") };
    const extras = stock.filter(bin => !locations.has(bin));
    if (!extras.length) return { label };
    const prefix = extras.length === stock.length ? "盤點清單儲位：" : "清單另有儲位：";
    return { label, hint: prefix + extras.join("、") };
  }

  function sortRows() {
    const rows = [...(current()?.rows ?? [])];
    const natural = (a, b) => a.localeCompare(b, "en", { numeric: true });
    const byCode = (a, b) => a.part < b.part ? -1 : a.part > b.part ? 1 : 0;
    if (sort.value === "part") rows.sort(byCode);
    if (sort.value === "plan") {
      rows.sort((a, b) => (a.plan ?? Infinity) - (b.plan ?? Infinity) || byCode(a, b));
    }
    if (sort.value === "location") {
      const labels = new Map(rows.map(row => [row, locationInfo(row).label]));
      rows.sort((a, b) => {
        const left = labels.get(a), right = labels.get(b);
        return Number(!left) - Number(!right) || natural(left, right);
      });
    }
    const fragment = document.createDocumentFragment();
    for (const row of rows) fragment.append(lines.get(row.part));
    $("issueRows").replaceChildren(fragment);
  }
  sort.onchange = sortRows;

  function renderRows() {
    lookup();
    const rows = current()?.rows ?? [];
    lines.clear();
    sort.hidden = !rows.length;
    $("issueHeading").hidden = !rows.length && !$("outputName").textContent;
    progress();
    for (const row of rows) {
      const line = el("div", null, "issueRow");
      line.dataset.part = row.part;
      const header = el("div", null, "issueBar");
      const remove = el("button", "移除", "plain danger");
      remove.onclick = () => {
        if (!confirm("確定移除「" + row.part + "」這筆明細？")) return;
        rows.splice(rows.indexOf(row), 1);
        if (!rows.length) return replaceBatch();
        save();
        renderRows();
      };
      header.append(el("strong", row.part));
      const { label, hint } = locationInfo(row);
      if (label) header.append(el("small", label));
      const badge = el("span");
      header.append(badge);
      if (row.details) {
        const tag = el("button", row.details.length + "張");
        tag.onclick = () => {
          $("detailTitle").textContent = row.part;
          const list = $("detailList");
          list.replaceChildren();
          let total = 0;
          for (const detail of row.details) {
            total += milli(detail.plan);
            const item = el("div", null, "issueBar");
            item.append(el("strong", detail.number || "未填工單號"), el("span", "應發量 " + detail.plan));
            list.append(item);
          }
          list.append(el("div", "總計應發量 " + total / 1000));
          $("workDetails").showModal();
        };
        header.append(tag);
      } else if (!current().completed) header.append(remove);
      function updateStock() {
        const status = stockStatus(row);
        badge.hidden = !status;
        badge.className = status;
        badge.textContent = status === "surplus" ? "需盤盈" : status === "shortage" ? "庫存不足" : "";
        line.classList.toggle("insufficient", status === "shortage");
      }
      function changed() {
        updateStock();
        progress();
      }
      updateStock();
      const fields = el("div", null, "quantities");
      const system = el("div", "帳數");
      system.append(el("span", row.system ?? "查無此料號", row.system == null ? "balance loss" : "balance"));
      fields.append(system, quantityField(row, "plan", "應發量", changed), quantityField(row, "actual", "實發量", changed));
      if (current().completed) fields.querySelectorAll("input").forEach(input => input.readOnly = true);
      line.append(header);
      if (hint) line.append(el("div", hint, "locationHint"));
      line.append(fields);
      lines.set(row.part, line);
    }
    sortRows();
  }

  function table() {
    return [["料號", "帳數", "應發量", "實發量"], ...current().rows.map(row => [row.part, row.system, row.plan, row.actual])];
  }
  $("copyIssue").onclick = () => copyTable(table());
  $("exportIssue").onclick = () => exportSheet(table(), "發料", "發料_" + current().name);

  function exportSheet(values, title, filename) {
    try {
      const sheet = XLSX.utils.aoa_to_sheet(values);
      sheet["!cols"] = [26, 16, 16, 16].map(wch => ({ wch }));
      const book = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(book, sheet, title);
      XLSX.writeFile(book, filename.replace(/[\\/:*?"<>|]/g, "_") + ".xlsx");
    } catch {
      toast("匯出失敗，請改用複製到剪貼簿");
    }
  }

  function listCompleted() {
    const orders = data.orders.filter(order => order.completed === true);
    picker.replaceChildren(...orders.map(order => new Option(order.name, order.name)));
    picker.hidden = !orders.length;
    $("returnMessage").textContent = orders.length ? "" : "尚無已完成的已發料工單，請先在發料頁完成發料。";
    if (orders.includes(loaded)) {
      picker.value = loaded.name;
      renderReturn();
    } else clearReturn();
  }
  function clearReturn() {
    loaded = null;
    $("returnDetail").hidden = $("returnOutput").hidden = true;
  }
  picker.onchange = clearReturn;
  $("loadReturn").onclick = () => {
    loaded = data.orders.find(order => order.completed === true && order.name === picker.value);
    if (loaded) renderReturn();
    else listCompleted();
  };

  function result(row) {
    if (row.actual == null || row.returned == null || row.plan == null) return null;
    return (milli(row.plan) - (milli(row.actual) - milli(row.returned))) / 1000;
  }
  function renderReturn() {
    $("returnDetail").hidden = $("returnOutput").hidden = false;
    $("returnName").textContent = loaded.name;
    $("returnRows").replaceChildren();
    for (const row of loaded.rows) {
      const line = el("div", null, "issueRow");
      line.dataset.part = row.part;
      const fields = el("div", null, "quantities");
      const system = el("div", "帳數");
      system.append(el("span", row.system ?? "查無此料號", "balance"));
      const actual = el("div", "實發量");
      actual.append(el("span", row.actual ?? "—", "balance"));
      const amount = el("div", "盤盈盤損");
      const total = el("b");
      amount.append(total);
      const note = el("div", null, "loss lossNote");
      function update() {
        const value = result(row);
        total.textContent = value == null ? "—" : signed(value);
        total.className = value < 0 ? "loss" : "";
        note.textContent = row.actual != null && row.returned > row.actual ? "回料量大於發料量，請核對。" : "";
        note.hidden = !note.textContent;
      }
      function changed() {
        update();
        preview();
      }
      fields.append(system, quantityField(row, "plan", "應發量", changed), actual,
        quantityField(row, "returned", "回料量", changed), amount);
      line.append(el("strong", row.part), fields, note);
      update();
      $("returnRows").append(line);
    }
    preview();
  }

  const titles = ["料號", "發料量", "回料量", "盤盈盤損"];
  function returnTable() {
    return [titles, ...loaded.rows.map(row => [row.part, row.actual, row.returned, result(row)])];
  }
  function preview() {
    const [head, ...rows] = returnTable();
    const output = $("returnOutput").querySelector("table");
    output.tHead.replaceChildren();
    output.tBodies[0].replaceChildren();
    const header = output.tHead.insertRow();
    head.forEach(title => header.append(el("th", title)));
    for (const values of rows) {
      const tr = output.tBodies[0].insertRow();
      values.forEach(value => tr.append(el("td", value)));
      tr.lastChild.className = values[3] < 0 ? "loss" : "";
    }
    $("copyReturn").disabled = $("exportReturn").disabled = !rows.length;
  }
  $("copyReturn").onclick = () => copyTable(returnTable());
  $("exportReturn").onclick = () => exportSheet(returnTable(), "回料盤損", "發料盤損_" + loaded.name);

  try {
    snapshot = localStorage.getItem(key);
    if (snapshot) {
      const saved = JSON.parse(snapshot);
      if (!Array.isArray(saved.orders) || !saved.orders.every(order => Array.isArray(order.rows))) throw Error();
      for (const order of saved.orders) {
        order.numbers ??= [order.name];
        order.step = 2;
      }
      data = saved;
    }
  } catch {
    snapshot = undefined;
    $("saveState").textContent = "無法讀取本機工單，請檢查瀏覽器儲存設定。";
  }
  openOrder(unfinished(), false);
  return {
    active: () => !$("issuePage").hidden,
    lookup,
    scan: register
  };
}
