(function () {
  "use strict";

  var DATA_FILE = "consolidated_leads.xlsx";

  var COLUMNS = [
    { key: "Registrant Name", type: "string" },
    { key: "Company", type: "string" },
    { key: "Job Title", type: "string" },
    { key: "Attended", type: "attended" },
    { key: "Minutes Attended", type: "number" },
    { key: "Polling Interest", type: "string" },
    { key: "Sales Notes", type: "string" },
    { key: "Priority", type: "priority" }
  ];

  var PRIORITY_RANK = { High: 3, Medium: 2, Low: 1 };

  var state = {
    rows: [],
    sortKey: "Priority",
    sortDir: "desc",
    search: "",
    priorities: { High: true, Medium: true, Low: true },
    attendance: "All"
  };

  var els = {};

  document.addEventListener("DOMContentLoaded", init);

  function init() {
    els.sourceLabel = document.getElementById("sourceLabel");
    els.fileInput = document.getElementById("fileInput");
    els.fileLoadBtn = document.getElementById("fileLoadBtn");
    els.searchInput = document.getElementById("searchInput");
    els.priorityFilter = document.getElementById("priorityFilter");
    els.attendanceFilter = document.getElementById("attendanceFilter");
    els.resetFilters = document.getElementById("resetFilters");
    els.resultCount = document.getElementById("resultCount");
    els.tbody = document.getElementById("leadsBody");
    els.table = document.getElementById("leadsTable");

    els.fileLoadBtn.addEventListener("click", function () {
      els.fileInput.click();
    });
    els.fileInput.addEventListener("change", onFileChosen);
    els.searchInput.addEventListener("input", debounce(onSearchChange, 150));
    els.priorityFilter.addEventListener("change", onPriorityChange);
    els.attendanceFilter.addEventListener("change", onAttendanceChange);
    els.resetFilters.addEventListener("click", resetFilters);

    var headers = els.table.querySelectorAll("thead th");
    headers.forEach(function (th) {
      th.addEventListener("click", function () { onSortClick(th.dataset.key); });
      th.addEventListener("keydown", function (e) {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          onSortClick(th.dataset.key);
        }
      });
    });

    loadFromServer();
  }

  function loadFromServer() {
    fetch(DATA_FILE, { cache: "no-store" })
      .then(function (res) {
        if (!res.ok) throw new Error("HTTP " + res.status);
        return res.arrayBuffer();
      })
      .then(function (buf) {
        var rows = parseWorkbook(buf);
        setSourceLabel(DATA_FILE + " — " + rows.length + " leads");
        setData(rows);
      })
      .catch(function () {
        setSourceLabel("Couldn't auto-load " + DATA_FILE + ". Use “Load spreadsheet…” below.");
        showEmpty("No data loaded yet. Click “Load spreadsheet…” to open consolidated_leads.xlsx.");
      });
  }

  function onFileChosen(e) {
    var file = e.target.files[0];
    if (!file) return;
    var reader = new FileReader();
    reader.onload = function (evt) {
      try {
        var rows = parseWorkbook(evt.target.result);
        setSourceLabel(file.name + " — " + rows.length + " leads");
        setData(rows);
      } catch (err) {
        setSourceLabel("Failed to read " + file.name + ": " + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function setSourceLabel(text) {
    els.sourceLabel.textContent = text;
  }

  function parseWorkbook(arrayBuffer) {
    var wb = XLSX.read(arrayBuffer, { type: "array" });
    var sheet = wb.Sheets[wb.SheetNames[0]];
    var raw = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    return raw.map(normalizeRow);
  }

  // Maps loosely-matching source headers (case/space/punctuation-insensitive)
  // onto the canonical column keys this dashboard expects.
  function normalizeRow(raw) {
    var lookup = {};
    Object.keys(raw).forEach(function (k) {
      lookup[canonicalize(k)] = raw[k];
    });

    var row = {};
    COLUMNS.forEach(function (col) {
      row[col.key] = lookup[canonicalize(col.key)];
    });

    row["Attended"] = normalizeAttended(row["Attended"]);
    row["Minutes Attended"] = normalizeNumber(row["Minutes Attended"]);
    row["Priority"] = normalizePriority(row["Priority"]);
    ["Registrant Name", "Company", "Job Title", "Polling Interest", "Sales Notes"].forEach(function (k) {
      row[k] = (row[k] === undefined || row[k] === null) ? "" : String(row[k]).trim();
    });
    return row;
  }

  function canonicalize(s) {
    return String(s || "").trim().toLowerCase().replace(/[^a-z0-9]/g, "");
  }

  function normalizeAttended(v) {
    if (typeof v === "boolean") return v ? "Yes" : "No";
    var s = String(v == null ? "" : v).trim().toLowerCase();
    if (s === "yes" || s === "y" || s === "true" || s === "1") return "Yes";
    return "No";
  }

  function normalizeNumber(v) {
    var n = typeof v === "number" ? v : parseFloat(v);
    return isNaN(n) ? 0 : n;
  }

  function normalizePriority(v) {
    var s = String(v == null ? "" : v).trim().toLowerCase();
    if (s === "high") return "High";
    if (s === "medium" || s === "med") return "Medium";
    if (s === "low") return "Low";
    return v ? String(v).trim() : "Unspecified";
  }

  function setData(rows) {
    state.rows = rows;
    updateSummary(rows);
    render();
  }

  function updateSummary(rows) {
    var total = rows.length;
    var high = rows.filter(function (r) { return r.Priority === "High"; }).length;
    var medium = rows.filter(function (r) { return r.Priority === "Medium"; }).length;
    var low = rows.filter(function (r) { return r.Priority === "Low"; }).length;
    document.getElementById("statTotal").textContent = total;
    document.getElementById("statHigh").textContent = high;
    document.getElementById("statMedium").textContent = medium;
    document.getElementById("statLow").textContent = low;
  }

  function onSearchChange(e) {
    state.search = e.target.value.trim().toLowerCase();
    render();
  }

  function onPriorityChange() {
    var boxes = els.priorityFilter.querySelectorAll("input[type=checkbox]");
    boxes.forEach(function (box) { state.priorities[box.value] = box.checked; });
    render();
  }

  function onAttendanceChange() {
    var checked = els.attendanceFilter.querySelector("input:checked");
    state.attendance = checked ? checked.value : "All";
    render();
  }

  function resetFilters() {
    state.search = "";
    state.attendance = "All";
    state.priorities = { High: true, Medium: true, Low: true };
    els.searchInput.value = "";
    els.attendanceFilter.querySelector('input[value="All"]').checked = true;
    els.priorityFilter.querySelectorAll("input[type=checkbox]").forEach(function (box) {
      box.checked = true;
    });
    render();
  }

  function onSortClick(key) {
    if (state.sortKey === key) {
      state.sortDir = state.sortDir === "asc" ? "desc" : "asc";
    } else {
      state.sortKey = key;
      state.sortDir = "asc";
    }
    render();
  }

  function getFiltered() {
    return state.rows.filter(function (row) {
      if (row.Priority in PRIORITY_RANK && !state.priorities[row.Priority]) return false;
      if (state.attendance !== "All" && row.Attended !== state.attendance) return false;
      if (state.search) {
        var name = (row["Registrant Name"] || "").toLowerCase();
        var company = (row["Company"] || "").toLowerCase();
        if (name.indexOf(state.search) === -1 && company.indexOf(state.search) === -1) return false;
      }
      return true;
    });
  }

  function getSortValue(row, key, type) {
    if (type === "number") return row[key];
    if (type === "priority") return PRIORITY_RANK[row[key]] || 0;
    if (type === "attended") return row[key] === "Yes" ? 1 : 0;
    return (row[key] || "").toString().toLowerCase();
  }

  function sortRows(rows) {
    var col = COLUMNS.find(function (c) { return c.key === state.sortKey; });
    var type = col ? col.type : "string";
    var dir = state.sortDir === "asc" ? 1 : -1;
    var key = state.sortKey;
    return rows.slice().sort(function (a, b) {
      var av = getSortValue(a, key, type);
      var bv = getSortValue(b, key, type);
      if (av < bv) return -1 * dir;
      if (av > bv) return 1 * dir;
      return 0;
    });
  }

  function render() {
    updateSortIndicators();
    var filtered = sortRows(getFiltered());
    renderRows(filtered);
    els.resultCount.textContent = filtered.length === state.rows.length
      ? filtered.length + " lead" + (filtered.length === 1 ? "" : "s")
      : "Showing " + filtered.length + " of " + state.rows.length + " leads";
  }

  function updateSortIndicators() {
    var headers = els.table.querySelectorAll("thead th");
    headers.forEach(function (th) {
      if (th.dataset.key === state.sortKey) {
        th.setAttribute("aria-sort", state.sortDir === "asc" ? "ascending" : "descending");
      } else {
        th.removeAttribute("aria-sort");
      }
    });
  }

  function renderRows(rows) {
    els.tbody.innerHTML = "";
    if (!rows.length) {
      showEmpty(state.rows.length ? "No leads match the current filters." : "No data loaded.");
      return;
    }
    var frag = document.createDocumentFragment();
    rows.forEach(function (row) {
      frag.appendChild(buildRow(row));
    });
    els.tbody.appendChild(frag);
  }

  function buildRow(row) {
    var tr = document.createElement("tr");
    var priorityClass = { High: "priority-high", Medium: "priority-medium", Low: "priority-low" }[row.Priority];
    if (priorityClass) tr.className = priorityClass;

    appendCell(tr, row["Registrant Name"]);
    appendCell(tr, row["Company"]);
    appendCell(tr, row["Job Title"]);

    var attendedTd = document.createElement("td");
    var attendedSpan = document.createElement("span");
    attendedSpan.className = row.Attended === "Yes" ? "attended-yes" : "attended-no";
    attendedSpan.textContent = row.Attended;
    attendedTd.appendChild(attendedSpan);
    tr.appendChild(attendedTd);

    var minutesTd = document.createElement("td");
    minutesTd.className = "col-numeric";
    minutesTd.textContent = row["Minutes Attended"];
    tr.appendChild(minutesTd);

    appendCell(tr, row["Polling Interest"]);

    var notesTd = document.createElement("td");
    notesTd.className = "col-notes";
    notesTd.textContent = row["Sales Notes"];
    tr.appendChild(notesTd);

    var priorityTd = document.createElement("td");
    var badgeMap = { High: "badge--high", Medium: "badge--medium", Low: "badge--low" };
    var badge = document.createElement("span");
    badge.className = "badge " + (badgeMap[row.Priority] || "");
    badge.textContent = row.Priority;
    priorityTd.appendChild(badge);
    tr.appendChild(priorityTd);

    return tr;
  }

  function appendCell(tr, text) {
    var td = document.createElement("td");
    td.textContent = text;
    tr.appendChild(td);
  }

  function showEmpty(message) {
    els.tbody.innerHTML = "";
    var tr = document.createElement("tr");
    tr.className = "empty-row";
    var td = document.createElement("td");
    td.colSpan = COLUMNS.length;
    td.textContent = message;
    tr.appendChild(td);
    els.tbody.appendChild(tr);
    els.resultCount.textContent = "";
  }

  function debounce(fn, wait) {
    var t;
    return function () {
      var args = arguments, ctx = this;
      clearTimeout(t);
      t = setTimeout(function () { fn.apply(ctx, args); }, wait);
    };
  }
})();
