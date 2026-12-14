const MAX_FILES = 20;
const MAX_FILE_BYTES = 25 * 1024 * 1024;
const ACCEPTED_EXTENSIONS = new Set([".xlsx", ".xlsm", ".xls", ".csv"]);

const fileInput = document.querySelector("#fileInput");
const dropZone = document.querySelector("#dropZone");
const chooseFilesButton = document.querySelector("#chooseFilesButton");
const clearFilesButton = document.querySelector("#clearFilesButton");
const fileConfigurations = document.querySelector("#fileConfigurations");
const statusMessage = document.querySelector("#statusMessage");
const startDateInput = document.querySelector("#startDate");
const endDateInput = document.querySelector("#endDate");
const startDateButton = document.querySelector("#startDateButton");
const endDateButton = document.querySelector("#endDateButton");
const dateTimeDialog = document.querySelector("#dateTimeDialog");
const helpDialog = document.querySelector("#helpDialog");
const dateTimeDialogTitle = document.querySelector("#dateTimeDialogTitle");
const calendarMonthLabel = document.querySelector("#calendarMonthLabel");
const calendarDays = document.querySelector("#calendarDays");
const hourSelect = document.querySelector("#hourSelect");
const minuteSelect = document.querySelector("#minuteSelect");
const secondSelect = document.querySelector("#secondSelect");
const confirmDateTimeButton = document.querySelector("#confirmDateTimeButton");
const filterButton = document.querySelector("#filterButton");
const resultsPanel = document.querySelector("#resultsPanel");
const resultsSummary = document.querySelector("#resultsSummary");
const resultFiles = document.querySelector("#resultFiles");
const downloadAllButton = document.querySelector("#downloadAllButton");

let selectedFiles = [];
let inspectedFiles = [];
let processedResults = [];
let isInspecting = false;
let isFiltering = false;
let activeDateTime = null;
let selectedPickerDate = "";
let displayedMonth = new Date();

populateTimeOptions(hourSelect, 23);
populateTimeOptions(minuteSelect, 59);
populateTimeOptions(secondSelect, 59);

chooseFilesButton.addEventListener("click", () => fileInput.click());
dropZone.addEventListener("click", (event) => {
  if (!event.target.closest("button")) {
    fileInput.click();
  }
});
dropZone.addEventListener("keydown", (event) => {
  if (event.key === "Enter" || event.key === " ") {
    event.preventDefault();
    fileInput.click();
  }
});

fileInput.addEventListener("change", () => {
  setSelectedFiles([...fileInput.files]);
  fileInput.value = "";
});

clearFilesButton.addEventListener("click", () => {
  setSelectedFiles([]);
});

for (const eventName of ["dragenter", "dragover"]) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.add("is-dragging");
  });
}

for (const eventName of ["dragleave", "drop"]) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.remove("is-dragging");
  });
}

dropZone.addEventListener("drop", (event) => {
  setSelectedFiles([...event.dataTransfer.files]);
});

fileConfigurations.addEventListener("change", (event) => {
  const changedSelect = event.target.closest(".header-row-select");
  if (changedSelect) {
    const sheetConfig = changedSelect.closest(".sheet-config");
    const fileIndex = Number(sheetConfig.dataset.fileIndex);
    const sheetIndex = Number(sheetConfig.dataset.sheetIndex);
    const file = inspectedFiles.find((item) => item.file_index === fileIndex);
    const sheet = file?.sheets.find((item) => item.sheet_index === sheetIndex);
    populateDateColumns(sheetConfig, sheet, Number(changedSelect.value));
  }
  clearResults();
  updateFilterButton();
});

for (const input of [startDateInput, endDateInput]) {
  input.addEventListener("change", () => {
    clearResults();
    updateFilterButton();
  });
}

startDateButton.addEventListener("click", () => openDateTimePicker("start"));
endDateButton.addEventListener("click", () => openDateTimePicker("end"));
document.querySelector("#openHelpButton").addEventListener("click", () => helpDialog.showModal());
document.querySelector("#closeHelpDialog").addEventListener("click", () => helpDialog.close());
document.querySelector("#dismissHelpButton").addEventListener("click", () => helpDialog.close());
document.querySelector("#closeDateTimeDialog").addEventListener("click", () => dateTimeDialog.close());
document.querySelector("#cancelDateTimeButton").addEventListener("click", () => dateTimeDialog.close());
document.querySelector("#previousMonthButton").addEventListener("click", () => changeCalendarMonth(-1));
document.querySelector("#nextMonthButton").addEventListener("click", () => changeCalendarMonth(1));
calendarDays.addEventListener("click", selectCalendarDate);
confirmDateTimeButton.addEventListener("click", confirmDateTime);
dateTimeDialog.addEventListener("click", (event) => {
  if (event.target === dateTimeDialog) {
    dateTimeDialog.close();
  }
});
helpDialog.addEventListener("click", (event) => {
  if (event.target === helpDialog) {
    helpDialog.close();
  }
});

filterButton.addEventListener("click", filterSelectedFiles);
downloadAllButton.addEventListener("click", downloadAllResults);

function setSelectedFiles(files) {
  const validFiles = [];
  const errors = [];

  for (const file of files) {
    const extension = `.${file.name.split(".").pop()}`.toLowerCase();
    if (!ACCEPTED_EXTENSIONS.has(extension)) {
      errors.push(`${file.name} 的格式不受支持。`);
      continue;
    }
    if (file.size > MAX_FILE_BYTES) {
      errors.push(`${file.name} 超过 25 MB。`);
      continue;
    }
    validFiles.push(file);
  }

  if (files.length > MAX_FILES) {
    showStatus(`一次最多选择 ${MAX_FILES} 个文件，请重新选择。`, "error");
    return;
  }

  selectedFiles = validFiles;
  inspectedFiles = [];
  clearResults();
  renderFileConfigurations();

  if (errors.length) {
    showStatus(errors.join(" "), "error");
  } else if (!selectedFiles.length) {
    showStatus("请选择 Excel 或 CSV 文件后开始。", "info");
  } else {
    hideStatus();
  }

  updateFileControls();
  updateFilterButton();
  if (selectedFiles.length) {
    inspectSelectedFiles();
  }
}

async function inspectSelectedFiles() {
  isInspecting = true;
  inspectedFiles = [];
  renderFileConfigurations();
  updateFileControls();
  updateFilterButton();
    showStatus("正在本地读取工作表、表头和 CSV 内容…", "loading");

  try {
    inspectedFiles = await runLocalTask("inspect", { files: selectedFiles }, (progress) => {
      showStatus(`正在本地读取第 ${progress.current} / ${progress.total} 份表格…`, "loading");
    });
    renderFileConfigurations();
    const failedFiles = inspectedFiles.filter((file) => file.error);
    if (failedFiles.length) {
      showStatus(
        `${failedFiles.length} 份文件无法读取。请检查格式、文件状态或加密设置。`,
        "error",
      );
    } else {
      showStatus("文件已在本地读取。请确认每个工作表的表头行和日期列。", "success");
    }
  } catch (error) {
    showStatus(error.message || "读取文件失败，请重试。", "error");
  } finally {
    isInspecting = false;
    renderFileConfigurations();
    updateFileControls();
    updateFilterButton();
  }
}

function runLocalTask(task, payload, onProgress) {
  return new Promise((resolve, reject) => {
    const worker = new Worker("/static/processor-worker.js");
    const fileResults = [];

    worker.addEventListener("message", (event) => {
      const message = event.data;
      if (message.type === "progress") {
        onProgress?.(message);
      } else if (message.type === "file-result") {
        fileResults[message.result.file_index] = message.result;
      } else if (message.type === "complete") {
        worker.terminate();
        resolve(fileResults);
      } else if (message.type === "fatal") {
        worker.terminate();
        reject(new Error(message.message));
      }
    });

    worker.addEventListener("error", () => {
      worker.terminate();
      reject(new Error("本地处理程序启动失败，请刷新页面后重试。"));
    }, { once: true });

    worker.postMessage({ task, ...payload });
  });
}

function renderFileConfigurations() {
  clearResults();
  clearFilesButton.hidden = selectedFiles.length === 0;
  if (!selectedFiles.length) {
    fileConfigurations.replaceChildren();
    return;
  }

  if (isInspecting || !inspectedFiles.length) {
    fileConfigurations.replaceChildren();
    return;
  }

  const cards = inspectedFiles.map((file) => {
    const card = document.createElement("article");
    card.className = "file-card";
    card.innerHTML = `
      <div class="file-card-header">
        <div class="file-card-title">
          <p class="file-name" title="${escapeHtml(file.filename)}">${escapeHtml(file.filename)}</p>
          <p class="file-meta">${file.sheets ? `${file.sheets.length} 个工作表` : "无法读取"}</p>
        </div>
      </div>
      ${file.error ? `<p class="file-error">${escapeHtml(file.error)}</p>` : ""}
      ${file.sheets ? file.sheets.map((sheet) => renderSheetConfiguration(file, sheet)).join("") : ""}
    `;
    return card;
  });
  fileConfigurations.replaceChildren(...cards);
  updateFilterButton();
}

function renderSheetConfiguration(file, sheet) {
  const headerOptions = sheet.header_options || [];
  const selectedHeaderRow = sheet.default_header_row ?? headerOptions[0]?.row_number;
  const selectedOption = headerOptions.find((option) => option.row_number === selectedHeaderRow);
  const dateColumns = selectedOption?.columns || [];
  const selectedDateColumn =
    selectedOption?.suggested_date_column_index ?? dateColumns[0]?.column_index;
  const hasAutomaticDateColumn = sheet.default_date_column_index !== null;
  const checked = sheet.include_by_default;
  const headerChoices = headerOptions
    .map(
      (option) =>
        `<option value="${option.row_number}" ${option.row_number === selectedHeaderRow ? "selected" : ""}>第 ${option.row_number} 行</option>`,
    )
    .join("");
  const dateChoices = dateColumns
    .map(
      (column) =>
        `<option value="${column.column_index}" ${column.column_index === selectedDateColumn ? "selected" : ""}>${escapeHtml(column.label)}</option>`,
    )
    .join("");

  return `
    <div class="sheet-config" data-file-index="${file.file_index}" data-sheet-index="${sheet.sheet_index}">
      <label class="sheet-toggle">
        <input class="include-sheet" type="checkbox" ${checked ? "checked" : ""} ${headerOptions.length ? "" : "disabled"} />
        <span title="${escapeHtml(sheet.sheet_name)}">${escapeHtml(sheet.sheet_name)}</span>
      </label>
      <label class="sheet-control">
        <span>表头行</span>
        <select class="header-row-select" ${headerOptions.length ? "" : "disabled"}>
          ${headerChoices || '<option value="">未找到表头</option>'}
        </select>
      </label>
      <label class="sheet-control">
        <span>日期列</span>
        <select class="date-column-select" ${dateColumns.length ? "" : "disabled"}>
          ${dateChoices || '<option value="">请选择表头行</option>'}
        </select>
      </label>
      <p class="sheet-hint">${
        hasAutomaticDateColumn
          ? "已根据列名预选日期列，请确认后筛选。"
          : "未自动识别日期列，请手动选择日期所在列。"
      }</p>
    </div>
  `;
}

function populateDateColumns(sheetConfig, sheet, headerRow) {
  const dateSelect = sheetConfig.querySelector(".date-column-select");
  const option = sheet?.header_options.find((item) => item.row_number === headerRow);
  const columns = option?.columns || [];
  dateSelect.replaceChildren();
  for (const column of columns) {
    const element = document.createElement("option");
    element.value = String(column.column_index);
    element.textContent = column.label;
    dateSelect.append(element);
  }
  dateSelect.disabled = columns.length === 0;
}

async function filterSelectedFiles() {
  if (isFiltering || !selectedFiles.length) {
    return;
  }
  const startDateTime = startDateInput.value;
  const endDateTime = endDateInput.value;
  if (!startDateTime || !endDateTime) {
    showStatus("请选择开始和结束日期。", "error");
    return;
  }
  if (startDateTime > endDateTime) {
    showStatus("开始时间不能晚于结束时间。", "error");
    return;
  }

  const selections = selectedFiles.map((_, fileIndex) => {
    const sheetNodes = [...fileConfigurations.querySelectorAll(
      `.sheet-config[data-file-index="${fileIndex}"]`,
    )];
    return sheetNodes
      .filter((node) => node.querySelector(".include-sheet").checked)
      .map((node) => ({
        sheet_index: Number(node.dataset.sheetIndex),
        header_row: Number(node.querySelector(".header-row-select").value),
        date_column_index: Number(node.querySelector(".date-column-select").value),
      }));
  });

  if (!selections.some((fileSelections) => fileSelections.length)) {
    showStatus("请至少勾选一个工作表。", "error");
    return;
  }

  isFiltering = true;
  clearResults();
  updateFilterButton();
  showStatus("正在浏览器本地筛选并生成结果…", "loading");

  try {
    const fileResults = await runLocalTask("filter", {
      files: selectedFiles,
      selections,
      startDateTime,
      endDateTime,
    }, (progress) => {
      showStatus(`正在本地筛选第 ${progress.current} / ${progress.total} 份表格…`, "loading");
    });
    const errors = fileResults.filter((result) => result.error);
    processedResults = fileResults
      .filter((result) => result.outputBytes)
      .map((result) => {
        const blob = new Blob([result.outputBytes], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        });
        return { ...result, blob, objectUrl: URL.createObjectURL(blob) };
      });
    renderResults(errors);
    if (processedResults.length) {
      const errorCount = errors.length;
      showStatus(
        errorCount
          ? `已生成 ${processedResults.length} 份结果，另有 ${errorCount} 份文件未能处理。`
          : `本地筛选完成，已生成 ${processedResults.length} 份独立结果。`,
        errorCount ? "error" : "success",
      );
    } else {
      showStatus(getProcessingErrors(errors), "error");
    }
  } catch (error) {
    showStatus(error.message || "筛选失败，请检查设置后重试。", "error");
  } finally {
    isFiltering = false;
    updateFilterButton();
  }
}

function renderResults(errors) {
  if (!processedResults.length) {
    resultsPanel.hidden = true;
    return;
  }

  const totalRecords = processedResults.reduce((sum, result) => sum + result.record_count, 0);
  resultsSummary.textContent = `已筛出 ${totalRecords.toLocaleString("zh-CN")} 条留言，生成 ${processedResults.length} 份 Excel 文件。`;
  downloadAllButton.disabled = processedResults.length === 0;
  resultFiles.innerHTML = processedResults.map(renderResultFile).join("");
  resultsPanel.hidden = false;

  resultFiles.querySelectorAll("[data-download-index]").forEach((button) => {
    button.addEventListener("click", () => {
      const result = processedResults[Number(button.dataset.downloadIndex)];
      triggerDownload(result);
    });
  });

  if (errors.length) {
    const errorBlock = document.createElement("div");
    errorBlock.className = "status-message is-error";
    errorBlock.textContent = errors
      .map((error) => `${error.filename}（${error.error}）`)
      .join(" ");
    resultFiles.append(errorBlock);
  }
}

function renderResultFile(result, index) {
  const sheetResults = result.sheets
    .map((sheet) => {
      const rows = sheet.preview_rows;
      const preview = rows.length
        ? `<details class="preview-details">
             <summary>预览前 ${rows.length} 条记录</summary>
             <div class="preview-table-wrap">${renderPreviewTable(sheet.header, rows)}</div>
           </details>`
        : '<p class="result-notes">该工作表没有符合日期范围的留言。</p>';
      return `
        <div class="sheet-result">
          <p class="sheet-result-title">${escapeHtml(sheet.sheet_name)}，筛出 ${sheet.match_count.toLocaleString("zh-CN")} 条</p>
          ${preview}
        </div>
      `;
    })
    .join("");
  const unreadableNote = result.unreadable_dates
    ? `<p class="result-notes">${result.unreadable_dates.toLocaleString("zh-CN")} 行没有可识别的日期，已跳过。</p>`
    : "";

  return `
    <article class="result-file">
      <div class="result-file-head">
        <div>
          <p class="file-name" title="${escapeHtml(result.source_filename)}">${escapeHtml(result.source_filename)}</p>
          <p class="result-count"><strong>${result.record_count.toLocaleString("zh-CN")}</strong> 条留言</p>
        </div>
        <button class="button button-small" type="button" data-download-index="${index}">下载此文件</button>
      </div>
      ${unreadableNote}
      ${sheetResults}
    </article>
  `;
}

function renderPreviewTable(header, rows) {
  const headerCells = header
    .map((value, index) => `<th scope="col">${escapeHtml(value ?? `第 ${index + 1} 列`)}</th>`)
    .join("");
  const bodyRows = rows
    .map(
      (row) =>
        `<tr>${row.map((value) => `<td>${escapeHtml(formatCell(value))}</td>`).join("")}</tr>`,
    )
    .join("");
  return `<table class="preview-table"><thead><tr>${headerCells}</tr></thead><tbody>${bodyRows}</tbody></table>`;
}

async function downloadAllResults() {
  if (!processedResults.length || downloadAllButton.disabled) {
    return;
  }
  downloadAllButton.disabled = true;
  try {
    for (let index = 0; index < processedResults.length; index += 1) {
      showStatus(`正在发起第 ${index + 1} / ${processedResults.length} 份下载…`, "loading");
      triggerDownload(processedResults[index]);
      if (index < processedResults.length - 1) {
        await delay(650);
      }
    }
    showStatus(`已逐份发起 ${processedResults.length} 个文件的下载。`, "success");
  } finally {
    downloadAllButton.disabled = false;
  }
}

function triggerDownload(result) {
  const anchor = document.createElement("a");
  anchor.href = result.objectUrl;
  anchor.download = result.download_filename;
  anchor.rel = "noopener";
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
}

function updateFileControls() {
  clearFilesButton.hidden = selectedFiles.length === 0;
  if (selectedFiles.length) {
    const totalSize = selectedFiles.reduce((sum, file) => sum + file.size, 0);
    const inspectionComplete = inspectedFiles.length === selectedFiles.length;
    const statusText = isInspecting
      ? "正在检查工作表"
      : inspectionComplete
        ? "工作表检查完成"
        : "准备读取工作表";
    document.querySelector(".drop-title").textContent = `已选择 ${selectedFiles.length} 份表格`;
    document.querySelector(".drop-subtitle").textContent = `共 ${formatSize(totalSize)}，${statusText}`;
  } else {
    document.querySelector(".drop-title").textContent = "把表格拖到这里";
    document.querySelector(".drop-subtitle").textContent = "或从电脑中选择文件";
  }
}

function updateFilterButton() {
  const startDateTime = startDateInput.value;
  const endDateTime = endDateInput.value;
  const datesReady = Boolean(startDateTime && endDateTime);
  const dateOrderValid = !datesReady || startDateTime <= endDateTime;
  const hasIncludedSheet = [...fileConfigurations.querySelectorAll(".include-sheet")].some(
    (checkbox) => checkbox.checked && !checkbox.disabled,
  );
  filterButton.disabled =
    !selectedFiles.length ||
    isInspecting ||
    isFiltering ||
    inspectedFiles.length !== selectedFiles.length ||
    !datesReady ||
    !dateOrderValid ||
    !hasIncludedSheet;
  filterButton.textContent = isFiltering ? "正在筛选…" : "筛选并预览";
}

function populateTimeOptions(select, lastValue) {
  for (let value = 0; value <= lastValue; value += 1) {
    const option = document.createElement("option");
    option.value = String(value).padStart(2, "0");
    option.textContent = option.value;
    select.append(option);
  }
}

function openDateTimePicker(which) {
  activeDateTime = which;
  const currentValue = which === "start" ? startDateInput.value : endDateInput.value;
  dateTimeDialogTitle.textContent = which === "start" ? "选择开始时间" : "选择结束时间";
  selectedPickerDate = currentValue ? currentValue.split("T")[0] : "";

  if (currentValue) {
    const timeParts = currentValue.split("T")[1].split(":");
    hourSelect.value = timeParts[0];
    minuteSelect.value = timeParts[1];
    secondSelect.value = timeParts[2] || "00";
    const [year, month] = selectedPickerDate.split("-").map(Number);
    displayedMonth = new Date(year, month - 1, 1);
  } else {
    hourSelect.value = "00";
    minuteSelect.value = "00";
    secondSelect.value = "00";
    const today = new Date();
    displayedMonth = new Date(today.getFullYear(), today.getMonth(), 1);
  }

  renderCalendar();
  confirmDateTimeButton.disabled = !selectedPickerDate;
  dateTimeDialog.showModal();
}

function changeCalendarMonth(offset) {
  displayedMonth = new Date(
    displayedMonth.getFullYear(),
    displayedMonth.getMonth() + offset,
    1,
  );
  renderCalendar();
}

function renderCalendar() {
  const year = displayedMonth.getFullYear();
  const month = displayedMonth.getMonth();
  const firstDay = new Date(year, month, 1);
  const mondayFirstOffset = (firstDay.getDay() + 6) % 7;
  const daysInMonth = new Date(year, month + 1, 0).getDate();
  const today = formatCalendarDate(new Date());

  calendarMonthLabel.textContent = `${year}年${month + 1}月`;
  calendarDays.replaceChildren();
  for (let emptyDay = 0; emptyDay < mondayFirstOffset; emptyDay += 1) {
    const spacer = document.createElement("span");
    spacer.className = "calendar-day-spacer";
    spacer.setAttribute("aria-hidden", "true");
    calendarDays.append(spacer);
  }

  for (let day = 1; day <= daysInMonth; day += 1) {
    const currentDate = new Date(year, month, day);
    const dateValue = formatCalendarDate(currentDate);
    const dayButton = document.createElement("button");
    dayButton.className = "calendar-day";
    dayButton.type = "button";
    dayButton.textContent = String(day);
    dayButton.dataset.date = dateValue;
    dayButton.setAttribute("aria-label", `${year}年${month + 1}月${day}日`);
    dayButton.setAttribute("aria-pressed", String(dateValue === selectedPickerDate));
    if (dateValue === selectedPickerDate) {
      dayButton.classList.add("is-selected");
    }
    if (dateValue === today) {
      dayButton.classList.add("is-today");
    }
    calendarDays.append(dayButton);
  }
}

function selectCalendarDate(event) {
  const dayButton = event.target.closest("button[data-date]");
  if (!dayButton) {
    return;
  }
  selectedPickerDate = dayButton.dataset.date;
  confirmDateTimeButton.disabled = false;
  renderCalendar();
}

function confirmDateTime() {
  if (!activeDateTime || !selectedPickerDate) {
    return;
  }

  const value = `${selectedPickerDate}T${hourSelect.value}:${minuteSelect.value}:${secondSelect.value}`;
  const input = activeDateTime === "start" ? startDateInput : endDateInput;
  const button = activeDateTime === "start" ? startDateButton : endDateButton;
  const label = activeDateTime === "start" ? "开始时间" : "结束时间";
  input.value = value;
  button.querySelector(".date-time-value").textContent = formatDateTime(value);
  button.setAttribute("aria-label", `${label}，${formatDateTime(value)}`);
  dateTimeDialog.close();
  clearResults();
  updateFilterButton();
}

function formatCalendarDate(value) {
  const year = value.getFullYear();
  const month = String(value.getMonth() + 1).padStart(2, "0");
  const day = String(value.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function formatDateTime(value) {
  return value.replace("T", " ").replaceAll("-", "/");
}

function clearResults() {
  for (const result of processedResults) {
    if (result.objectUrl) {
      URL.revokeObjectURL(result.objectUrl);
    }
  }
  processedResults = [];
  resultsPanel.hidden = true;
  resultFiles.replaceChildren();
}

function showStatus(message, kind) {
  statusMessage.hidden = false;
  statusMessage.textContent = message;
  statusMessage.className = "status-message";
  if (kind === "error") {
    statusMessage.classList.add("is-error");
  } else if (kind === "loading") {
    statusMessage.classList.add("is-loading");
  }
}

function hideStatus() {
  statusMessage.hidden = true;
  statusMessage.textContent = "";
  statusMessage.className = "status-message";
}

function getProcessingErrors(errors = []) {
  if (!errors.length) {
    return "没有生成结果，请确认至少选中一个工作表。";
  }
  return errors.map((error) => `${error.filename}（${error.error}）`).join(" ");
}

function formatSize(bytes) {
  if (bytes < 1024 * 1024) {
    return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  }
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function formatCell(value) {
  if (value === null || value === undefined || value === "") {
    return "—";
  }
  return String(value);
}

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#39;");
}

function delay(milliseconds) {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}
