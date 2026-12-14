(function (root, factory) {
  const processing = factory();
  if (typeof module === "object" && module.exports) {
    module.exports = processing;
  }
  root.ExcelProcessing = processing;
})(globalThis, function () {
  const MAX_ROWS_PER_SHEET = 100_000;
  const MAX_COLUMNS_PER_SHEET = 256;
  const MAX_CELLS_PER_SHEET = 2_000_000;
  const INSPECTION_ROWS = 25;
  const PREVIEW_ROWS = 5;

  function readWorkbook(filename, content, xlsx) {
    const extension = `.${filename.split(".").pop()}`.toLowerCase();
    if (![".xlsx", ".xlsm", ".xls", ".csv"].includes(extension)) {
      throw new Error("仅支持 .xlsx、.xlsm、.xls 和 .csv 格式。");
    }
    if (!content || content.byteLength === 0) {
      throw new Error("文件内容为空。");
    }

    if (extension === ".csv") {
      return readCsvWorkbook(filename, content, xlsx);
    }

    let source;
    try {
      source = xlsx.read(content, {
        type: "array",
        cellDates: false,
        cellNF: true,
        cellFormula: true,
      });
    } catch (error) {
      throw new Error("无法读取工作簿，请确认文件未损坏、未加密且格式正确。");
    }

    const date1904 = Boolean(source.Workbook?.WBProps?.date1904);
    const sheets = source.SheetNames.map((name) => {
      const worksheet = source.Sheets[name];
      const { rows, dateFormats } = readSheetRows(name, worksheet, xlsx);
      return { name, rows, dateFormats };
    });
    return { sheets, date1904 };
  }

  function readCsvWorkbook(filename, content, xlsx) {
    let source;
    try {
      source = xlsx.read(decodeCsvBytes(content), {
        type: "string",
        raw: true,
        cellDates: false,
        cellNF: true,
        cellFormula: true,
      });
    } catch (error) {
      throw new Error("无法读取 CSV 文件，请确认文件编码、分隔符和内容格式正确。");
    }

    const sheets = source.SheetNames.map((name) => {
      const worksheet = source.Sheets[name];
      const { rows, dateFormats } = readSheetRows(name, worksheet, xlsx);
      return { name, rows, dateFormats };
    });
    return { sheets, date1904: false };
  }

  function decodeCsvBytes(content) {
    const bytes = content instanceof Uint8Array ? content : new Uint8Array(content);
    if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
      return new TextDecoder("utf-8").decode(bytes.subarray(3));
    }
    if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
      return new TextDecoder("utf-16le").decode(bytes.subarray(2));
    }
    if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
      return new TextDecoder("utf-16be").decode(bytes.subarray(2));
    }

    try {
      return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch (error) {
      try {
        return new TextDecoder("gb18030", { fatal: true }).decode(bytes);
      } catch (encodingError) {
        throw new Error("无法识别 CSV 文件编码，请另存为 UTF-8 或 GB18030 编码后重试。");
      }
    }
  }

  function readSheetRows(name, worksheet, xlsx) {
    if (!worksheet["!ref"]) {
      return { rows: [], dateFormats: [] };
    }

    let range;
    try {
      range = xlsx.utils.decode_range(worksheet["!ref"]);
    } catch (error) {
      throw new Error(`工作表“${name}”的数据范围无效。`);
    }
    const rowCount = range.e.r + 1;
    const columnCount = range.e.c + 1;
    validateDimensions(name, rowCount, columnCount);

    const rows = [];
    const dateFormats = [];
    for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
      const row = [];
      const rowDateFormats = [];
      for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
        const cell = worksheet[xlsx.utils.encode_cell({ r: rowIndex, c: columnIndex })];
        row.push(!cell || cell.t === "e" ? null : cell.v ?? null);
        rowDateFormats.push(
          cell && typeof cell.v === "number" && cell.z && xlsx.SSF.is_date(cell.z)
            ? cell.z
            : null,
        );
      }
      rows.push(trimRow(row));
      while (rowDateFormats.length > row.length) {
        rowDateFormats.pop();
      }
      dateFormats.push(rowDateFormats);
    }
    while (rows.length && rows.at(-1).every(isBlank)) {
      rows.pop();
      dateFormats.pop();
    }
    return { rows, dateFormats };
  }

  function inspectWorkbook(workbook) {
    const allOptions = workbook.sheets.flatMap((sheet) => headerOptions(sheet.rows));
    const workbookHasDateColumn = allOptions.some(
      (option) => option.suggested_date_column_index !== null,
    );

    return workbook.sheets.map((sheet, sheetIndex) => {
      const options = headerOptions(sheet.rows);
      const defaultOption = chooseDefaultHeader(options);
      const defaultDateColumn = defaultOption?.suggested_date_column_index ?? null;
      let includeByDefault = defaultDateColumn !== null;
      if (!workbookHasDateColumn && sheetIndex === 0) {
        includeByDefault = true;
      }

      return {
        sheet_index: sheetIndex,
        sheet_name: sheet.name,
        header_options: options,
        default_header_row: defaultOption?.row_number ?? null,
        default_date_column_index: defaultDateColumn,
        include_by_default: includeByDefault,
        sample_rows: sheet.rows.slice(0, 5).map((row) => row.map(jsonValue)),
      };
    });
  }

  function filterWorkbook(workbook, selections, startValue, endValue, xlsx) {
    if (!selections.length) {
      throw new Error("请至少选择一个工作表进行筛选。");
    }

    const startBoundary = parseRecordDateTime(startValue, workbook.date1904, xlsx);
    const endBoundary = parseRecordDateTime(endValue, workbook.date1904, xlsx);
    if (!startBoundary || !endBoundary || startBoundary > endBoundary) {
      throw new Error("开始时间不能晚于结束时间。");
    }

    const outputWorkbook = xlsx.utils.book_new();
    outputWorkbook.Workbook = outputWorkbook.Workbook || {};
    outputWorkbook.Workbook.WBProps = {
      ...(outputWorkbook.Workbook.WBProps || {}),
      date1904: Boolean(workbook.date1904),
    };
    const usedTitles = new Set();
    const sheetSummaries = [];
    let totalMatches = 0;
    let totalUnreadableDates = 0;

    for (const selection of selections) {
      const sheetIndex = selection.sheet_index;
      if (!Number.isInteger(sheetIndex) || sheetIndex < 0 || sheetIndex >= workbook.sheets.length) {
        throw new Error("所选工作表不存在。");
      }
      const sourceSheet = workbook.sheets[sheetIndex];
      const headerRowNumber = selection.header_row;
      const dateColumnIndex = selection.date_column_index;
      if (!Number.isInteger(headerRowNumber) || headerRowNumber < 1) {
        throw new Error("表头行必须是正整数。");
      }
      if (!Number.isInteger(dateColumnIndex) || dateColumnIndex < 0) {
        throw new Error("日期列选择无效。");
      }
      if (headerRowNumber > sourceSheet.rows.length) {
        throw new Error(`工作表“${sourceSheet.name}”的表头行超出数据范围。`);
      }
      if (dateColumnIndex >= MAX_COLUMNS_PER_SHEET) {
        throw new Error("日期列超出支持的列范围。");
      }

      const headerIndex = headerRowNumber - 1;
      const tableRows = sourceSheet.rows.slice(headerIndex);
      const columnCount = tableRows.reduce((width, row) => Math.max(width, row.length), 0);
      if (dateColumnIndex >= columnCount) {
        throw new Error(`工作表“${sourceSheet.name}”中找不到所选的日期列。`);
      }

      const title = uniqueSheetTitle(sourceSheet.name, usedTitles);
      const header = paddedRow(sourceSheet.rows[headerIndex], columnCount).map(safeCellValue);
      const outputRows = [header];
      const outputSourceRows = [headerIndex];
      let matchCount = 0;
      let unreadableDates = 0;
      const previewRows = [];

      for (let rowIndex = headerIndex + 1; rowIndex < sourceSheet.rows.length; rowIndex += 1) {
        const row = sourceSheet.rows[rowIndex];
        if (row.every(isBlank)) {
          continue;
        }

        const rawDate = dateColumnIndex < row.length ? row[dateColumnIndex] : null;
        const recordDateTime = parseRecordDateTime(rawDate, workbook.date1904, xlsx);
        if (!recordDateTime) {
          unreadableDates += 1;
          continue;
        }
        if (recordDateTime < startBoundary || recordDateTime > endBoundary) {
          continue;
        }

        const outputRow = paddedRow(row, columnCount).map(safeCellValue);
        outputRows.push(outputRow);
        outputSourceRows.push(rowIndex);
        matchCount += 1;
        if (previewRows.length < PREVIEW_ROWS) {
          previewRows.push(outputRow.map(jsonValue));
        }
      }

      const outputSheet = xlsx.utils.aoa_to_sheet(outputRows);
      outputSourceRows.forEach((sourceRowIndex, outputRowIndex) => {
        const formats = sourceSheet.dateFormats[sourceRowIndex] || [];
        formats.forEach((format, columnIndex) => {
          if (format) {
            const cell = outputSheet[xlsx.utils.encode_cell({ r: outputRowIndex, c: columnIndex })];
            if (cell) {
              cell.z = format;
            }
          }
        });
      });
      outputSheet["!autofilter"] = { ref: xlsx.utils.encode_range({
        s: { r: 0, c: 0 },
        e: { r: outputRows.length - 1, c: Math.max(columnCount - 1, 0) },
      }) };
      outputSheet["!cols"] = header.map((value) => ({ wch: columnWidth(value) }));
      xlsx.utils.book_append_sheet(outputWorkbook, outputSheet, title);

      totalMatches += matchCount;
      totalUnreadableDates += unreadableDates;
      sheetSummaries.push({
        sheet_name: sourceSheet.name,
        output_sheet_name: title,
        header: header.map(jsonValue),
        match_count: matchCount,
        unreadable_dates: unreadableDates,
        preview_rows: previewRows,
      });
    }

    const output = xlsx.write(outputWorkbook, { bookType: "xlsx", type: "array", cellDates: true });
    const outputBytes = output instanceof ArrayBuffer
      ? output
      : output.buffer.slice(output.byteOffset, output.byteOffset + output.byteLength);

    return {
      outputBytes,
      summary: {
        record_count: totalMatches,
        unreadable_dates: totalUnreadableDates,
        sheets: sheetSummaries,
      },
    };
  }

  function parseRecordDateTime(value, date1904, xlsx) {
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      return dateTimeKey(
        value.getFullYear(),
        value.getMonth() + 1,
        value.getDate(),
        value.getHours(),
        value.getMinutes(),
        value.getSeconds(),
        value.getMilliseconds(),
      );
    }
    if (typeof value === "boolean" || value === null || value === undefined) {
      return null;
    }

    if (typeof value === "number") {
      if (!Number.isFinite(value) || value < 1 || value > 100_000) {
        return null;
      }
      const parts = xlsx.SSF.parse_date_code(value, { date1904 });
      return parts
        ? dateTimeKey(parts.y, parts.m, parts.d, parts.H, parts.M, parts.S, Math.round(parts.u * 1000))
        : null;
    }

    const original = String(value).trim();
    if (!original) {
      return null;
    }

    let text = original;
    if (/^\d{8}$/.test(text)) {
      text = `${text.slice(0, 4)}-${text.slice(4, 6)}-${text.slice(6, 8)}`;
    }
    text = text.replaceAll("年", "-").replaceAll("月", "-").replaceAll("日", "").replaceAll("/", "-");
    if (/^\d{4}\.\d{1,2}\.\d{1,2}(?:\s|$)/.test(text)) {
      text = text.replace(/\./g, "-");
    }

    const match = text.match(
      /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{1,2})(?::(\d{1,2})(?:\.(\d+))?)?)?(?:Z|[+-]\d{2}:?\d{2})?$/i,
    );
    if (!match) {
      return null;
    }

    const fraction = (match[7] || "").slice(0, 3).padEnd(3, "0");
    return dateTimeKey(
      Number(match[1]),
      Number(match[2]),
      Number(match[3]),
      Number(match[4] || 0),
      Number(match[5] || 0),
      Number(match[6] || 0),
      Number(fraction || 0),
    );
  }

  function dateTimeKey(year, month, day, hour, minute, second, millisecond) {
    const yearText = String(year).padStart(4, "0");
    if (
      year < 1 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31 ||
      hour < 0 || hour > 23 || minute < 0 || minute > 59 || second < 0 || second > 59 ||
      millisecond < 0 || millisecond > 999
    ) {
      return null;
    }
    const date = new Date(0);
    date.setUTCFullYear(year, month - 1, day);
    date.setUTCHours(hour, minute, second, millisecond);
    if (
      date.getUTCFullYear() !== year || date.getUTCMonth() + 1 !== month || date.getUTCDate() !== day
    ) {
      return null;
    }
    return `${yearText}-${twoDigits(month)}-${twoDigits(day)}T${twoDigits(hour)}:${twoDigits(minute)}:${twoDigits(second)}.${String(millisecond).padStart(3, "0")}`;
  }

  function headerOptions(rows) {
    const options = [];
    for (let rowIndex = 0; rowIndex < Math.min(rows.length, INSPECTION_ROWS); rowIndex += 1) {
      const row = rows[rowIndex];
      if (row.every(isBlank)) {
        continue;
      }
      const columns = row.map((value, columnIndex) => ({
        column_index: columnIndex,
        label: columnLabel(value, columnIndex),
      }));
      const matchingColumns = row.flatMap((value, columnIndex) => isDateHeader(value) ? [columnIndex] : []);
      options.push({
        row_number: rowIndex + 1,
        columns,
        suggested_date_column_index: matchingColumns[0] ?? null,
        nonempty_count: row.filter((value) => !isBlank(value)).length,
      });
    }
    return options;
  }

  function chooseDefaultHeader(options) {
    if (!options.length) {
      return null;
    }
    return options.find((option) => option.suggested_date_column_index !== null) ||
      [...options].sort((left, right) =>
        right.nonempty_count - left.nonempty_count || left.row_number - right.row_number,
      )[0];
  }

  function isDateHeader(value) {
    if (value === null || value === undefined) {
      return false;
    }
    const original = String(value).trim();
    const spacedWords = original.replace(/(?<=[a-z0-9])(?=[A-Z])/g, " ");
    const englishTokens = spacedWords.toLowerCase().match(/[a-z]+/g) || [];
    const chineseWords = original.replace(/[\s_\-（）()]+/g, "");
    return ["日期", "时间"].some((word) => chineseWords.includes(word)) ||
      englishTokens.some((word) => ["date", "time", "datetime", "timestamp"].includes(word));
  }

  function columnLabel(value, index) {
    if (isBlank(value)) {
      return `第${columnLetters(index + 1)}列（空表头）`;
    }
    return String(value).replace(/\n/g, " ").trim().slice(0, 80) || `第${columnLetters(index + 1)}列`;
  }

  function columnLetters(number) {
    let result = "";
    while (number > 0) {
      const remainder = (number - 1) % 26;
      result = String.fromCharCode(65 + remainder) + result;
      number = Math.floor((number - 1) / 26);
    }
    return result;
  }

  function validateDimensions(sheetName, rowCount, columnCount) {
    if (rowCount > MAX_ROWS_PER_SHEET) {
      throw new Error(`工作表“${sheetName}”超过单表 ${MAX_ROWS_PER_SHEET.toLocaleString("en-US")} 行的处理上限。`);
    }
    if (columnCount > MAX_COLUMNS_PER_SHEET) {
      throw new Error(`工作表“${sheetName}”超过单表 ${MAX_COLUMNS_PER_SHEET} 列的处理上限。`);
    }
    if (rowCount * columnCount > MAX_CELLS_PER_SHEET) {
      throw new Error(`工作表“${sheetName}”的数据区域过大，请先删除无关空白行或列。`);
    }
  }

  function uniqueSheetTitle(name, usedTitles) {
    const cleaned = String(name).replace(/[\\/*?:\[\]]/g, "_").trim().replace(/^'+|'+$/g, "") || "筛选结果";
    const base = cleaned.slice(0, 31);
    let candidate = base;
    let suffix = 2;
    while (usedTitles.has(candidate.toLowerCase())) {
      const marker = `_${suffix}`;
      candidate = `${base.slice(0, 31 - marker.length)}${marker}`;
      suffix += 1;
    }
    usedTitles.add(candidate.toLowerCase());
    return candidate;
  }

  function columnWidth(header) {
    const headerText = String(header || "");
    if (["留言", "内容", "备注", "评论"].some((word) => headerText.includes(word))) {
      return 42;
    }
    if (["日期", "时间", "date", "time"].some((word) => headerText.includes(word))) {
      return 21;
    }
    return 18;
  }

  function trimRow(row) {
    while (row.length && isBlank(row[row.length - 1])) {
      row.pop();
    }
    return row;
  }

  function paddedRow(row, width) {
    return [...row.slice(0, width), ...Array(Math.max(0, width - row.length)).fill(null)];
  }

  function isBlank(value) {
    return value === null || value === undefined || (typeof value === "string" && !value.trim());
  }

  function safeCellValue(value) {
    return typeof value === "string" ? value.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "") : value;
  }

  function jsonValue(value) {
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      return `${value.getFullYear()}-${twoDigits(value.getMonth() + 1)}-${twoDigits(value.getDate())} ${twoDigits(value.getHours())}:${twoDigits(value.getMinutes())}:${twoDigits(value.getSeconds())}`;
    }
    if (typeof value === "number" && !Number.isFinite(value)) {
      return null;
    }
    if (typeof value === "string" && value.length > 400) {
      return `${value.slice(0, 397)}...`;
    }
    return value;
  }

  function twoDigits(value) {
    return String(value).padStart(2, "0");
  }

  return { readWorkbook, inspectWorkbook, filterWorkbook, parseRecordDateTime };
});
