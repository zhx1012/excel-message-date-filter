importScripts("/static/vendor/xlsx.full.min.js", "/static/excel-processing.js");

self.addEventListener("message", async (event) => {
  const { task, files, selections, startDateTime, endDateTime } = event.data;
  try {
    for (let fileIndex = 0; fileIndex < files.length; fileIndex += 1) {
      const file = files[fileIndex];
      self.postMessage({
        type: "progress",
        task,
        current: fileIndex + 1,
        total: files.length,
        filename: file.name,
      });

      let result;
      try {
        const content = await file.arrayBuffer();
        const workbook = ExcelProcessing.readWorkbook(file.name, content, XLSX);
        if (task === "inspect") {
          result = {
            file_index: fileIndex,
            filename: file.name,
            sheets: ExcelProcessing.inspectWorkbook(workbook),
          };
        } else {
          const filtered = ExcelProcessing.filterWorkbook(
            workbook,
            selections[fileIndex],
            startDateTime,
            endDateTime,
            XLSX,
          );
          result = {
            file_index: fileIndex,
            source_filename: file.name,
            download_filename: resultFilename(file.name),
            outputBytes: filtered.outputBytes,
            ...filtered.summary,
          };
        }
      } catch (error) {
        result = {
          file_index: fileIndex,
          filename: file.name,
          error: error instanceof Error ? error.message : "文件处理失败，请检查格式后重试。",
        };
      }

      if (task === "filter" && result.outputBytes) {
        self.postMessage({ type: "file-result", task, result }, [result.outputBytes]);
      } else {
        self.postMessage({ type: "file-result", task, result });
      }
    }
    self.postMessage({ type: "complete", task });
  } catch (error) {
    self.postMessage({
      type: "fatal",
      message: error instanceof Error ? error.message : "本地处理失败，请重试。",
    });
  }
});

function resultFilename(sourceFilename) {
  const dotIndex = sourceFilename.lastIndexOf(".");
  const stem = dotIndex > 0 ? sourceFilename.slice(0, dotIndex) : sourceFilename;
  const safeStem = stem.replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").trim().replace(/[ .]+$/g, "").slice(0, 100) || "留言表格";
  return `${safeStem}_筛选结果.xlsx`;
}
