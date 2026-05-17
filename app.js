const fileInput = document.getElementById("csvFile");
    const dropzone = document.getElementById("dropzone");
    const delimiterInput = document.getElementById("delimiter");
    const outputNameInput = document.getElementById("outputName");
    const sheetNameInput = document.getElementById("sheetName");
    const formatHeadersInput = document.getElementById("formatHeaders");
    const trimCellsInput = document.getElementById("trimCells");
    const createGroupedSheetsInput = document.getElementById("createGroupedSheets");
    const groupModeInput = document.getElementById("groupMode");
    const downloadBtn = document.getElementById("downloadBtn");
    const clearBtn = document.getElementById("clearBtn");
    const statusEl = document.getElementById("status");
    const metaEl = document.getElementById("meta");
    const previewArea = document.getElementById("previewArea");
    const uploadedFilesEl = document.getElementById("uploadedFiles");

    let parsedRows = [];
    let activeFileName = "";
    let activeFiles = [];
    let activeFileEntries = [];
    let draggedFileIndex = null;

    dropzone.addEventListener("click", openFilePicker);
    dropzone.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        openFilePicker();
      }
    });

    dropzone.addEventListener("dragover", (event) => {
      event.preventDefault();
      dropzone.classList.add("dragging");
    });

    dropzone.addEventListener("dragleave", () => {
      dropzone.classList.remove("dragging");
    });

    dropzone.addEventListener("drop", (event) => {
      event.preventDefault();
      dropzone.classList.remove("dragging");
      const files = Array.from(event.dataTransfer.files || []);
      if (files.length) loadCsvFiles(files);
    });

    fileInput.addEventListener("change", () => {
      const files = Array.from(fileInput.files || []);
      if (files.length) loadCsvFiles(files);
    });

    delimiterInput.addEventListener("change", () => {
      if (activeFiles.length) loadCsvFiles(activeFiles);
    });

    trimCellsInput.addEventListener("change", () => {
      if (activeFiles.length) loadCsvFiles(activeFiles);
    });

    clearBtn.addEventListener("click", clearTool);
    downloadBtn.addEventListener("click", downloadXlsx);

    async function loadCsvFiles(files) {
      const supportedFiles = files.filter(isSupportedInputFile);
      if (!supportedFiles.length || supportedFiles.length !== files.length) {
        setStatus("Please upload only CSV or Excel files.", true);
        return;
      }

      try {
        const fileRows = [];
        for (const file of supportedFiles) {
          const rows = await readInputFileRows(file);
          fileRows.push(rows);
        }

        activeFileEntries = supportedFiles.map((file, index) => ({
          file,
          rows: fileRows[index]
        }));
        activeFiles = activeFileEntries.map((entry) => entry.file);
        activeFileName = activeFiles.map((file) => file.name).join(", ");
        outputNameInput.value = supportedFiles.length === 1
          ? supportedFiles[0].name.replace(/\.(csv|xlsx|xlsm|xltx|xltm|xls)$/i, ".xlsx")
          : "combined.xlsx";
        rebuildCombinedRows();
        renderUploadedFiles();
        renderPreview(parsedRows);
        downloadBtn.disabled = parsedRows.length === 0;
        clearBtn.disabled = false;
        const rowText = parsedRows.length === 1 ? "row" : "rows";
        const fileText = supportedFiles.length === 1 ? supportedFiles[0].name : `${supportedFiles.length} files`;
        setStatus(`${fileText} loaded and combined into ${parsedRows.length} ${rowText}.`);
      } catch (error) {
        parsedRows = [];
        activeFiles = [];
        activeFileEntries = [];
        activeFileName = "";
        renderUploadedFiles();
        renderPreview(parsedRows);
        downloadBtn.disabled = true;
        clearBtn.disabled = true;
        setStatus(error.message || "Could not read the selected files.", true);
      }
    }

    function openFilePicker() {
      fileInput.value = "";
      fileInput.click();
    }

    function rebuildCombinedRows() {
      const fileRows = activeFileEntries.map((entry) => entry.rows);
      const combinedRows = shouldUseMaterialBillCombine(fileRows)
        ? combineMaterialBillRows(fileRows)
        : fileRows.flat();
      parsedRows = normalizeRows(combinedRows);
      activeFiles = activeFileEntries.map((entry) => entry.file);
      activeFileName = activeFiles.map((file) => file.name).join(", ");
    }

    function renderUploadedFiles() {
      if (!uploadedFilesEl) return;

      if (!activeFileEntries.length) {
        uploadedFilesEl.className = "file-list empty";
        uploadedFilesEl.innerHTML = '<div class="file-empty">No files uploaded yet.</div>';
        return;
      }

      uploadedFilesEl.className = "file-list";
      uploadedFilesEl.innerHTML = activeFileEntries.map((entry, index) => `
        <div class="file-item" draggable="true" data-index="${index}">
          <div class="file-order">${index + 1}</div>
          <div class="file-details">
            <div class="file-name" title="${escapeHtml(entry.file.name)}">${escapeHtml(entry.file.name)}</div>
            <div class="file-meta">${entry.rows.length} rows</div>
          </div>
          <button class="file-remove" type="button" draggable="false" data-index="${index}" aria-label="Remove ${escapeHtml(entry.file.name)}">&times;</button>
        </div>
      `).join("");

      uploadedFilesEl.querySelectorAll(".file-item").forEach((item) => {
        item.addEventListener("dragstart", handleFileDragStart);
        item.addEventListener("dragover", handleFileDragOver);
        item.addEventListener("dragleave", handleFileDragLeave);
        item.addEventListener("drop", handleFileDrop);
        item.addEventListener("dragend", handleFileDragEnd);
      });

      uploadedFilesEl.querySelectorAll(".file-remove").forEach((button) => {
        button.addEventListener("click", handleFileRemove);
        button.addEventListener("dragstart", (event) => event.preventDefault());
      });
    }

    function handleFileDragStart(event) {
      draggedFileIndex = Number(event.currentTarget.dataset.index);
      event.currentTarget.classList.add("dragging");
      event.dataTransfer.effectAllowed = "move";
      event.dataTransfer.setData("text/plain", String(draggedFileIndex));
    }

    function handleFileDragOver(event) {
      event.preventDefault();
      event.currentTarget.classList.add("drag-over");
      event.dataTransfer.dropEffect = "move";
    }

    function handleFileDragLeave(event) {
      event.currentTarget.classList.remove("drag-over");
    }

    function handleFileDrop(event) {
      event.preventDefault();
      const targetIndex = Number(event.currentTarget.dataset.index);
      const sourceIndex = Number.isInteger(draggedFileIndex)
        ? draggedFileIndex
        : parseFileIndex(event.dataTransfer.getData("text/plain"));
      clearFileDragClasses();

      if (
        !Number.isInteger(sourceIndex) ||
        !Number.isInteger(targetIndex) ||
        sourceIndex < 0 ||
        targetIndex < 0 ||
        sourceIndex >= activeFileEntries.length ||
        targetIndex >= activeFileEntries.length ||
        sourceIndex === targetIndex
      ) {
        return;
      }

      const [movedEntry] = activeFileEntries.splice(sourceIndex, 1);
      if (!movedEntry) return;
      activeFileEntries.splice(targetIndex, 0, movedEntry);
      rebuildCombinedRows();
      renderUploadedFiles();
      renderPreview(parsedRows);
      const rowText = parsedRows.length === 1 ? "row" : "rows";
      setStatus(`Combine order updated: ${activeFileEntries.length} files, ${parsedRows.length} ${rowText}.`);
    }

    function handleFileDragEnd() {
      draggedFileIndex = null;
      clearFileDragClasses();
    }

    function clearFileDragClasses() {
      if (!uploadedFilesEl) return;
      uploadedFilesEl.querySelectorAll(".file-item").forEach((item) => {
        item.classList.remove("dragging", "drag-over");
      });
    }

    function parseFileIndex(value) {
      return /^\d+$/.test(String(value)) ? Number(value) : NaN;
    }

    function handleFileRemove(event) {
      event.stopPropagation();
      const removeIndex = Number(event.currentTarget.dataset.index);
      if (!Number.isInteger(removeIndex) || removeIndex < 0 || removeIndex >= activeFileEntries.length) return;

      activeFileEntries.splice(removeIndex, 1);
      if (!activeFileEntries.length) {
        parsedRows = [];
        activeFiles = [];
        activeFileName = "";
        fileInput.value = "";
        downloadBtn.disabled = true;
        clearBtn.disabled = true;
        renderUploadedFiles();
        renderPreview(parsedRows);
        setStatus("No CSV or Excel uploaded yet.");
        return;
      }

      rebuildCombinedRows();
      renderUploadedFiles();
      renderPreview(parsedRows);
      downloadBtn.disabled = parsedRows.length === 0;
      const rowText = parsedRows.length === 1 ? "row" : "rows";
      setStatus(`File removed: ${activeFileEntries.length} files, ${parsedRows.length} ${rowText}.`);
    }

    function isSupportedInputFile(file) {
      return /\.(csv|xlsx|xlsm|xltx|xltm|xls)$/i.test(file.name);
    }

    async function readInputFileRows(file) {
      if (/\.csv$/i.test(file.name)) {
        const text = await readFileAsText(file);
        const delimiter = delimiterInput.value === "auto" ? detectDelimiter(text) : delimiterInput.value;
        return parseCsv(text, delimiter);
      }

      if (/\.(xlsx|xlsm|xltx|xltm)$/i.test(file.name)) {
        return readXlsxRows(file);
      }

      const text = await readFileAsText(file);
      if (/^\s*</.test(text)) {
        return parseHtmlTableRows(text);
      }

      if (text.includes(",") || text.includes("\t")) {
        const delimiter = delimiterInput.value === "auto" ? detectDelimiter(text) : delimiterInput.value;
        return parseCsv(text, delimiter);
      }

      throw new Error("Legacy .xls binary files are not supported. Please save the file as .xlsx or .csv and upload again.");
    }

    async function readXlsxRows(file) {
      const entries = await unzipXlsxEntries(await file.arrayBuffer());
      const workbookXml = entries.get("xl/workbook.xml");
      if (!workbookXml) throw new Error(`${file.name} is not a readable Excel workbook.`);

      const sharedStrings = parseSharedStrings(entries.get("xl/sharedStrings.xml") || "");
      const sheetPaths = findWorkbookSheetPaths(workbookXml, entries.get("xl/_rels/workbook.xml.rels") || "");
      if (!sheetPaths.length) throw new Error(`${file.name} does not contain any worksheets.`);

      const workbookRows = [];
      sheetPaths.forEach((path, index) => {
        const sheetXml = entries.get(path);
        if (!sheetXml) return;
        const rows = parseWorksheetRows(sheetXml, sharedStrings);
        if (!rows.length) return;
        if (workbookRows.length) workbookRows.push([]);
        workbookRows.push(...rows);
      });

      return workbookRows;
    }

    async function unzipXlsxEntries(arrayBuffer) {
      const bytes = new Uint8Array(arrayBuffer);
      const view = new DataView(arrayBuffer);
      const eocdOffset = findZipEndOfCentralDirectory(bytes);
      if (eocdOffset < 0) throw new Error("Could not read the Excel zip structure.");

      const centralCount = view.getUint16(eocdOffset + 10, true);
      let centralOffset = view.getUint32(eocdOffset + 16, true);
      const decoder = new TextDecoder();
      const entries = new Map();

      for (let index = 0; index < centralCount; index++) {
        if (view.getUint32(centralOffset, true) !== 0x02014b50) break;

        const method = view.getUint16(centralOffset + 10, true);
        const compressedSize = view.getUint32(centralOffset + 20, true);
        const uncompressedSize = view.getUint32(centralOffset + 24, true);
        const fileNameLength = view.getUint16(centralOffset + 28, true);
        const extraLength = view.getUint16(centralOffset + 30, true);
        const commentLength = view.getUint16(centralOffset + 32, true);
        const localOffset = view.getUint32(centralOffset + 42, true);
        const name = decoder.decode(bytes.slice(centralOffset + 46, centralOffset + 46 + fileNameLength)).replace(/\\/g, "/");

        if (name.endsWith(".xml") || name.endsWith(".rels")) {
          entries.set(name, await unzipEntryText(bytes, view, localOffset, method, compressedSize, uncompressedSize));
        }

        centralOffset += 46 + fileNameLength + extraLength + commentLength;
      }

      return entries;
    }

    function findZipEndOfCentralDirectory(bytes) {
      const minOffset = Math.max(0, bytes.length - 65557);
      for (let offset = bytes.length - 22; offset >= minOffset; offset--) {
        if (
          bytes[offset] === 0x50 &&
          bytes[offset + 1] === 0x4b &&
          bytes[offset + 2] === 0x05 &&
          bytes[offset + 3] === 0x06
        ) {
          return offset;
        }
      }
      return -1;
    }

    async function unzipEntryText(bytes, view, localOffset, method, compressedSize, uncompressedSize) {
      if (view.getUint32(localOffset, true) !== 0x04034b50) return "";

      const nameLength = view.getUint16(localOffset + 26, true);
      const extraLength = view.getUint16(localOffset + 28, true);
      const dataOffset = localOffset + 30 + nameLength + extraLength;
      const compressed = bytes.slice(dataOffset, dataOffset + compressedSize);
      let data;

      if (method === 0) {
        data = compressed;
      } else if (method === 8) {
        data = await inflateRaw(compressed);
      } else {
        throw new Error("This Excel compression format is not supported by the browser.");
      }

      if (uncompressedSize && data.length !== uncompressedSize) {
        data = data.slice(0, uncompressedSize);
      }

      return new TextDecoder().decode(data);
    }

    async function inflateRaw(bytes) {
      if (!("DecompressionStream" in window)) {
        throw new Error("This browser cannot read compressed Excel files. Please upload CSV instead.");
      }

      const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
      return new Uint8Array(await new Response(stream).arrayBuffer());
    }

    function findWorkbookSheetPaths(workbookXml, relsXml) {
      const workbookDoc = parseXml(workbookXml);
      const relsDoc = parseXml(relsXml);
      const rels = new Map();

      Array.from(relsDoc.getElementsByTagName("Relationship")).forEach((rel) => {
        const target = rel.getAttribute("Target") || "";
        rels.set(rel.getAttribute("Id"), target.startsWith("/") ? target.slice(1) : `xl/${target}`.replace(/\/[^/]+\/\.\.\//g, "/"));
      });

      return Array.from(workbookDoc.getElementsByTagName("sheet"))
        .map((sheet) => rels.get(sheet.getAttribute("r:id")) || rels.get(sheet.getAttribute("id")))
        .filter(Boolean)
        .map((path) => path.replace(/\\/g, "/"));
    }

    function parseSharedStrings(xml) {
      if (!xml) return [];
      const doc = parseXml(xml);
      return Array.from(doc.getElementsByTagName("si")).map((item) =>
        Array.from(item.getElementsByTagName("t")).map((node) => node.textContent || "").join("")
      );
    }

    function parseWorksheetRows(xml, sharedStrings) {
      const doc = parseXml(xml);
      const rows = [];

      Array.from(doc.getElementsByTagName("row")).forEach((rowNode) => {
        const row = [];
        Array.from(rowNode.getElementsByTagName("c")).forEach((cellNode) => {
          const ref = cellNode.getAttribute("r") || "";
          const colIndex = columnNumberFromRef(ref) - 1;
          while (row.length < colIndex) row.push("");
          row[colIndex] = readCellValue(cellNode, sharedStrings);
        });
        rows.push(row);
      });

      return normalizeRows(rows).filter((row) => row.some((value) => String(value || "").trim() !== ""));
    }

    function readCellValue(cellNode, sharedStrings) {
      const type = cellNode.getAttribute("t");
      if (type === "inlineStr") {
        return Array.from(cellNode.getElementsByTagName("t")).map((node) => node.textContent || "").join("");
      }

      const value = cellNode.getElementsByTagName("v")[0]?.textContent || "";
      if (type === "s") return sharedStrings[Number(value)] || "";
      if (type === "b") return value === "1" ? "TRUE" : "FALSE";
      return value;
    }

    function columnNumberFromRef(ref) {
      const letters = (ref.match(/[A-Z]+/i) || ["A"])[0].toUpperCase();
      let number = 0;
      for (let index = 0; index < letters.length; index++) {
        number = number * 26 + letters.charCodeAt(index) - 64;
      }
      return number;
    }

    function parseXml(xml) {
      return new DOMParser().parseFromString(xml, "application/xml");
    }

    function parseHtmlTableRows(html) {
      const doc = new DOMParser().parseFromString(html, "text/html");
      const table = doc.querySelector("table");
      if (!table) throw new Error("Could not find a table in this Excel file.");

      const rows = Array.from(table.querySelectorAll("tr")).map((row) =>
        Array.from(row.querySelectorAll("th, td")).map((cell) => cell.textContent.trim())
      );

      return normalizeRows(rows).filter((row) => row.some((value) => value !== ""));
    }

    function readFileAsText(file) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result || ""));
        reader.onerror = () => reject(new Error(`Could not read ${file.name}.`));
        reader.readAsText(file);
      });
    }

    function shouldUseMaterialBillCombine(fileRows) {
      return fileRows.length > 1 && fileRows.every((rows) => hasSingleCellTitle(normalizeRows(rows)));
    }

    function combineMaterialBillRows(fileRows) {
      const blocks = fileRows.map((rows, index) => normalizeMaterialBillBlock(rows, index === 0));
      const width = Math.max(...blocks.map((rows) => rows.reduce((max, row) => Math.max(max, row.length), 0))) + 1;
      const combined = [];

      blocks.forEach((block, index) => {
        if (index > 0) {
          combined.push(Array(width).fill(""));
          combined.push(Array(width).fill(""));
          combined.push(Array(width).fill(""));
        }

        block.forEach((row) => {
          const next = row.slice();
          while (next.length < width) next.push("");
          combined.push(next);
        });
      });

      return combined;
    }

    function normalizeMaterialBillBlock(rows, includeHeaderBlock) {
      const normalized = normalizeRows(rows);
      const compactRows = removeFullyBlankColumns(collapseBlankHeaderContinuations(normalized));
      if (includeHeaderBlock) return compactRows;

      const headerIndex = findMaterialBillHeaderIndex(compactRows);
      return headerIndex >= 0 ? compactRows.slice(headerIndex + 1) : compactRows;
    }

    function findMaterialBillHeaderIndex(rows) {
      return rows.findIndex((row) => {
        const values = row.map((value) => String(value || "").trim().toUpperCase());
        return values.includes("LI. NO.") && values.includes("MARK") && values.includes("DESCRIPTION");
      });
    }

    function parseCsv(text, delimiter) {
      const rows = [];
      let row = [];
      let cell = "";
      let inQuotes = false;

      for (let i = 0; i < text.length; i++) {
        const char = text[i];
        const next = text[i + 1];

        if (char === '"') {
          if (inQuotes && next === '"') {
            cell += '"';
            i++;
          } else {
            inQuotes = !inQuotes;
          }
          continue;
        }

        if (char === delimiter && !inQuotes) {
          row.push(cleanCell(cell));
          cell = "";
          continue;
        }

        if ((char === "\n" || char === "\r") && !inQuotes) {
          if (char === "\r" && next === "\n") i++;
          row.push(cleanCell(cell));
          rows.push(row);
          row = [];
          cell = "";
          continue;
        }

        cell += char;
      }

      if (cell.length || row.length) {
        row.push(cleanCell(cell));
        rows.push(row);
      }

      return rows.filter((items) => items.some((value) => value !== ""));
    }

    function cleanCell(value) {
      return trimCellsInput.checked ? value.trim() : value;
    }

    function normalizeRows(rows) {
      const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
      return rows.map((row) => {
        const next = row.slice();
        while (next.length < width) next.push("");
        return next;
      });
    }

    function detectDelimiter(text) {
      const sample = text.split(/\r?\n/).slice(0, 10).join("\n");
      const options = [",", ";", "\t", "|"];
      return options
        .map((delimiter) => ({ delimiter, count: countDelimiter(sample, delimiter) }))
        .sort((a, b) => b.count - a.count)[0].delimiter;
    }

    function countDelimiter(text, delimiter) {
      let count = 0;
      let inQuotes = false;
      for (let i = 0; i < text.length; i++) {
        const char = text[i];
        if (char === '"' && text[i + 1] === '"') {
          i++;
        } else if (char === '"') {
          inQuotes = !inQuotes;
        } else if (char === delimiter && !inQuotes) {
          count++;
        }
      }
      return count;
    }

    function renderPreview(rows) {
      if (!metaEl || !previewArea) return;

      const rowCount = rows.length;
      const colCount = rows[0] ? rows[0].length : 0;
      metaEl.textContent = `${rowCount} rows, ${colCount} columns`;

      if (!rowCount) {
        previewArea.innerHTML = '<div class="empty">No rows found in this file.</div>';
        return;
      }

      const visibleRows = rows.slice(0, 100);
      const headerAsHeader = formatHeadersInput.checked;
      let html = "<table>";

      visibleRows.forEach((row, rowIndex) => {
        const tag = rowIndex === 0 && headerAsHeader ? "th" : "td";
        html += "<tr>";
        row.forEach((cell) => {
          html += `<${tag}>${escapeHtml(cell)}</${tag}>`;
        });
        html += "</tr>";
      });

      html += "</table>";
      previewArea.innerHTML = html;
    }

    function downloadXlsx() {
      if (!parsedRows.length) return;

      const workbookName = ensureXlsxExtension(outputNameInput.value || "converted.xlsx");
      const sheetName = sanitizeSheetName(sheetNameInput.value || "CSV Data");
      const selectedGroupMode = groupModeInput ? groupModeInput.value : "none";
      const bytes = createXlsx(parsedRows, sheetName, formatHeadersInput.checked, {
        createGroupedSheets: selectedGroupMode !== "none" && (createGroupedSheetsInput ? createGroupedSheetsInput.checked : true),
        groupMode: selectedGroupMode
      });
      const blob = new Blob([bytes], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = workbookName;
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
      setStatus(`${workbookName} downloaded.`);
    }

    function createXlsx(rows, sheetName, useHeaderStyle, options = {}) {
      const exportRows = prepareRowsForExport(rows, useHeaderStyle);
      const groupedSheets = options.createGroupedSheets === false
        ? []
        : buildDescriptionSheets(exportRows, options.groupMode || "exact");
      const sheets = [
        { name: sanitizeSheetName(sheetName), rows: exportRows, useHeaderStyle },
        ...groupedSheets
      ];
      const files = {
        "[Content_Types].xml": contentTypesXml(sheets.length),
        "_rels/.rels": rootRelsXml(),
        "xl/workbook.xml": workbookXml(sheets.map((sheet) => sheet.name)),
        "xl/_rels/workbook.xml.rels": workbookRelsXml(sheets.length),
        "xl/styles.xml": stylesXml()
      };
      sheets.forEach((sheet, index) => {
        files[`xl/worksheets/sheet${index + 1}.xml`] = worksheetXml(sheet.rows, sheet.useHeaderStyle);
      });
      return zipStore(files);
    }

    function worksheetXml(rows, useHeaderStyle) {
      const maxCols = rows[0].length;
      const ref = `A1:${columnName(maxCols)}${rows.length}`;
      const titleLayout = useHeaderStyle && hasSingleCellTitle(rows);
      const titleEndCol = titleLayout ? Math.max(1, maxCols - 1) : maxCols;
      const colWidths = calculateWidths(rows, titleLayout);
      const cols = colWidths.map((width, index) => `<col min="${index + 1}" max="${index + 1}" width="${width}" bestFit="1" customWidth="1"/>`).join("");
      const sheetData = rows.map((row, rowIndex) => {
        const rowNumber = rowIndex + 1;
        const cells = row.map((value, colIndex) => {
          const colNumber = colIndex + 1;
          let styleId = 0;
          if (titleLayout) {
            styleId = rowIndex === 0 && colNumber <= titleEndCol ? 2 : 3;
          } else if (useHeaderStyle && rowIndex === 0) {
            styleId = 1;
          }
          return cellXml(value, rowNumber, colNumber, styleId);
        }).join("");
        return `<row r="${rowNumber}" spans="1:${maxCols}">${cells}</row>`;
      }).join("");
      const pane = useHeaderStyle ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' : "";
      const autoFilter = useHeaderStyle && !titleLayout ? `<autoFilter ref="${ref}"/>` : "";
      const mergeCells = titleLayout && titleEndCol > 1
        ? `<mergeCells count="1"><mergeCell ref="A1:${columnName(titleEndCol)}1"/></mergeCells>`
        : "";

      return xmlHeader() +
        `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        `<dimension ref="${ref}"/>${pane}<sheetFormatPr defaultRowHeight="15"/><cols>${cols}</cols><sheetData>${sheetData}</sheetData>${mergeCells}${autoFilter}` +
        `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>` +
        `</worksheet>`;
    }

    function cellXml(value, rowNumber, colNumber, styleId) {
      const ref = `${columnName(colNumber)}${rowNumber}`;
      const style = styleId ? ` s="${styleId}"` : "";
      if (isPlainNumber(value)) {
        return `<c r="${ref}"${style}><v>${value}</v></c>`;
      }
      return `<c r="${ref}" t="inlineStr"${style}><is><t>${escapeXml(value)}</t></is></c>`;
    }

    function workbookXml(sheetNames) {
      const sheetXml = sheetNames.map((name, index) =>
        `<sheet name="${escapeXml(name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`
      ).join("");

      return xmlHeader() +
        `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
        `<sheets>${sheetXml}</sheets></workbook>`;
    }

    function stylesXml() {
      return xmlHeader() +
        `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
        `<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>` +
        `<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF134E4A"/><bgColor indexed="64"/></patternFill></fill></fills>` +
        `<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFD0D5DD"/></left><right style="thin"><color rgb="FFD0D5DD"/></right><top style="thin"><color rgb="FFD0D5DD"/></top><bottom style="thin"><color rgb="FFD0D5DD"/></bottom><diagonal/></border></borders>` +
        `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
        `<cellXfs count="4">` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>` +
        `<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>` +
        `<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
        `<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>` +
        `</cellXfs>` +
        `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
    }

    function contentTypesXml(sheetCount) {
      let worksheetOverrides = "";
      for (let index = 1; index <= sheetCount; index++) {
        worksheetOverrides += `<Override PartName="/xl/worksheets/sheet${index}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
      }

      return xmlHeader() +
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
        worksheetOverrides +
        `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
        `</Types>`;
    }

    function rootRelsXml() {
      return xmlHeader() +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
        `</Relationships>`;
    }

    function workbookRelsXml(sheetCount) {
      let rels = "";
      for (let index = 1; index <= sheetCount; index++) {
        rels += `<Relationship Id="rId${index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index}.xml"/>`;
      }

      return xmlHeader() +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        rels +
        `<Relationship Id="rId${sheetCount + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
        `</Relationships>`;
    }

    function zipStore(files) {
      const encoder = new TextEncoder();
      const chunks = [];
      const central = [];
      let offset = 0;

      Object.entries(files).forEach(([name, content]) => {
        const nameBytes = encoder.encode(name);
        const data = encoder.encode(content);
        const crc = crc32(data);
        const local = concatBytes(
          u32(0x04034b50), u16(20), u16(0), u16(0), u16(0), u16(0), u32(crc),
          u32(data.length), u32(data.length), u16(nameBytes.length), u16(0), nameBytes, data
        );
        chunks.push(local);
        central.push({
          nameBytes,
          crc,
          size: data.length,
          offset
        });
        offset += local.length;
      });

      const centralStart = offset;
      central.forEach((entry) => {
        const record = concatBytes(
          u32(0x02014b50), u16(20), u16(20), u16(0), u16(0), u16(0), u16(0),
          u32(entry.crc), u32(entry.size), u32(entry.size), u16(entry.nameBytes.length),
          u16(0), u16(0), u16(0), u16(0), u32(0), u32(entry.offset), entry.nameBytes
        );
        chunks.push(record);
        offset += record.length;
      });

      const centralSize = offset - centralStart;
      chunks.push(concatBytes(
        u32(0x06054b50), u16(0), u16(0), u16(central.length), u16(central.length),
        u32(centralSize), u32(centralStart), u16(0)
      ));

      return concatBytes(...chunks);
    }

    function crc32(bytes) {
      let crc = -1;
      for (let i = 0; i < bytes.length; i++) {
        crc = (crc >>> 8) ^ crcTable[(crc ^ bytes[i]) & 0xff];
      }
      return (crc ^ -1) >>> 0;
    }

    const crcTable = (() => {
      const table = new Uint32Array(256);
      for (let i = 0; i < 256; i++) {
        let c = i;
        for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        table[i] = c >>> 0;
      }
      return table;
    })();

    function u16(value) {
      const bytes = new Uint8Array(2);
      bytes[0] = value & 0xff;
      bytes[1] = (value >>> 8) & 0xff;
      return bytes;
    }

    function u32(value) {
      const bytes = new Uint8Array(4);
      bytes[0] = value & 0xff;
      bytes[1] = (value >>> 8) & 0xff;
      bytes[2] = (value >>> 16) & 0xff;
      bytes[3] = (value >>> 24) & 0xff;
      return bytes;
    }

    function concatBytes(...arrays) {
      const length = arrays.reduce((sum, item) => sum + item.length, 0);
      const output = new Uint8Array(length);
      let offset = 0;
      arrays.forEach((item) => {
        output.set(item, offset);
        offset += item.length;
      });
      return output;
    }

    function calculateWidths(rows, titleLayout = false) {
      if (titleLayout) {
        const materialBillWidths = [25.5703125, 12.5703125, 5, 9, 59.140625, 7.85546875, 66, 8.42578125, 12.42578125, 16.85546875];
        return materialBillWidths.slice(0, Math.max(1, rows[0].length - 1));
      }

      const maxCols = rows[0].length;
      const widths = [];
      for (let col = 0; col < maxCols; col++) {
        const longest = rows.reduce((max, row) => Math.max(max, String(row[col] || "").length), 8);
        widths.push(Math.min(Math.max(longest + 2, 5), 66));
      }
      return widths;
    }

    function prepareRowsForExport(rows, useHeaderStyle) {
      if (!useHeaderStyle || !hasSingleCellTitle(rows)) return rows;

      const compactRows = removeFullyBlankColumns(collapseBlankHeaderContinuations(rows));
      const width = compactRows.reduce((max, row) => Math.max(max, row.length), 0) + 1;
      const withRightBlank = compactRows.map((row) => {
        const next = row.slice();
        while (next.length < width) next.push("");
        return next;
      });

      withRightBlank.push(Array(width).fill(""));
      return withRightBlank;
    }

    function collapseBlankHeaderContinuations(rows) {
      const headerIndex = rows.findIndex((row, index) => {
        if (index === 0) return false;
        return row.filter((value) => String(value || "").trim() !== "").length > 2;
      });
      if (headerIndex < 0) return rows;

      let nextRows = rows.map((row) => row.slice());
      let col = 0;

      while (col < nextRows[headerIndex].length - 1) {
        const currentHeader = String(nextRows[headerIndex][col] || "").trim();
        const nextHeader = String(nextRows[headerIndex][col + 1] || "").trim();
        const followingHeader = String(nextRows[headerIndex][col + 2] || "").trim();

        if (currentHeader && !nextHeader && followingHeader && shouldMergeContinuationColumn(nextRows, headerIndex, col)) {
          nextRows = nextRows.map((row, rowIndex) => {
            const merged = row.slice();
            if (rowIndex > headerIndex && String(merged[col] || "").trim() === "" && String(merged[col + 1] || "").trim() !== "") {
              merged[col] = merged[col + 1];
            }
            merged.splice(col + 1, 1);
            return merged;
          });
        } else {
          col++;
        }
      }

      return nextRows;
    }

    function shouldMergeContinuationColumn(rows, headerIndex, col) {
      let currentValues = 0;
      let nextValues = 0;

      for (let rowIndex = headerIndex + 1; rowIndex < rows.length; rowIndex++) {
        if (String(rows[rowIndex][col] || "").trim() !== "") currentValues++;
        if (String(rows[rowIndex][col + 1] || "").trim() !== "") nextValues++;
      }

      return nextValues > 0 && currentValues <= Math.max(1, Math.floor(nextValues * 0.15));
    }

    function removeFullyBlankColumns(rows) {
      const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
      const keepIndexes = [];

      for (let col = 0; col < width; col++) {
        const hasValue = rows.some((row) => String(row[col] || "").trim() !== "");
        if (hasValue) keepIndexes.push(col);
      }

      return rows.map((row) => keepIndexes.map((index) => row[index] || ""));
    }

    function buildDescriptionSheets(rows, groupMode) {
      if (groupMode === "none") return [];

      const headerIndex = findMaterialBillHeaderIndex(rows);
      if (headerIndex < 0) return [];

      const header = rows[headerIndex].slice();
      const descriptionIndex = header.findIndex((value) => String(value || "").trim().toUpperCase() === "DESCRIPTION");
      if (descriptionIndex < 0) return [];

      const groups = new Map();
      for (let rowIndex = headerIndex + 1; rowIndex < rows.length; rowIndex++) {
        const row = rows[rowIndex];
        const description = String(row[descriptionIndex] || "").trim();
        if (!description || isSpacerRow(row)) continue;

        const groupName = descriptionGroupName(description, groupMode);
        if (!groupName) continue;
        if (!groups.has(groupName)) groups.set(groupName, []);
        groups.get(groupName).push(row.slice());
      }

      const usedNames = new Set(["CSV DATA"]);
      const orderedGroups = groupMode === "family"
        ? ["PLT", "Angle Bar"].filter((name) => groups.has(name)).map((name) => [name, groups.get(name)])
        : Array.from(groups.entries()).sort(([a], [b]) => a.localeCompare(b));

      return orderedGroups
        .map(([name, groupRows]) => ({
          name: uniqueSheetName(name, usedNames),
          rows: normalizeRows([header, ...groupRows]),
          useHeaderStyle: true
        }));
    }

    function descriptionGroupName(description, groupMode) {
      const upper = description.toUpperCase();
      if (groupMode === "family") {
        if (upper.startsWith("ANGLE BAR")) return "Angle Bar";
        if (upper.startsWith("PLT")) return "PLT";
        return "";
      }

      return description;
    }

    function titleCase(value) {
      return value.toLowerCase().replace(/\b[a-z]/g, (letter) => letter.toUpperCase());
    }

    function uniqueSheetName(name, usedNames) {
      const base = sanitizeSheetName(name).toUpperCase();
      let next = base;
      let count = 2;
      while (usedNames.has(next.toUpperCase())) {
        const suffix = ` ${count}`;
        next = sanitizeSheetName(base.slice(0, 31 - suffix.length) + suffix);
        count++;
      }
      usedNames.add(next.toUpperCase());
      return next;
    }

    function isSpacerRow(row) {
      return row.every((value) => String(value || "").trim() === "");
    }

    function hasSingleCellTitle(rows) {
      if (!rows.length || rows[0].length < 2) return false;
      const filledInFirstRow = rows[0].filter((value) => String(value || "").trim() !== "").length;
      return filledInFirstRow === 1;
    }

    function lastUsedColumn(rows) {
      return rows.reduce((last, row) => {
        for (let index = row.length - 1; index >= 0; index--) {
          if (String(row[index] || "").trim() !== "") return Math.max(last, index + 1);
        }
        return last;
      }, 1);
    }

    function columnName(index) {
      let name = "";
      while (index > 0) {
        const remainder = (index - 1) % 26;
        name = String.fromCharCode(65 + remainder) + name;
        index = Math.floor((index - 1) / 26);
      }
      return name;
    }

    function isPlainNumber(value) {
      if (value === "" || /^0\d+/.test(value)) return false;
      return /^-?\d+(\.\d+)?$/.test(value);
    }

    function sanitizeSheetName(value) {
      const cleaned = value.replace(/[\[\]\*\/\\\?:]/g, " ").trim() || "CSV Data";
      return cleaned.slice(0, 31);
    }

    function ensureXlsxExtension(name) {
      const safeName = name.replace(/[<>:"/\\|?*]+/g, "-").trim() || "converted.xlsx";
      return safeName.toLowerCase().endsWith(".xlsx") ? safeName : `${safeName}.xlsx`;
    }

    function friendlyDelimiter(delimiter) {
      if (delimiter === "\t") return "tab";
      if (delimiter === ",") return "comma";
      if (delimiter === ";") return "semicolon";
      if (delimiter === "|") return "pipe";
      return delimiter;
    }

    function escapeXml(value) {
      return String(value)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
    }

    function escapeHtml(value) {
      return escapeXml(value).replace(/'/g, "&#39;");
    }

    function xmlHeader() {
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    }

    function setStatus(message, isError = false) {
      statusEl.textContent = message;
      statusEl.classList.toggle("error", isError);
    }

    function clearTool() {
      parsedRows = [];
      activeFileName = "";
      activeFiles = [];
      activeFileEntries = [];
      fileInput.value = "";
      outputNameInput.value = "converted.xlsx";
      downloadBtn.disabled = true;
      clearBtn.disabled = true;
      renderUploadedFiles();
      if (metaEl) metaEl.textContent = "0 rows";
      if (previewArea) previewArea.innerHTML = '<div class="empty">Your preview will appear here after upload.</div>';
      setStatus("No CSV or Excel uploaded yet.");
    }
