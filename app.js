const FIRST_DATA_ROW = 6;
const MAX_EXCEL_ROW = 1048576;
const COLUMNS = ["A", "B", "C", "D", "E"];
const OUTPUT_COLUMNS = ["G", "H", "I", "J", "K", "L"];
const XML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const OFFICE_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const input = document.getElementById("file-input");
const dropZone = document.getElementById("drop-zone");
const selected = document.getElementById("file-selected");
const convertButton = document.getElementById("convert-button");
const downloadButton = document.getElementById("download-button");
const result = document.getElementById("result");
const message = document.getElementById("message");
let selectedFile = null;
let resultBlob = null;
let resultFilename = "";

function chooseFile(file) {
  result.hidden = true;
  resultBlob = null;
  message.textContent = "";
  selectedFile = file && /\.xlsx$/i.test(file.name) ? file : null;
  selected.hidden = !selectedFile;
  selected.textContent = selectedFile ? `선택한 파일: ${selectedFile.name}` : "";
  convertButton.disabled = !selectedFile;
  if (file && !selectedFile) message.textContent = ".xlsx 파일을 선택해 주세요.";
}

input.addEventListener("change", () => chooseFile(input.files[0]));
dropZone.addEventListener("dragover", (event) => { event.preventDefault(); dropZone.classList.add("dragging"); });
dropZone.addEventListener("dragleave", () => dropZone.classList.remove("dragging"));
dropZone.addEventListener("drop", (event) => {
  event.preventDefault();
  dropZone.classList.remove("dragging");
  chooseFile(event.dataTransfer.files[0]);
});

function cellValue(sheet, column, row) { return sheet[`${column}${row}`]?.v; }
function productRow(sheet, row) {
  const barcode = cellValue(sheet, "A", row);
  const item = cellValue(sheet, "B", row);
  const name = cellValue(sheet, "E", row);
  return barcode !== undefined && item !== undefined && name !== undefined && /^\d+$/.test(String(barcode).trim());
}

function parseXml(text, label) {
  const document = new DOMParser().parseFromString(text, "application/xml");
  if (document.getElementsByTagName("parsererror").length) throw new Error(`${label}의 XML을 읽을 수 없습니다.`);
  return document;
}

async function firstWorksheet(zip) {
  const workbookEntry = zip.file("xl/workbook.xml");
  const relsEntry = zip.file("xl/_rels/workbook.xml.rels");
  if (!workbookEntry || !relsEntry) throw new Error("올바른 .xlsx 파일이 아닙니다.");
  const workbookXml = parseXml(await workbookEntry.async("string"), "통합 문서");
  const relsXml = parseXml(await relsEntry.async("string"), "시트 연결 정보");
  const first = workbookXml.getElementsByTagNameNS(XML_NS, "sheet")[0];
  const relId = first?.getAttributeNS(OFFICE_REL_NS, "id");
  const relation = [...relsXml.getElementsByTagName("Relationship")].find((node) => node.getAttribute("Id") === relId);
  const target = relation?.getAttribute("Target");
  if (!target || relation.getAttribute("TargetMode") === "External") throw new Error("첫 번째 시트를 찾을 수 없습니다.");
  const path = target.startsWith("/") ? target.slice(1) : `xl/${target.replace(/^\.\//, "")}`;
  const entry = zip.file(path);
  if (!entry) throw new Error("첫 번째 시트 파일을 찾을 수 없습니다.");
  return { path, xml: parseXml(await entry.async("string"), "첫 번째 시트") };
}

function directCells(row) {
  return [...row.children].filter((node) => node.localName === "c" && node.namespaceURI === XML_NS);
}

function copyRowAppearance(from, to, number) {
  for (const attr of from.attributes) {
    if (attr.name !== "r") to.setAttributeNS(attr.namespaceURI, attr.name, attr.value);
  }
  to.setAttribute("r", String(number));
}

async function transformWorkbook(bytes) {
  const workbook = XLSX.read(bytes, { type: "array" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  if (!sheet || !sheet["!ref"]) throw new Error("첫 번째 시트에 읽을 데이터가 없습니다.");
  const oldRange = XLSX.utils.decode_range(sheet["!ref"]);
  const records = [];
  const skipped = [];
  let total = 0;

  for (let row = FIRST_DATA_ROW; row <= oldRange.e.r + 1; row++) {
    if (!productRow(sheet, row)) continue;
    const raw = cellValue(sheet, "F", row);
    if (raw === undefined || raw === null || raw === "" || Number(raw) === 0) {
      skipped.push(`${row}행: 실재고 ${raw === undefined || raw === null || raw === "" ? "빈칸" : "0"}`);
      continue;
    }
    const stock = Number(raw);
    if (!Number.isSafeInteger(stock)) throw new Error(`F${row}의 실재고가 정수가 아닙니다: ${raw}`);
    if (stock < 0) {
      skipped.push(`${row}행: 실재고 ${stock}`);
      continue;
    }
    total += stock;
    if (FIRST_DATA_ROW + total - 1 > MAX_EXCEL_ROW) throw new Error("결과 행 수가 엑셀의 최대 행 수를 넘습니다.");
    records.push({ row, stock });
  }

  const zip = await JSZip.loadAsync(bytes);
  const { path, xml } = await firstWorksheet(zip);
  const sheetData = xml.getElementsByTagNameNS(XML_NS, "sheetData")[0];
  if (!sheetData) throw new Error("시트의 행 데이터를 찾을 수 없습니다.");
  const originalRows = [...sheetData.children].filter((node) => node.localName === "row");
  const rowMap = new Map(originalRows.map((node) => [Number(node.getAttribute("r")), node]));
  const rowTemplate = rowMap.get(FIRST_DATA_ROW);
  if (!rowTemplate) throw new Error("6행을 찾을 수 없습니다.");

  // 기존 오른쪽 값만 삭제합니다. 왼쪽 셀, 서식 정의, 이미지 등은 그대로 둡니다.
  for (const row of originalRows) {
    if (Number(row.getAttribute("r")) < FIRST_DATA_ROW) continue;
    for (const cell of directCells(row)) {
      const address = cell.getAttribute("r") || "";
      if (/^(G|H|I|J|K|L)\d+$/.test(address)) row.removeChild(cell);
    }
  }

  let cursor = sheetData.firstElementChild;
  function outputRowNode(number) {
    while (cursor && Number(cursor.getAttribute("r")) < number) cursor = cursor.nextElementSibling;
    if (cursor && Number(cursor.getAttribute("r")) === number) return cursor;
    const row = xml.createElementNS(XML_NS, "row");
    copyRowAppearance(rowTemplate, row, number);
    sheetData.insertBefore(row, cursor);
    cursor = row;
    return row;
  }
  let outputRow = FIRST_DATA_ROW;
  for (const record of records) {
    const sourceRow = rowMap.get(record.row);
    const sourceCells = COLUMNS.map((column) => directCells(sourceRow).find((cell) => cell.getAttribute("r") === `${column}${record.row}`));
    if (sourceCells.some((cell) => !cell)) throw new Error(`${record.row}행의 상품 셀이 누락됐습니다.`);
    if (sourceCells.some((cell) => cell.getElementsByTagNameNS(XML_NS, "f").length)) throw new Error(`${record.row}행에 수식이 있어 안전하게 복사할 수 없습니다.`);
    for (let copyIndex = 0; copyIndex < record.stock; copyIndex++) {
      const targetRow = outputRowNode(outputRow);
      sourceCells.forEach((source, index) => {
        const cell = source.cloneNode(true);
        cell.setAttribute("r", `${OUTPUT_COLUMNS[index]}${outputRow}`);
        targetRow.appendChild(cell);
      });
      const unitCell = xml.createElementNS(XML_NS, "c");
      unitCell.setAttribute("r", `L${outputRow}`);
      const stockCell = directCells(sourceRow).find((cell) => cell.getAttribute("r") === `F${record.row}`);
      if (stockCell?.hasAttribute("s")) unitCell.setAttribute("s", stockCell.getAttribute("s"));
      const value = xml.createElementNS(XML_NS, "v");
      value.textContent = "1";
      unitCell.appendChild(value);
      targetRow.appendChild(unitCell);
      outputRow++;
    }
  }
  oldRange.e.r = Math.max(oldRange.e.r, outputRow - 2);
  oldRange.e.c = Math.max(oldRange.e.c, 11);
  const dimension = xml.getElementsByTagNameNS(XML_NS, "dimension")[0];
  if (dimension) dimension.setAttribute("ref", XLSX.utils.encode_range(oldRange));
  zip.file(path, new XMLSerializer().serializeToString(xml));
  const blob = await zip.generateAsync({ type: "blob", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  return { products: records.length, rows: total, skipped, blob };
}

convertButton.addEventListener("click", async () => {
  if (!selectedFile) return;
  if (!window.XLSX || !window.JSZip) { message.textContent = "엑셀 도구를 불러오지 못했습니다. 인터넷 연결을 확인하고 새로고침해 주세요."; return; }
  convertButton.disabled = true;
  convertButton.textContent = "변환 중…";
  message.textContent = "";
  result.hidden = true;
  await new Promise((resolve) => requestAnimationFrame(resolve));
  try {
    const bytes = await selectedFile.arrayBuffer();
    const summary = await transformWorkbook(bytes);
    resultBlob = summary.blob;
    resultFilename = selectedFile.name.replace(/\.xlsx$/i, "_개별행.xlsx");
    document.getElementById("product-count").textContent = summary.products.toLocaleString("ko-KR");
    document.getElementById("row-count").textContent = summary.rows.toLocaleString("ko-KR");
    document.getElementById("skipped-count").textContent = summary.skipped.length.toLocaleString("ko-KR");
    const details = document.getElementById("skipped-details");
    const list = document.getElementById("skipped-list");
    list.replaceChildren(...summary.skipped.map((line) => { const item = document.createElement("li"); item.textContent = line; return item; }));
    details.hidden = summary.skipped.length === 0;
    result.hidden = false;
    result.scrollIntoView({ behavior: "smooth", block: "nearest" });
  } catch (error) {
    message.textContent = error instanceof Error ? error.message : "파일을 변환하지 못했습니다.";
  } finally {
    convertButton.disabled = false;
    convertButton.textContent = "변환하기";
  }
});

downloadButton.addEventListener("click", () => {
  if (!resultBlob) return;
  try {
    const link = document.createElement("a");
    const url = URL.createObjectURL(resultBlob);
    link.href = url;
    link.download = resultFilename;
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
  } catch (error) {
    message.textContent = error instanceof Error ? error.message : "다운로드에 실패했습니다.";
  }
});
