const FIRST_DATA_ROW = 6;
const MAX_EXCEL_ROW = 1048576;
const COLUMNS = ["A", "B", "C", "D", "E"];
const OUTPUT_COLUMNS = ["G", "H", "I", "J", "K", "L"];

const input = document.getElementById("file-input");
const dropZone = document.getElementById("drop-zone");
const selected = document.getElementById("file-selected");
const convertButton = document.getElementById("convert-button");
const downloadButton = document.getElementById("download-button");
const result = document.getElementById("result");
const message = document.getElementById("message");
let selectedFile = null;
let resultWorkbook = null;
let resultFilename = "";

function chooseFile(file) {
  result.hidden = true;
  resultWorkbook = null;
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

function transformWorkbook(workbook) {
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  if (!sheet || !sheet["!ref"]) throw new Error("첫 번째 시트에 읽을 데이터가 없습니다.");
  const oldRange = XLSX.utils.decode_range(sheet["!ref"]);
  const templates = OUTPUT_COLUMNS.map((column) => sheet[`${column}${FIRST_DATA_ROW}`]);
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

  for (const address of Object.keys(sheet)) {
    if (address[0] === "!") continue;
    const match = /^([G-L])(\d+)$/.exec(address);
    if (match && Number(match[2]) >= FIRST_DATA_ROW) delete sheet[address];
  }

  let outputRow = FIRST_DATA_ROW;
  for (const record of records) {
    const sourceCells = COLUMNS.map((column) => sheet[`${column}${record.row}`]);
    for (let copyIndex = 0; copyIndex < record.stock; copyIndex++) {
      sourceCells.forEach((source, index) => {
        const cell = { t: source?.t || (typeof source?.v === "number" ? "n" : "s"), v: source?.v ?? "" };
        const template = templates[index] || source;
        if (template?.s !== undefined) cell.s = template.s;
        if (template?.z !== undefined) cell.z = template.z;
        sheet[`${OUTPUT_COLUMNS[index]}${outputRow}`] = cell;
      });
      const unitCell = { t: "n", v: 1 };
      if (templates[5]?.s !== undefined) unitCell.s = templates[5].s;
      sheet[`L${outputRow}`] = unitCell;
      outputRow++;
    }
  }
  oldRange.e.r = Math.max(oldRange.e.r, outputRow - 2);
  oldRange.e.c = Math.max(oldRange.e.c, 11);
  sheet["!ref"] = XLSX.utils.encode_range(oldRange);
  return { products: records.length, rows: total, skipped };
}

convertButton.addEventListener("click", async () => {
  if (!selectedFile) return;
  if (!window.XLSX) { message.textContent = "엑셀 도구를 불러오지 못했습니다. 인터넷 연결을 확인하고 새로고침해 주세요."; return; }
  convertButton.disabled = true;
  convertButton.textContent = "변환 중…";
  message.textContent = "";
  result.hidden = true;
  await new Promise((resolve) => requestAnimationFrame(resolve));
  try {
    const bytes = await selectedFile.arrayBuffer();
    const workbook = XLSX.read(bytes, { type: "array", cellStyles: true, cellNF: true });
    const summary = transformWorkbook(workbook);
    resultWorkbook = workbook;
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
  if (!resultWorkbook) return;
  try {
    XLSX.writeFile(resultWorkbook, resultFilename, { bookType: "xlsx", cellStyles: true });
  } catch (error) {
    message.textContent = error instanceof Error ? error.message : "다운로드에 실패했습니다.";
  }
});
