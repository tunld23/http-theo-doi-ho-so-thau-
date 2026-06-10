<script setup>
import { ref, nextTick } from "vue";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";

// --- State ---
const file = ref(null);
const fileName = ref("");
const isProcessing = ref(false);
const isDone = ref(false);
const progress = ref(0);
const status = ref("Chờ chọn file...");
const error = ref("");
const workbookInstance = ref(null);
const isDownloading = ref(false); // Trạng thái khi đang nén file để tải về
const rowCount = ref(0);
const showPreview = ref(false);
const activeSheetIndex = ref(0);
const sheetNames = ref([]);
const spreadsheetRef = ref(null);

// --- Helpers ---

// Cho phép UI cập nhật giữa các bước nặng
const yieldToUI = () => new Promise((resolve) => setTimeout(resolve, 0));

// Đọc file thành ArrayBuffer (Promise-based, thay cho callback)
const readFileAsArrayBuffer = (f) =>
  new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => resolve(e.target.result);
    reader.onerror = () => reject(new Error("Không đọc được file."));
    reader.readAsArrayBuffer(f);
  });

// --- Logic ---

const killWords = [
  "rừng",
  "xây dựng",
  "soi",
  "bệnh nhân",
  "xăng",
  "gia hạn",
  "dầu",
  "mỡ",
  "xây lắp",
  "thuốc",
  "bảo vệ",
  "suất",
  "sữa",
  "nguyên liệu",
  "trang phục",
  "y tế",
  "xanh",
  "phân",
  "phim",
  "hóa chất",
  "giáo dục",
  "cao su",
  "xe",
  "ô tô",
  "gạo",
  "thủy tinh",
  "máy dò",
  "gia vị",
  "bảo trì",
  "bảo dưỡng",
  "rác thải",
  "tư vấn",
  "thi công",
  "lắp đặt",
  "than",
  "rác",
  "xử lý",
  "thải",
  "thu gom",
  "thực phẩm",
  "khám",
  "vệ sinh",
  "nội thất",
  "trong suốt",
  "phẩm",
  "sửa chữa",
  "giấy",
  "mực",
  "bê tông",
  "cột",
  "độc hại",
  "túi",
  "siêu âm",
  "bản quyền",
  "bơm",
  "ma túy",
  "lương thực",
  "căng-tin",
  "phụ tùng",
  "máy bay",
  "quà tặng",
  "tàu",
  "điều hòa",
  "X-quang",
  "cháy",
  "lựu đạn",
  "vải",
  "hoa",
  "đồng phục",
  "phẫu thuật",
  "tài sản",
  "bảo hộ",
  "vắc xin",
  "thí nghiệm",
  "bánh",
  "kẹo",
  "trà",
  "gối",
  "vòng bi",
  "dịch vụ lao động",
  "thức ăn",
  "kiểm nghiệm mẫu",
  "thương tích",
  "Lễ hội",
  "máy phát tín hiệu",
  "Giường",
  "máy chụp",
  "điện tim",
  "huyết áp",
  "biểu diễn",
  "huấn luyện",
  "nhiệt độ",
  "sơn",
  "duy tu",
  "xét nghiệm",
  "vỏ thiết bị",
  "thoát nước",
];

// Compile list từ khóa thành 1 Regex duy nhất (Case-Insensitive) để tăng tốc tìm kiếm
const killRegex = new RegExp(
  killWords.map((w) => w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|"),
  "i",
);

const shouldKillRow = (colDText) => {
  if (!colDText) return false;
  // Test bằng Regex nhanh hơn rất nhiều so với killWords.some(...)
  if (killRegex.test(colDText)) return true;

  if (colDText.includes("giám sát") && !colDText.includes("phần mềm"))
    return true;
  if (colDText.includes("vật tư") && !colDText.includes("máy móc")) return true;
  return false;
};

const processExcel = async () => {
  if (!file.value) return;

  isProcessing.value = true;
  isDone.value = false;
  error.value = "";
  progress.value = 0;

  try {
    // === BƯỚC 1: Đọc file ===
    status.value = "📂 Đang đọc file...";
    await yieldToUI();
    const buffer = await readFileAsArrayBuffer(file.value);

    // === BƯỚC 2: Parse workbook ===
    status.value = "📊 Đang phân tích Excel...";
    progress.value = 10;
    await yieldToUI();
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(buffer);

    if (workbook.worksheets.length === 0) {
      throw new Error("File Excel không có sheet nào.");
    }

    const sourceSheet = workbook.worksheets[0];
    const totalRows = sourceSheet.rowCount;

    // === BƯỚC 3: Quét & phân loại dòng (1 lần duy nhất) ===
    status.value = `� Đang quét & phân loại (${totalRows.toLocaleString()} dòng)...`;
    progress.value = 20;
    await yieldToUI();

    // Thu thập metadata của từng dòng — không xóa, không copy ngay
    // category: 'keep' | 'xaylap' | 'kill' | 'empty'
    const rowMeta = new Array(totalRows + 1); // 1-indexed
    let deleteTotal = 0;
    const xrayIndices = [];
    const rowIndexMap = new Map(); // Lưu map từ dòng gốc -> dòng mới của Data (2) để copy Merge Cells

    for (let i = 1; i <= totalRows; i++) {
      if (i % 500 === 0) {
        status.value = `🔍 Đang quét dòng ${i.toLocaleString()}/${totalRows.toLocaleString()}...`;
        progress.value = 20 + Math.round((i / totalRows) * 30);
        await yieldToUI();
      }

      const row = sourceSheet.getRow(i);
      const values = row.values;

      // Kiểm tra dòng trống
      if (!values || values.length <= 1) {
        rowMeta[i] = "empty";
        deleteTotal++;
        continue;
      }

      // Giữ lại 5 dòng đầu làm Header (thường các file thầu có header phức tạp)
      if (i <= 5) {
        rowMeta[i] = "keep";
        continue;
      }

      const colDText = (values[4] || "").toString().toLowerCase();
      const colEValue = (values[5] || "").toString().toLowerCase();

      if (colEValue.includes("xây lắp")) {
        rowMeta[i] = "xaylap";
        xrayIndices.push(i);
        deleteTotal++;
      } else if (shouldKillRow(colDText)) {
        rowMeta[i] = "kill";
        deleteTotal++;
      } else {
        rowMeta[i] = "keep";
      }
    }

    progress.value = 52;
    await yieldToUI();

    // === BƯỚC 4: Tạo sheet "Data (2)" - LỌC DỮ LIỆU (Mục tiêu: Đưa lên đầu) ===
    status.value = `🏗️ Đang xây dựng sheet chính "Data (2)"...`;
    const filteredSheet = workbook.addWorksheet("Data (2)");
    // Đồng bộ độ rộng cột từ bản gốc
    for (let ci = 1; ci <= sourceSheet.columnCount; ci++) {
      filteredSheet.getColumn(ci).width = sourceSheet.getColumn(ci).width;
    }

    let filteredRowTarget = 1;
    for (let i = 1; i <= totalRows; i++) {
      if (i % 500 === 0) {
        status.value = `🏗️ Đang lọc dòng ${i.toLocaleString()}/${totalRows.toLocaleString()}...`;
        progress.value = 52 + Math.round((i / totalRows) * 20);
        await yieldToUI();
      }

      if (rowMeta[i] !== "keep") continue;

      const srcRow = sourceSheet.getRow(i);
      const destRow = filteredSheet.getRow(filteredRowTarget);

      destRow.values = srcRow.values;
      srcRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const destCell = destRow.getCell(colNumber);
        // Deep copy style để đảm bảo giữ nguyên Alignment, WrapText, Font, Border, Fill
        destCell.style = JSON.parse(JSON.stringify(cell.style || {}));
      });
      destRow.height = srcRow.height;

      rowIndexMap.set(i, filteredRowTarget);
      filteredRowTarget++;
    }

    // Đồng bộ thuộc tính hiển thị cấp Sheet (Zoom, Gridlines,...)
    filteredSheet.views = JSON.parse(JSON.stringify(sourceSheet.views || []));
    filteredSheet.pageSetup = JSON.parse(
      JSON.stringify(sourceSheet.pageSetup || {}),
    );

    // Tái lập Merge Cells cho Data (2)
    if (sourceSheet._merges) {
      Object.values(sourceSheet._merges).forEach((m) => {
        const startMapped = rowIndexMap.get(m.top);
        const endMapped = rowIndexMap.get(m.bottom);
        if (startMapped && endMapped) {
          let allRowsKept = true;
          for (let r = m.top; r <= m.bottom; r++) {
            if (!rowIndexMap.has(r)) {
              allRowsKept = false;
              break;
            }
          }
          if (allRowsKept) {
            filteredSheet.mergeCells(startMapped, m.left, endMapped, m.right);
          }
        }
      });
    }

    progress.value = 75;
    await yieldToUI();

    // === BƯỚC 5: Xây dựng sheet "XAY LAP" ===
    status.value = `🏗️ Đang tạo sheet XAY LAP (${xrayIndices.length} dòng)...`;
    const xraySheet = workbook.addWorksheet("XAY LAP");
    const xrayRowIndexMap = new Map();

    // Đồng bộ độ rộng cột
    for (let ci = 1; ci <= sourceSheet.columnCount; ci++) {
      xraySheet.getColumn(ci).width = sourceSheet.getColumn(ci).width;
    }

    // Copy toàn bộ header (5 dòng) sang XAY LAP
    for (let h = 1; h <= 5; h++) {
      const srcRow = sourceSheet.getRow(h);
      const destRow = xraySheet.getRow(h);
      destRow.values = srcRow.values;
      srcRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const destCell = destRow.getCell(colNumber);
        destCell.style = JSON.parse(JSON.stringify(cell.style || {}));
      });
      destRow.height = srcRow.height;
      xrayRowIndexMap.set(h, h);
    }

    let xrayRowTarget = 6;
    for (const rowIdx of xrayIndices) {
      const srcRow = sourceSheet.getRow(rowIdx);
      const destRow = xraySheet.getRow(xrayRowTarget);
      destRow.values = srcRow.values;
      srcRow.eachCell({ includeEmpty: true }, (cell, colNumber) => {
        const destCell = destRow.getCell(colNumber);
        destCell.style = JSON.parse(JSON.stringify(cell.style || {}));
      });
      destRow.height = srcRow.height;
      xrayRowIndexMap.set(rowIdx, xrayRowTarget);
      xrayRowTarget++;
    }

    // Đồng bộ views/pageSetup cho XAY LAP
    xraySheet.views = JSON.parse(JSON.stringify(sourceSheet.views || []));
    xraySheet.pageSetup = JSON.parse(
      JSON.stringify(sourceSheet.pageSetup || {}),
    );

    // Tái lập Merge Cells cho XAY LAP
    if (sourceSheet._merges) {
      Object.values(sourceSheet._merges).forEach((m) => {
        const startMapped = xrayRowIndexMap.get(m.top);
        const endMapped = xrayRowIndexMap.get(m.bottom);
        if (startMapped && endMapped) {
          let allRowsKept = true;
          for (let r = m.top; r <= m.bottom; r++) {
            if (!xrayRowIndexMap.has(r)) {
              allRowsKept = false;
              break;
            }
          }
          if (allRowsKept) {
            xraySheet.mergeCells(startMapped, m.left, endMapped, m.right);
          }
        }
      });
    }

    progress.value = 85;
    await yieldToUI();

    // === BƯỚC 6: Tạo sheet "Data" - BẢN GỐC (Đưa xuống cuối) ===
    status.value = `📋 Đang lưu bản gốc "Data" vào tab cuối...`;
    const originalDataSheet = workbook.addWorksheet("Data");
    // Sử dụng structuredClone để copy model (giữ 100% định dạng, merge cells, v.v.)
    const clonedModel = structuredClone(sourceSheet.model);
    clonedModel.name = "Data";
    clonedModel.id = originalDataSheet.id;
    originalDataSheet.model = clonedModel;

    // Đảm bảo độ rộng cột cũng được copy (model đôi khi không đi kèm width)
    for (let ci = 1; ci <= sourceSheet.columnCount; ci++) {
      originalDataSheet.getColumn(ci).width = sourceSheet.getColumn(ci).width;
    }

    // === BƯỚC 7: Xóa sheet nguồn (Sheet 0) để đẩy "Data (2)" lên vị trí đầu tiên ===
    workbook.removeWorksheet(sourceSheet.id);

    // === BƯỚC 8: Hoàn tất ===
    status.value = "✅ Đang hoàn tất...";
    progress.value = 95;
    await yieldToUI();

    let finalTotalRows = 0;
    workbook.eachSheet((ws) => {
      finalTotalRows += ws.rowCount;
    });

    workbookInstance.value = workbook;
    sheetNames.value = workbook.worksheets.map((ws) => ws.name);
    rowCount.value = finalTotalRows;

    progress.value = 100;
    status.value = `✅ Hoàn tất! (${finalTotalRows.toLocaleString()} dòng, đã lọc ${deleteTotal.toLocaleString()} dòng)`;
    isDone.value = true;
    isProcessing.value = false;

    updatePreviewData(0);
  } catch (err) {
    console.error(err);
    error.value = err.message || "Lỗi hệ thống ExcelJS.";
    status.value = `❌ Lỗi: ${error.value}`;
    isProcessing.value = false;
    progress.value = 0;
  }
};

const handleFileUpload = (e) => {
  const selectedFile = e.target.files?.[0] || e.dataTransfer?.files?.[0];
  if (!selectedFile) return;
  file.value = selectedFile;
  fileName.value = selectedFile.name;
  status.value = `Sẵn sàng: ${selectedFile.name}`;
  isDone.value = false;
};

const updatePreviewData = async (index) => {
  if (!workbookInstance.value) return;
  activeSheetIndex.value = index;
  const worksheet = workbookInstance.value.worksheets[index];
  await nextTick();
  renderPreview(worksheet);
};

const renderPreview = (worksheet) => {
  if (!spreadsheetRef.value) return;
  spreadsheetRef.value.innerHTML = "";

  // Tạo container bảng
  const table = document.createElement("table");
  table.style.borderCollapse = "collapse";
  table.style.backgroundColor = "white";
  table.style.minWidth = "100%";

  // Xác định số cột lớn nhất
  let maxCol = 10;
  worksheet.eachRow({ includeEmpty: true }, (row) => {
    maxCol = Math.max(maxCol, row.cellCount);
  });

  // Duyệt dòng
  worksheet.eachRow({ includeEmpty: true }, (row, rowNumber) => {
    if (rowNumber > 150) return; // Preview 150 dòng
    const tr = document.createElement("tr");
    tr.style.height = (row.height || 20) + "px";

    for (let i = 1; i <= maxCol; i++) {
      const cell = row.getCell(i);
      const td = document.createElement("td");

      // Basic Style
      td.style.border = "1px solid #cbd5e1";
      td.style.padding = "4px 8px";
      td.style.whiteSpace = "nowrap";
      td.style.fontSize = "13px";

      // Excel Styles
      const s = cell.style || {};
      const f = s.font || {};
      const b = s.fill || {};
      const a = s.alignment || {};

      if (f.bold) td.style.fontWeight = "bold";
      if (f.italic) td.style.fontStyle = "italic";
      if (f.underline) td.style.textDecoration = "underline";
      if (f.color && f.color.argb) {
        td.style.color =
          "#" +
          (f.color.argb.length === 8
            ? f.color.argb.substring(2)
            : f.color.argb);
      }
      if (b.type === "pattern" && b.fgColor && b.fgColor.argb) {
        td.style.backgroundColor =
          "#" +
          (b.fgColor.argb.length === 8
            ? b.fgColor.argb.substring(2)
            : b.fgColor.argb);
      }
      if (a.horizontal) td.style.textAlign = a.horizontal;
      if (a.vertical) td.style.verticalAlign = a.vertical;

      // TEXT CONTENT - Dùng cell.text thay vì cell.value để đảm bảo lấy được hiển thị
      td.innerText = cell.text || "";

      tr.appendChild(td);
    }
    table.appendChild(tr);
  });

  const wrapper = document.createElement("div");
  wrapper.style.padding = "20px";
  wrapper.style.overflow = "auto";
  wrapper.style.height = "100%";
  wrapper.style.backgroundColor = "#f1f5f9";

  const card = document.createElement("div");
  card.style.display = "inline-block";
  card.style.minWidth = "100%";
  card.style.backgroundColor = "white";
  card.style.boxShadow = "0 1px 3px 0 rgba(0, 0, 0, 0.1)";

  card.appendChild(table);
  wrapper.appendChild(card);
  spreadsheetRef.value.appendChild(wrapper);
};

const downloadResult = async () => {
  if (!workbookInstance.value || isDownloading.value) return;

  try {
    isDownloading.value = true;
    status.value = "💾 Đang nén và chuẩn bị file tải về (Vui lòng đợi)...";

    // Để UI cập nhật thông báo trước khi bắt đầu tác vụ nặng
    await nextTick();
    await yieldToUI();

    const buffer = await workbookInstance.value.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
    saveAs(blob, `processed_${fileName.value}`);

    status.value = "✅ Đã tải file thành công!";
  } catch (err) {
    console.error(err);
    status.value = "❌ Lỗi khi xuất file Excel.";
  } finally {
    isDownloading.value = false;
  }
};

const togglePreview = () => {
  showPreview.value = !showPreview.value;
  if (showPreview.value) updatePreviewData(0);
};

const reset = () => {
  file.value = null;
  fileName.value = "";
  workbookInstance.value = null;
  isDone.value = false;
  status.value = "Chờ chọn file...";
};
</script>

<template>
  <div class="min-h-screen bg-slate-50 font-sans text-slate-900 pb-12">
    <header
      class="bg-indigo-700 text-white shadow-xl py-4 px-6 sticky top-0 z-30 flex justify-between items-center"
    >
      <h1 class="text-xl font-black tracking-tight">
        EXCEL <span class="text-indigo-200">MASTER</span>
      </h1>
      <span class="text-xs font-mono bg-indigo-800 px-3 py-1 rounded-full"
        >v3.0 - ExcelJS Powered</span
      >
    </header>

    <main class="max-w-2xl mx-auto mt-12 px-4">
      <div
        class="bg-white rounded-[2rem] shadow-2xl p-10 border border-slate-100"
      >
        <div class="mb-10 text-center">
          <h2 class="text-3xl font-extrabold text-slate-800 mb-2">
            Thông tin hồ sơ thầu
          </h2>
          <p class="text-slate-400 font-medium">
            Lọc dữ liệu & Giữ nguyên 100% định dạng
          </p>
        </div>

        <div @dragover.prevent @drop.prevent="handleFileUpload" class="mb-8">
          <label class="relative block cursor-pointer">
            <input
              type="file"
              class="hidden"
              accept=".xlsx"
              @change="handleFileUpload"
            />
            <div
              :class="[
                'border-4 border-dashed rounded-3xl p-16 text-center transition-all',
                file
                  ? 'border-indigo-500 bg-indigo-50'
                  : 'border-slate-200 bg-slate-50 hover:bg-white hover:border-indigo-300',
              ]"
            >
              <div
                class="bg-indigo-600 w-16 h-16 rounded-2xl flex items-center justify-center text-white mx-auto mb-6 shadow-xl shadow-indigo-200"
              >
                <svg
                  xmlns="http://www.w3.org/2000/svg"
                  class="h-8 w-8"
                  fill="none"
                  viewBox="0 0 24 24"
                  stroke="currentColor"
                >
                  <path
                    stroke-linecap="round"
                    stroke-linejoin="round"
                    stroke-width="2"
                    d="M12 4v16m8-8H4"
                  />
                </svg>
              </div>
              <p class="text-lg font-bold text-slate-700">
                {{ fileName || "Chọn file Excel của bạn" }}
              </p>
              <p class="text-sm text-slate-400 mt-2">Hỗ trợ định dạng .xlsx</p>
            </div>
          </label>
        </div>

        <div class="space-y-4">
          <div
            class="bg-slate-50 p-4 rounded-2xl text-center text-slate-600 font-bold border border-slate-100"
          >
            {{ status }}
          </div>

          <!-- Progress Bar -->
          <div
            v-if="isProcessing"
            class="w-full bg-slate-200 rounded-full h-3 overflow-hidden"
          >
            <div
              class="h-full bg-gradient-to-r from-indigo-500 to-purple-500 rounded-full transition-all duration-300 ease-out"
              :style="{ width: progress + '%' }"
            ></div>
          </div>

          <button
            v-if="file && !isDone && !isProcessing"
            @click="processExcel"
            class="w-full py-5 bg-indigo-600 text-white font-black rounded-2xl shadow-indigo-100 shadow-xl hover:bg-indigo-700 transition-all text-lg uppercase tracking-wider"
          >
            Xử lý ngay
          </button>

          <div v-if="isDone" class="grid grid-cols-2 gap-4">
            <button
              @click="togglePreview"
              class="py-5 bg-white border-2 border-slate-200 text-slate-700 font-bold rounded-2xl hover:border-indigo-500 transition-all"
            >
              XEM TRƯỚC
            </button>
            <button
              :disabled="isDownloading"
              @click="downloadResult"
              class="py-5 bg-emerald-600 text-white font-bold rounded-2xl shadow-xl shadow-emerald-100 hover:bg-emerald-700 transition-all disabled:bg-emerald-300 disabled:cursor-not-allowed flex items-center justify-center gap-2"
            >
              <span v-if="isDownloading" class="animate-spin">🌀</span>
              {{ isDownloading ? "ĐANG NÉN..." : "TẢI FILE" }}
            </button>
          </div>

          <button
            v-if="file"
            @click="reset"
            class="w-full text-slate-400 font-bold hover:text-red-500 transition-colors uppercase text-xs tracking-widest mt-4"
          >
            Hủy file hiện tại
          </button>
        </div>
      </div>
    </main>

    <Transition
      enter-active-class="duration-300 ease-out"
      enter-from-class="opacity-0 scale-95"
      enter-to-class="opacity-100 scale-100"
      leave-active-class="duration-200 ease-in"
      leave-from-class="opacity-100 scale-100"
      leave-to-class="opacity-0 scale-95"
    >
      <div
        v-if="showPreview"
        class="fixed inset-0 z-50 flex items-center justify-center p-6"
      >
        <div
          class="absolute inset-0 bg-slate-900/80 backdrop-blur-md"
          @click="togglePreview"
        ></div>
        <div
          class="bg-white rounded-[2.5rem] shadow-full w-full max-w-[95vw] h-[90vh] overflow-hidden flex flex-col relative z-50 border border-white/20"
        >
          <div
            class="px-10 py-6 border-b flex justify-between items-center bg-white"
          >
            <div class="flex items-center gap-6">
              <h3 class="text-2xl font-black text-slate-800">
                PREVIEW <span class="text-indigo-600">FIDELITY</span>
              </h3>
              <div class="flex bg-slate-100 p-1 rounded-xl">
                <button
                  v-for="(name, index) in sheetNames"
                  :key="name"
                  @click="updatePreviewData(index)"
                  :class="[
                    'px-6 py-2 rounded-lg text-sm font-bold transition-all',
                    activeSheetIndex === index
                      ? 'bg-white text-indigo-600 shadow-md'
                      : 'text-slate-400 hover:text-slate-600',
                  ]"
                >
                  {{ name }}
                </button>
              </div>
            </div>
            <button
              @click="togglePreview"
              class="bg-slate-100 hover:bg-slate-200 w-12 h-12 flex items-center justify-center rounded-full text-slate-500 text-2xl transition-all"
            >
              ×
            </button>
          </div>

          <div class="flex-grow relative overflow-hidden bg-slate-100">
            <div ref="spreadsheetRef" class="absolute inset-0"></div>
          </div>

          <div class="p-8 border-t bg-white flex justify-between items-center">
            <p class="text-slate-400 text-sm font-medium italic">
              * Mọi định dạng màu sắc & gộp ô đã được bảo toàn thành công vào
              sheet Data và Data (2)
            </p>
            <button
              @click="togglePreview"
              class="px-12 py-3 bg-indigo-600 text-white font-black rounded-2xl shadow-xl hover:bg-indigo-700 transition-all"
            >
              ĐÓNG
            </button>
          </div>
        </div>
      </div>
    </Transition>
  </div>
</template>

<style>
.shadow-full {
  box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.5);
}
</style>
