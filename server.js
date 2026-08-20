import express from 'express';
import multer from 'multer';
import * as XLSX from 'xlsx';
import path from 'path';
import { fileURLToPath } from 'url';
import { convertAddressText, convertOldToNew } from './src/index.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = process.env.PORT || 3000;

const upload = multer({ storage: multer.memoryStorage() });

app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));

// Helper to auto-detect address column
function detectAddressColumn(headers) {
  if (!headers || headers.length === 0) return null;
  const keywords = ['dia chi', 'diachi', 'address', 'dia_chi', 'thong tin dia chi', 'dia chi cu'];
  for (const h of headers) {
    const norm = String(h).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    if (keywords.some(k => norm.includes(k))) {
      return h;
    }
  }
  return headers[0];
}

// 1. GET /api/sample-excel: Download sample input Excel file
app.get('/api/sample-excel', (req, res) => {
  try {
    const sampleData = [
      {
        "STT": 1,
        "Họ và tên / Mã NV": "NV001 - Nguyễn Văn A",
        "Địa chỉ hành chính cũ / mới": "123 Lê Lợi, Phường Đa Kao, Quận 1, TP Hồ Chí Minh",
        "Ghi chú": "Ví dụ địa chỉ có số nhà đầy đủ"
      },
      {
        "STT": 2,
        "Họ và tên / Mã NV": "NV002 - Trần Thị B",
        "Địa chỉ hành chính cũ / mới": "Số 45 Lý Thường Kiệt, Phường Hàng Bài, Quận Hoàn Kiếm, Hà Nội",
        "Ghi chú": "Ví dụ địa chỉ tại Hà Nội"
      },
      {
        "STT": 3,
        "Họ và tên / Mã NV": "NV003 - Lê Văn C",
        "Địa chỉ hành chính cũ / mới": "456 Đường 3/2, Phường 12, Quận 10, TP Hồ Chí Minh",
        "Ghi chú": "Ví dụ khu vực sáp nhập phường"
      },
      {
        "STT": 4,
        "Họ và tên / Mã NV": "NV004 - Phạm Văn D",
        "Địa chỉ hành chính cũ / mới": "Thôn 2, Xã Tân An, Huyện Thanh Hà, Tỉnh Hải Dương",
        "Ghi chú": "Ví dụ địa chỉ ở khu vực xã / nông thôn"
      },
      {
        "STT": 5,
        "Họ và tên / Mã NV": "NV005 - Hoàng Thị E",
        "Địa chỉ hành chính cũ / mới": "Số 88 Ngô Quyền, Phường Máy Chai, Quận Ngô Quyền, TP Hải Phòng",
        "Ghi chú": "Ví dụ địa chỉ tại Hải Phòng"
      },
      {
        "STT": 6,
        "Họ và tên / Mã NV": "NV006 - Vũ Văn F",
        "Địa chỉ hành chính cũ / mới": "Phường Tân Định, Quận 1, TP Hồ Chí Minh",
        "Ghi chú": "Ví dụ chỉ có địa danh không số nhà"
      },
      {
        "STT": 7,
        "Họ và tên / Mã NV": "NV007 - Đỗ Thị G",
        "Địa chỉ hành chính cũ / mới": "100 Nguyễn Văn Linh, Phường Nam Dương, Quận Hải Châu, TP Đà Nẵng",
        "Ghi chú": "Ví dụ địa chỉ tại Đà Nẵng"
      }
    ];

    const worksheet = XLSX.utils.json_to_sheet(sampleData);
    
    // Set auto column width
    worksheet['!cols'] = [
      { wch: 6 },
      { wch: 25 },
      { wch: 65 },
      { wch: 35 }
    ];

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Mau_Dia_Chi_Input");

    const excelBuffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="mau_input_dia_chi.xlsx"');
    return res.send(excelBuffer);
  } catch (err) {
    console.error("Lỗi tạo file mẫu:", err);
    return res.status(500).json({ error: "Không thể tạo file mẫu Excel" });
  }
});

// Helper function to process uploaded excel rows
function processExcelRows(rows, addressColumn, options = {}) {
  const multiple = options.multiple || 'first';
  const strict = options.strict === true || options.strict === 'true';

  return rows.map((row) => {
    const rawAddress = row[addressColumn] !== undefined && row[addressColumn] !== null ? String(row[addressColumn]).trim() : '';
    
    if (!rawAddress) {
      return {
        ...row,
        "Số nhà / Tên đường": "",
        "Địa chỉ mới đầy đủ": "",
        "Tỉnh / Thành phố mới": "",
        "Phường / Xã mới": "",
        "Mã Phường / Xã mới": "",
        "Trạng thái": "Trống",
        "Độ tin cậy (%)": "0%",
        "Ghi chú / Phương án sáp nhập": "Dữ liệu địa chỉ đầu vào trống"
      };
    }

    const conversionResult = convertAddressText(rawAddress, { multiple, strict });

    let statusText = 'Khớp hoàn toàn';
    if (conversionResult.conversion?.status === 'ambiguous') {
      statusText = 'Nghi vấn / Nhiều kết quả (Ambiguous)';
    } else if (conversionResult.conversion?.status === 'not_found' || conversionResult.conversion?.status === 'invalid_input') {
      statusText = 'Không tìm thấy (Not Found)';
    }

    const newProvince = conversionResult.converted?.province?.name_with_type || '';
    const newWard = conversionResult.converted?.ward?.name_with_type || '';
    const newWardCode = conversionResult.converted?.ward?.code || '';
    const confidencePct = Math.round((conversionResult.conversion?.confidence || 0) * 100) + '%';

    let candidatesSummary = '';
    if (conversionResult.conversion?.candidates && conversionResult.conversion.candidates.length > 0) {
      candidatesSummary = conversionResult.conversion.candidates.map(c => {
        const wardName = c.new_ward?.name_with_type || '';
        const provName = c.new_province?.name_with_type || '';
        return `${wardName} (${provName})`;
      }).join(' | ');
    }

    return {
      ...row,
      "Số nhà / Tên đường": conversionResult.street_address || "",
      "Địa chỉ mới đầy đủ": conversionResult.converted_text || (statusText === 'Khớp hoàn toàn' ? rawAddress : ""),
      "Tỉnh / Thành phố mới": newProvince,
      "Phường / Xã mới": newWard,
      "Mã Phường / Xã mới": newWardCode,
      "Trạng thái": statusText,
      "Độ tin cậy (%)": confidencePct,
      "Ghi chú / Phương án sáp nhập": candidatesSummary || (conversionResult.input_type === 'new' ? 'Địa chỉ đã ở định dạng mới' : '')
    };
  });
}

// 2. POST /api/parse-excel-headers: Extract sheets and column headers from uploaded file
app.post('/api/parse-excel-headers', upload.single('file'), (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: 'Vui lòng tải lên tệp Excel (.xlsx hoặc .xls)' });
    }
    const workbook = XLSX.read(req.file.buffer, { type: 'buffer' });
    const sheetNames = workbook.SheetNames;
    if (sheetNames.length === 0) {
      return res.status(400).json({ error: 'File Excel không chứa Sheet nào.' });
    }

    const firstSheet = workbook.Sheets[sheetNames[0]];
    const jsonData = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
    
    if (jsonData.length === 0) {
      return res.status(400).json({ error: 'Sheet Excel không có dữ liệu.' });
    }

    const headers = Object.keys(jsonData[0]);
    const detectedCol = detectAddressColumn(headers);

    return res.json({
      sheetNames,
      headers,
      detectedAddressColumn: detectedCol,
      totalRows: jsonData.length,
      sampleRows: jsonData.slice(0, 5)
    });
  } catch (err) {
    console.error("Lỗi parse file Excel:", err);
    return res.status(500).json({ error: "Lỗi xử lý file Excel: " + err.message });
  }
});

// 3. POST /api/convert-excel-json: Convert and return JSON preview data for web UI
app.post('/api/convert-excel-json', upload.single('file'), (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).json({ error: 'Vui lòng tải lên tệp Excel.' });
    }

    const addressColumn = req.body.address_column;
    const multiple = req.body.multiple || 'first';
    const strict = req.body.strict === 'true' || req.body.strict === true;

    const workbook = XLSX.read(req.file.buffer, { type: 'buffer' });
    const sheetName = req.body.sheet_name || workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];

    if (!sheet) {
      return res.status(400).json({ error: `Không tìm thấy sheet ${sheetName}` });
    }

    const rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
    if (rows.length === 0) {
      return res.status(400).json({ error: 'Sheet không có dữ liệu.' });
    }

    const targetCol = addressColumn || detectAddressColumn(Object.keys(rows[0]));
    if (!targetCol) {
      return res.status(400).json({ error: 'Không tìm thấy cột địa chỉ.' });
    }

    const processedRows = processExcelRows(rows, targetCol, { multiple, strict });

    // Calculate metrics
    let matchedCount = 0;
    let ambiguousCount = 0;
    let notFoundCount = 0;

    processedRows.forEach(r => {
      const st = r["Trạng thái"];
      if (st === 'Khớp hoàn toàn') matchedCount++;
      else if (st.includes('Ambiguous')) ambiguousCount++;
      else notFoundCount++;
    });

    return res.json({
      totalRows: processedRows.length,
      matchedCount,
      ambiguousCount,
      notFoundCount,
      addressColumn: targetCol,
      data: processedRows
    });
  } catch (err) {
    console.error("Lỗi chuyển đổi dữ liệu Excel JSON:", err);
    return res.status(500).json({ error: "Lỗi xử lý chuyển đổi: " + err.message });
  }
});

// 4. POST /api/export-excel-download: Export processed JSON array to Excel file
app.post('/api/export-excel-download', (req, res) => {
  try {
    const { data, filename } = req.body;
    if (!data || !Array.isArray(data) || data.length === 0) {
      return res.status(400).json({ error: 'Không có dữ liệu để xuất Excel.' });
    }

    const worksheet = XLSX.utils.json_to_sheet(data);
    
    // Auto-fit column widths
    const headers = Object.keys(data[0]);
    worksheet['!cols'] = headers.map(h => {
      let maxLen = h.length;
      data.forEach(row => {
        const val = String(row[h] || '');
        if (val.length > maxLen) maxLen = val.length;
      });
      return { wch: Math.min(Math.max(maxLen + 2, 12), 60) };
    });

    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Dia_Chi_Da_Chuyen_Doi");

    const excelBuffer = XLSX.write(workbook, { type: 'buffer', bookType: 'xlsx' });

    const outName = filename || `ket_qua_chuyen_doi_dia_chi_${Date.now()}.xlsx`;

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${outName}"`);
    return res.send(excelBuffer);
  } catch (err) {
    console.error("Lỗi xuất file Excel:", err);
    return res.status(500).json({ error: "Lỗi xuất file Excel: " + err.message });
  }
});

// 5. POST /api/convert-single: Single address text conversion
app.post('/api/convert-single', (req, res) => {
  try {
    const { text, options } = req.body;
    if (!text || typeof text !== 'string') {
      return res.status(400).json({ error: 'Vui lòng cung cấp chuỗi địa chỉ (text).' });
    }

    const result = convertAddressText(text, options || { multiple: 'first' });
    return res.json(result);
  } catch (err) {
    console.error("Lỗi chuyển đổi đơn:", err);
    return res.status(500).json({ error: "Lỗi chuyển đổi địa chỉ: " + err.message });
  }
});

app.listen(PORT, () => {
  console.log(`====================================================`);
  console.log(`🚀 Server Localhost đã khởi động tại: http://localhost:${PORT}`);
  console.log(`====================================================`);
});
