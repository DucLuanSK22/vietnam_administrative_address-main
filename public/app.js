document.addEventListener('DOMContentLoaded', () => {
  // State management
  let currentFile = null;
  let processedData = [];
  let filteredData = [];
  let currentFilter = 'all';

  // --- TAB NAVIGATION ---
  const tabBtns = document.querySelectorAll('.tab-btn');
  const tabContents = document.querySelectorAll('.tab-content');

  tabBtns.forEach(btn => {
    btn.addEventListener('click', () => {
      tabBtns.forEach(b => b.classList.remove('active'));
      tabContents.forEach(c => c.classList.remove('active'));
      
      btn.classList.add('active');
      const tabId = btn.getAttribute('data-tab');
      document.getElementById(tabId).classList.add('active');
    });
  });

  // --- EXCEL DRAG & DROP & FILE SELECTION ---
  const dropzone = document.getElementById('dropzone');
  const fileInput = document.getElementById('excel-file-input');
  const fileConfig = document.getElementById('file-config');
  const fileNameDisplay = document.getElementById('file-name-display');
  const fileSizeRows = document.getElementById('file-size-rows');
  const btnChangeFile = document.getElementById('btn-change-file');
  const selectSheet = document.getElementById('select-sheet');
  const selectColumn = document.getElementById('select-column');
  const selectMultiple = document.getElementById('select-multiple');
  const btnProcessExcel = document.getElementById('btn-process-excel');
  const resultsSection = document.getElementById('results-section');

  // Drag effects
  ['dragenter', 'dragover'].forEach(eventName => {
    dropzone.addEventListener(eventName, (e) => {
      e.preventDefault();
      dropzone.classList.add('dragover');
    }, false);
  });

  ['dragleave', 'drop'].forEach(eventName => {
    dropzone.addEventListener(eventName, (e) => {
      e.preventDefault();
      dropzone.classList.remove('dragover');
    }, false);
  });

  dropzone.addEventListener('drop', (e) => {
    const files = e.dataTransfer.files;
    if (files.length > 0) {
      handleFileSelected(files[0]);
    }
  });

  fileInput.addEventListener('change', (e) => {
    if (e.target.files.length > 0) {
      handleFileSelected(e.target.files[0]);
    }
  });

  btnChangeFile.addEventListener('click', () => {
    currentFile = null;
    fileInput.value = '';
    dropzone.classList.remove('hidden');
    fileConfig.classList.add('hidden');
    resultsSection.classList.add('hidden');
  });

  async function handleFileSelected(file) {
    if (!file.name.match(/\.(xlsx|xls)$/i)) {
      alert('Vui lòng chọn tệp Excel có định dạng .xlsx hoặc .xls');
      return;
    }

    currentFile = file;
    fileNameDisplay.textContent = file.name;
    fileSizeRows.textContent = `${(file.size / 1024).toFixed(1)} KB • Đang tải thông tin tệp...`;

    const formData = new FormData();
    formData.append('file', file);

    try {
      btnProcessExcel.disabled = true;
      btnProcessExcel.innerHTML = '⏳ Đang đọc tệp Excel...';

      const response = await fetch('/api/parse-excel-headers', {
        method: 'POST',
        body: formData
      });

      const result = await response.json();
      if (!response.ok) throw new Error(result.error || 'Không thể đọc tệp Excel');

      fileSizeRows.textContent = `${(file.size / 1024).toFixed(1)} KB • ${result.totalRows} dòng dữ liệu`;

      // Populate sheets
      selectSheet.innerHTML = result.sheetNames.map(s => `<option value="${s}">${s}</option>`).join('');

      // Populate columns
      selectColumn.innerHTML = result.headers.map(h => {
        const isDetected = h === result.detectedAddressColumn;
        return `<option value="${h}" ${isDetected ? 'selected' : ''}>${h} ${isDetected ? '(Tự động phát hiện)' : ''}</option>`;
      }).join('');

      dropzone.classList.add('hidden');
      fileConfig.classList.remove('hidden');
    } catch (err) {
      alert('Lỗi: ' + err.message);
      fileInput.value = '';
      currentFile = null;
    } finally {
      btnProcessExcel.disabled = false;
      btnProcessExcel.innerHTML = '🚀 Bắt đầu chuyển đổi dữ liệu';
    }
  }

  // --- PROCESS EXCEL CONVERSION ---
  btnProcessExcel.addEventListener('click', async () => {
    if (!currentFile) return;

    const addressCol = selectColumn.value;
    const sheetName = selectSheet.value;
    const multipleOpt = selectMultiple.value;

    const formData = new FormData();
    formData.append('file', currentFile);
    formData.append('address_column', addressCol);
    formData.append('sheet_name', sheetName);
    formData.append('multiple', multipleOpt);

    try {
      btnProcessExcel.disabled = true;
      btnProcessExcel.innerHTML = '⚡ Đang thực hiện chuyển đổi dữ liệu...';

      const response = await fetch('/api/convert-excel-json', {
        method: 'POST',
        body: formData
      });

      const result = await response.json();
      if (!response.ok) throw new Error(result.error || 'Lỗi xử lý dữ liệu');

      processedData = result.data;
      
      // Update statistics
      document.getElementById('stat-total').textContent = result.totalRows.toLocaleString();
      document.getElementById('stat-matched').textContent = result.matchedCount.toLocaleString();
      document.getElementById('stat-ambiguous').textContent = result.ambiguousCount.toLocaleString();
      document.getElementById('stat-notfound').textContent = result.notFoundCount.toLocaleString();

      resultsSection.classList.remove('hidden');
      resultsSection.scrollIntoView({ behavior: 'smooth' });

      // Render table
      filterAndRenderTable();
    } catch (err) {
      alert('Lỗi khi xử lý chuyển đổi: ' + err.message);
    } finally {
      btnProcessExcel.disabled = false;
      btnProcessExcel.innerHTML = '🚀 Bắt đầu chuyển đổi dữ liệu';
    }
  });

  // --- FILTER & SEARCH TABLE ---
  const searchInput = document.getElementById('table-search');
  const filterBtns = document.querySelectorAll('.filter-btn');

  searchInput.addEventListener('input', () => filterAndRenderTable());

  filterBtns.forEach(btn => {
    btn.addEventListener('click', () => {
      filterBtns.forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      currentFilter = btn.getAttribute('data-filter');
      filterAndRenderTable();
    });
  });

  function filterAndRenderTable() {
    const searchTerm = searchInput.value.trim().toLowerCase();

    filteredData = processedData.filter(row => {
      // Filter by status tab
      const statusStr = row["Trạng thái"] || '';
      if (currentFilter === 'matched' && !statusStr.includes('Khớp hoàn toàn')) return false;
      if (currentFilter === 'ambiguous' && !statusStr.includes('Ambiguous')) return false;
      if (currentFilter === 'notfound' && !statusStr.includes('Not Found')) return false;

      // Filter by search query
      if (searchTerm) {
        const rawText = JSON.stringify(row).toLowerCase();
        if (!rawText.includes(searchTerm)) return false;
      }

      return true;
    });

    renderTableRows(filteredData);
  }

  function renderTableRows(data) {
    const tbody = document.getElementById('table-body');
    if (data.length === 0) {
      tbody.innerHTML = `<tr><td colspan="8" style="text-align: center; padding: 2rem; color: #94a3b8;">Không tìm thấy dòng dữ liệu nào phù hợp.</td></tr>`;
      return;
    }

    // Render top 200 rows for performance
    const renderList = data.slice(0, 200);

    tbody.innerHTML = renderList.map((row, idx) => {
      const statusStr = row["Trạng thái"] || '';
      let badgeClass = 'status-matched';
      if (statusStr.includes('Ambiguous')) badgeClass = 'status-ambiguous';
      else if (statusStr.includes('Not Found') || statusStr.includes('Trống')) badgeClass = 'status-notfound';

      const inputAddress = row[selectColumn.value] || Object.values(row)[0] || '';
      const streetAddress = row["Số nhà / Tên đường"] || '-';
      const convertedText = row["Địa chỉ mới đầy đủ"] || '-';
      const newProvince = row["Tỉnh / Thành phố mới"] || '-';
      const newWard = row["Phường / Xã mới"] || '-';
      const confidence = row["Độ tin cậy (%)"] || '0%';

      return `
        <tr>
          <td>${idx + 1}</td>
          <td><strong>${escapeHtml(inputAddress)}</strong></td>
          <td>${escapeHtml(streetAddress)}</td>
          <td style="color: #38bdf8;">${escapeHtml(convertedText)}</td>
          <td>${escapeHtml(newProvince)}</td>
          <td>${escapeHtml(newWard)}</td>
          <td><strong>${confidence}</strong></td>
          <td><span class="badge-status ${badgeClass}">${statusStr}</span></td>
        </tr>
      `;
    }).join('');
  }

  function escapeHtml(str) {
    if (!str) return '';
    return String(str).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  // --- EXPORT TO EXCEL DOWNLOAD ---
  document.getElementById('btn-export-excel').addEventListener('click', async () => {
    if (!processedData || processedData.length === 0) return;

    try {
      const response = await fetch('/api/export-excel-download', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          data: processedData,
          filename: `ket_qua_chuyen_doi_${currentFile ? currentFile.name.replace(/\.[^/.]+$/, '') : 'dia_chi'}.xlsx`
        })
      });

      if (!response.ok) throw new Error('Không thể xuất file Excel');

      const blob = await response.blob();
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `ket_qua_chuyen_doi_${currentFile ? currentFile.name.replace(/\.[^/.]+$/, '') : 'dia_chi'}.xlsx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.URL.revokeObjectURL(url);
    } catch (err) {
      alert('Lỗi xuất file Excel: ' + err.message);
    }
  });

  // --- SINGLE ADDRESS CONVERTER ---
  const singleInput = document.getElementById('single-address-input');
  const btnConvertSingle = document.getElementById('btn-convert-single');
  const singleResultCard = document.getElementById('single-result-card');

  btnConvertSingle.addEventListener('click', () => runSingleConversion());
  singleInput.addEventListener('keypress', (e) => {
    if (e.key === 'Enter') runSingleConversion();
  });

  async function runSingleConversion() {
    const text = singleInput.value.trim();
    if (!text) return;

    try {
      btnConvertSingle.disabled = true;
      btnConvertSingle.textContent = 'Đang xử lý...';

      const response = await fetch('/api/convert-single', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ text, options: { multiple: 'all' } })
      });

      const res = await response.json();
      if (!response.ok) throw new Error(res.error || 'Lỗi chuyển đổi');

      // Populate UI fields
      document.getElementById('res-converted-text').textContent = res.converted_text || (res.conversion?.status === 'matched' ? text : 'Không tìm thấy địa chỉ mới');
      document.getElementById('res-street-address').textContent = res.street_address || '-';
      document.getElementById('res-new-province').textContent = res.converted?.province?.name_with_type || '-';
      
      const newWardName = res.converted?.ward?.name_with_type || '-';
      const newWardCode = res.converted?.ward?.code ? ` (Mã: ${res.converted.ward.code})` : '';
      document.getElementById('res-new-ward').textContent = newWardName + newWardCode;

      const confidenceVal = Math.round((res.conversion?.confidence || 0) * 100);
      document.getElementById('confidence-bar').style.width = `${confidenceVal}%`;
      document.getElementById('confidence-text').textContent = `${confidenceVal}%`;

      document.getElementById('res-input-type').textContent = res.input_type === 'old' ? 'Địa chỉ Cũ (Đã convert)' : 'Địa chỉ Mới';

      // Status badge
      const badge = document.getElementById('single-status-badge');
      const st = res.conversion?.status;
      if (st === 'matched') {
        badge.className = 'badge-status status-matched';
        badge.textContent = 'Khớp hoàn toàn';
      } else if (st === 'ambiguous') {
        badge.className = 'badge-status status-ambiguous';
        badge.textContent = 'Nghi vấn / Ambiguous';
      } else {
        badge.className = 'badge-status status-notfound';
        badge.textContent = 'Không khớp';
      }

      // Candidates
      const candidatesContainer = document.getElementById('candidates-container');
      const candidatesList = document.getElementById('candidates-list');
      if (res.conversion?.candidates && res.conversion.candidates.length > 0) {
        candidatesList.innerHTML = res.conversion.candidates.map(c => `
          <div class="candidate-item">
            📍 <strong>${c.new_ward?.name_with_type || ''}</strong> thuộc <strong>${c.new_province?.name_with_type || ''}</strong> (Mã xã: ${c.new_ward?.code || ''})
          </div>
        `).join('');
        candidatesContainer.classList.remove('hidden');
      } else {
        candidatesContainer.classList.add('hidden');
      }

      // Raw JSON
      document.getElementById('json-viewer').textContent = JSON.stringify(res, null, 2);

      singleResultCard.classList.remove('hidden');
    } catch (err) {
      alert('Lỗi: ' + err.message);
    } finally {
      btnConvertSingle.disabled = false;
      btnConvertSingle.textContent = 'Chuyển đổi ngay';
    }
  }
});
