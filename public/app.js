const MAX_FILE_BYTES = 25 * 1024 * 1024;

const elements = {
  steps: [...document.querySelectorAll('.step')],
  uploadPanel: document.getElementById('uploadPanel'),
  setupPanel: document.getElementById('setupPanel'),
  successPanel: document.getElementById('successPanel'),
  dropzone: document.getElementById('dropzone'),
  fileInput: document.getElementById('fileInput'),
  uploadError: document.getElementById('uploadError'),
  uploadErrorText: document.getElementById('uploadErrorText'),
  fileName: document.getElementById('fileName'),
  fileMeta: document.getElementById('fileMeta'),
  changeFileBtn: document.getElementById('changeFileBtn'),
  sheetSelect: document.getElementById('sheetSelect'),
  headerRowInput: document.getElementById('headerRowInput'),
  nameColumnSelect: document.getElementById('nameColumnSelect'),
  skipEmptyToggle: document.getElementById('skipEmptyToggle'),
  generateBtn: document.getElementById('generateBtn'),
  generateBtnLabel: document.getElementById('generateBtnLabel'),
  previewDownloadBtn: document.getElementById('previewDownloadBtn'),
  previewDownloadLabel: document.getElementById('previewDownloadLabel'),
  genCount: document.getElementById('genCount'),
  genSample: document.getElementById('genSample'),
  controlWarning: document.getElementById('controlWarning'),
  previewStack: document.getElementById('previewStack'),
  previewCountTag: document.getElementById('previewCountTag'),
  previewTable: document.querySelector('.preview-table'),
  previewTableHead: document.getElementById('previewTableHead'),
  previewTableBody: document.getElementById('previewTableBody'),
  previewEmpty: document.getElementById('previewEmpty'),
  previewFoot: document.getElementById('previewFoot'),
  paperPreview: document.getElementById('paperPreview'),
  paperRowTag: document.getElementById('paperRowTag'),
  paperDocTitle: document.getElementById('paperDocTitle'),
  paperDocMeta: document.getElementById('paperDocMeta'),
  paperTableBody: document.getElementById('paperTableBody'),
  successCount: document.getElementById('successCount'),
  successZipName: document.getElementById('successZipName'),
  successSheet: document.getElementById('successSheet'),
  successNameColumn: document.getElementById('successNameColumn'),
  successSkipEmpty: document.getElementById('successSkipEmpty'),
  successZipSize: document.getElementById('successZipSize'),
  successFileList: document.getElementById('successFileList'),
  successFileMore: document.getElementById('successFileMore'),
  downloadAgainBtn: document.getElementById('downloadAgainBtn'),
  backToSetupBtn: document.getElementById('backToSetupBtn'),
  resetAnotherBtn: document.getElementById('resetAnotherBtn'),
  toast: document.getElementById('toast'),
};

const state = {
  file: null,
  parse: null,
  selectedSheet: '',
  headerRow: null,
  nameColumn: null,
  skipEmpty: true,
  previewIndex: 0,
  parseSequence: 0,
  refreshing: false,
  busyKind: null,
  lastZip: null,
  toastTimer: null,
  dragDepth: 0,
};

function createElement(tag, className, text) {
  const node = document.createElement(tag);
  if (className) {
    node.className = className;
  }
  if (text !== undefined) {
    node.textContent = text;
  }
  return node;
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes < 0) {
    return '—';
  }
  if (bytes < 1024) {
    return `${bytes} B`;
  }
  if (bytes < 1024 * 1024) {
    const value = bytes / 1024;
    return `${value >= 100 ? value.toFixed(0) : value.toFixed(1)} KB`;
  }
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function setStep(activeStep) {
  for (const step of elements.steps) {
    const stepNumber = Number(step.dataset.step);
    const isActive = stepNumber === activeStep;
    const isComplete = stepNumber < activeStep;
    step.classList.toggle('is-active', isActive);
    step.classList.toggle('is-complete', isComplete);
    if (isActive) {
      step.setAttribute('aria-current', 'step');
    } else {
      step.removeAttribute('aria-current');
    }
  }
}

function showToast(message, tone = 'info') {
  window.clearTimeout(state.toastTimer);
  elements.toast.textContent = message;
  elements.toast.dataset.tone = tone;
  elements.toast.classList.add('is-visible');
  state.toastTimer = window.setTimeout(() => {
    elements.toast.classList.remove('is-visible');
  }, 4600);
}

function showUploadError(message) {
  elements.uploadErrorText.textContent = message;
  elements.uploadError.hidden = false;
}

function clearUploadError() {
  elements.uploadError.hidden = true;
  elements.uploadErrorText.textContent = '';
}

function setDropzoneLoading(isLoading) {
  elements.dropzone.classList.toggle('is-loading', isLoading);
  elements.dropzone.setAttribute('aria-busy', isLoading ? 'true' : 'false');
}

function validateFile(file) {
  if (!file) {
    return '请选择一个 .xlsx 文件。';
  }
  if (/\.xls$/i.test(file.name)) {
    return '暂不支持旧版 .xls 文件，请在 Excel 中另存为 .xlsx 后再试。';
  }
  if (!/\.xlsx$/i.test(file.name)) {
    return '只支持 .xlsx 格式的 Excel 文件。';
  }
  if (file.size === 0) {
    return '这个文件是空的，请重新选择。';
  }
  if (file.size > MAX_FILE_BYTES) {
    return '文件超过 25 MB 上限，请拆分后再试。';
  }
  return null;
}

async function parseErrorResponse(response, fallback) {
  try {
    const data = await response.json();
    if (data?.error?.message) {
      return data.error.message;
    }
  } catch {
    // 响应不是 JSON 时使用兜底文案。
  }
  return `${fallback}（HTTP ${response.status}）`;
}

function buildFormData(file, options = {}) {
  const formData = new FormData();
  formData.append('file', file, file.name);

  if (options.sheetName) {
    formData.append('sheetName', options.sheetName);
  }
  if (options.headerRow !== undefined && options.headerRow !== null) {
    formData.append('headerRow', String(options.headerRow));
  }
  if (options.nameColumn !== undefined && options.nameColumn !== null) {
    formData.append('nameColumn', String(options.nameColumn));
  }
  if (options.skipEmpty !== undefined) {
    formData.append('skipEmpty', options.skipEmpty ? 'true' : 'false');
  }
  if (options.previewRow !== undefined && options.previewRow !== null) {
    formData.append('previewRow', String(options.previewRow));
  }

  return formData;
}

async function requestParse(file, options = {}) {
  const response = await fetch('/api/parse', {
    method: 'POST',
    body: buildFormData(file, options),
  });

  if (!response.ok) {
    throw new Error(await parseErrorResponse(response, '读取表格失败'));
  }

  return response.json();
}

function fileNameFromDisposition(header, fallback) {
  if (!header) {
    return fallback;
  }

  const utf8Match = header.match(/filename\*=UTF-8''([^;]+)/i);
  if (utf8Match) {
    try {
      return decodeURIComponent(utf8Match[1]);
    } catch {
      // 继续尝试普通 filename。
    }
  }

  const plainMatch = header.match(/filename="([^"]+)"/i);
  return plainMatch ? plainMatch[1] : fallback;
}

function triggerDownload(url, fileName) {
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  anchor.rel = 'noopener';
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
}

function clearLastZip() {
  if (state.lastZip?.url) {
    URL.revokeObjectURL(state.lastZip.url);
  }
  state.lastZip = null;
}

function applyParse(payload) {
  state.parse = payload;
  state.selectedSheet = payload.selectedSheet;
  state.headerRow = payload.headerRow;
  state.nameColumn = payload.nameColumn;
  if (state.previewIndex >= payload.previewRows.length) {
    state.previewIndex = 0;
  }
}

function columnDisplayLabel(column, duplicateLabels = new Set()) {
  if (duplicateLabels.has(column.label)) {
    return `${column.label}（第 ${column.index} 列）`;
  }
  return column.label;
}

function syncControlAvailability() {
  const parse = state.parse;
  const busy = state.busyKind !== null;
  const locked = busy || state.refreshing;

  elements.sheetSelect.disabled = locked;
  elements.headerRowInput.disabled = locked;
  elements.nameColumnSelect.disabled = locked || !parse || parse.columns.length === 0;
  elements.skipEmptyToggle.disabled = locked;
  elements.changeFileBtn.disabled = busy;

  const cannotExport =
    !parse || parse.columns.length === 0 || parse.totalRows === 0 || parse.tooManyRows;
  elements.generateBtn.disabled = locked || cannotExport;
  elements.previewDownloadBtn.disabled = locked || !parse || parse.previewRows.length === 0;
}

function setBusy(kind) {
  state.busyKind = kind;
  elements.generateBtn.classList.toggle('is-loading', kind === 'batch');
  elements.previewDownloadBtn.classList.toggle('is-loading', kind === 'preview');
  elements.setupPanel.setAttribute('aria-busy', kind ? 'true' : 'false');

  if (kind === 'batch') {
    elements.generateBtnLabel.textContent = `正在排版 ${state.parse?.totalRows ?? ''} 份文档…`;
  } else {
    elements.generateBtnLabel.textContent = '生成并下载 ZIP';
  }

  if (kind === 'preview') {
    elements.previewDownloadLabel.textContent = '正在生成 Word…';
  } else {
    updatePreviewButtonLabel();
  }

  syncControlAvailability();
}

function setRefreshing(isRefreshing, loadingText = '正在更新预览…') {
  state.refreshing = isRefreshing;
  elements.previewStack.classList.toggle('is-refreshing', isRefreshing);
  elements.previewStack.dataset.loadingText = loadingText;
  elements.previewStack.setAttribute('aria-busy', isRefreshing ? 'true' : 'false');
  syncControlAvailability();
}

function renderFileBar() {
  const parse = state.parse;
  if (!parse) {
    return;
  }

  elements.fileName.textContent = parse.fileName;
  elements.fileName.title = parse.fileName;
  const metaParts = [
    `${parse.sheets.length} 张工作表`,
    `${parse.totalRows} 条有效记录`,
    formatBytes(parse.fileSize),
  ];
  if (parse.blankRowsSkipped > 0) {
    metaParts.push(`${parse.blankRowsSkipped} 个空行已跳过`);
  }
  elements.fileMeta.textContent = metaParts.join(' · ');
}

function renderControls() {
  const parse = state.parse;
  if (!parse) {
    return;
  }

  elements.sheetSelect.replaceChildren();
  for (const sheet of parse.sheets) {
    const option = document.createElement('option');
    const hiddenLabel = sheet.isHidden ? '（隐藏）' : '';
    option.value = sheet.name;
    option.textContent = `${sheet.name}${hiddenLabel} · ${sheet.rowCount} 行`;
    elements.sheetSelect.appendChild(option);
  }
  elements.sheetSelect.value = parse.selectedSheet;

  elements.headerRowInput.value = String(parse.headerRow);

  elements.nameColumnSelect.replaceChildren();
  if (parse.columns.length === 0) {
    const option = document.createElement('option');
    option.value = '';
    option.textContent = '没有可用列';
    elements.nameColumnSelect.appendChild(option);
  } else {
    const labelCounts = new Map();
    for (const column of parse.columns) {
      labelCounts.set(column.label, (labelCounts.get(column.label) || 0) + 1);
    }
    const duplicateLabels = new Set(
      [...labelCounts.entries()].filter(([, count]) => count > 1).map(([label]) => label),
    );

    for (const column of parse.columns) {
      const option = document.createElement('option');
      option.value = String(column.index);
      option.textContent = columnDisplayLabel(column, duplicateLabels);
      elements.nameColumnSelect.appendChild(option);
    }
  }
  if (parse.nameColumn !== null) {
    elements.nameColumnSelect.value = String(parse.nameColumn);
  }

  elements.skipEmptyToggle.checked = state.skipEmpty;
  elements.genCount.textContent = String(parse.totalRows);
  const firstRow = parse.previewRows[0];
  elements.genSample.textContent = firstRow
    ? `文件名示例：${firstRow.fileName}`
    : '表头下方还没有可拆分的记录';
  elements.genSample.title = firstRow ? firstRow.fileName : '';

  let warning = '';
  if (parse.columns.length === 0) {
    warning = '没有识别到可用列，请调整表头所在行或更换工作表。';
  } else if (parse.totalRows === 0) {
    warning = '表头下方没有数据行，请调整表头所在行或更换工作表。';
  } else if (parse.tooManyRows) {
    warning = `当前工作表有 ${parse.totalRows} 条记录，单次最多支持 ${parse.maxRows} 条，请拆分工作表后再试。`;
  }
  elements.controlWarning.textContent = warning;
  elements.controlWarning.hidden = !warning;

  updatePreviewButtonLabel();
}

function updatePreviewButtonLabel() {
  if (state.busyKind === 'preview') {
    elements.previewDownloadLabel.textContent = '正在生成 Word…';
    return;
  }

  const row = state.parse?.previewRows[state.previewIndex];
  elements.previewDownloadLabel.textContent = row
    ? `下载第 ${row.rowNumber} 行这份 Word`
    : '下载当前这份 Word';
}

function renderPreviewTable() {
  const parse = state.parse;
  elements.previewTableHead.replaceChildren();
  elements.previewTableBody.replaceChildren();

  if (!parse || parse.columns.length === 0 || parse.previewRows.length === 0) {
    elements.previewTable.hidden = true;
    elements.previewEmpty.hidden = false;
    elements.previewEmpty.textContent =
      parse && parse.columns.length === 0
        ? '没有识别到可用列，请检查表头所在行。'
        : '表头下方还没有数据行，暂时没有可预览的记录。';
    return;
  }

  elements.previewTable.hidden = false;
  elements.previewEmpty.hidden = true;

  const headRow = document.createElement('tr');
  const nameHead = createElement('th', '', '文件名');
  nameHead.appendChild(createElement('small', '', '点击行预览'));
  nameHead.scope = 'col';
  headRow.appendChild(nameHead);

  const sourceHead = createElement('th', '', '源行');
  sourceHead.scope = 'col';
  headRow.appendChild(sourceHead);

  for (const column of parse.columns) {
    const th = createElement('th', '', column.label);
    th.scope = 'col';
    th.title = column.header
      ? `第 ${column.index} 列 · 表头「${column.header}」`
      : `第 ${column.index} 列`;
    headRow.appendChild(th);
  }
  elements.previewTableHead.appendChild(headRow);

  parse.previewRows.forEach((row, index) => {
    const tr = document.createElement('tr');
    tr.dataset.index = String(index);
    tr.tabIndex = 0;
    const isSelected = index === state.previewIndex;
    tr.classList.toggle('is-selected', isSelected);
    tr.setAttribute('aria-selected', isSelected ? 'true' : 'false');

    const fileCell = createElement('td', '');
    const fileWrap = createElement('div', 'file-cell');
    fileWrap.appendChild(createElement('span', 'doc-badge', 'W'));
    const fileNameSpan = createElement('span', 'file-name', row.fileName);
    fileNameSpan.title = row.fileName;
    fileWrap.appendChild(fileNameSpan);
    fileCell.appendChild(fileWrap);
    fileCell.title = row.fileName;
    tr.appendChild(fileCell);

    const sourceCell = createElement('td', 'source-row', `第 ${row.rowNumber} 行`);
    tr.appendChild(sourceCell);

    parse.columns.forEach((column, columnPosition) => {
      const rawValue = row.values[columnPosition] ?? '';
      const td = createElement('td', rawValue ? '' : 'empty-cell', rawValue || '—');
      td.title = rawValue || '空白';
      tr.appendChild(td);
    });

    elements.previewTableBody.appendChild(tr);
  });
}

function renderPreviewFoot() {
  const parse = state.parse;
  elements.previewFoot.replaceChildren();
  if (!parse || parse.totalRows === 0) {
    return;
  }

  elements.previewFoot.appendChild(createElement('span', '', `共 ${parse.totalRows} 条有效记录`));

  if (parse.blankRowsSkipped > 0) {
    elements.previewFoot.appendChild(createElement('span', 'foot-dot'));
    elements.previewFoot.appendChild(
      createElement('span', '', `已自动跳过 ${parse.blankRowsSkipped} 个空行`),
    );
  }

  const hiddenCount = parse.totalRows - parse.previewRows.length;
  elements.previewFoot.appendChild(createElement('span', 'foot-dot'));
  elements.previewFoot.appendChild(
    createElement(
      'span',
      '',
      hiddenCount > 0 ? `其余 ${hiddenCount} 条将在导出时一并生成` : '全部记录已展示',
    ),
  );
}

function toDocumentTitle(rawValue, rowNumber, maxLength = 120) {
  const compact = String(rawValue || '').replace(/\s+/g, ' ').trim();
  if (!compact) {
    return `记录 ${rowNumber}`;
  }
  const characters = Array.from(compact);
  return characters.length > maxLength
    ? `${characters.slice(0, maxLength).join('')}…`
    : compact;
}

function renderPaperPreview() {
  const parse = state.parse;
  const row = parse?.previewRows[state.previewIndex];

  elements.paperPreview.scrollTop = 0;
  elements.paperTableBody.replaceChildren();

  if (!parse || !row) {
    elements.paperRowTag.textContent = '暂无记录';
    elements.paperDocTitle.textContent = '等待数据';
    elements.paperDocMeta.textContent = '';
    const tr = document.createElement('tr');
    tr.appendChild(createElement('th', '', '说明'));
    tr.appendChild(createElement('td', 'is-empty', '表头下方没有可预览的记录。'));
    elements.paperTableBody.appendChild(tr);
    return;
  }

  const nameColumnPosition = parse.columns.findIndex(
    (column) => column.index === parse.nameColumn,
  );
  const rawName = nameColumnPosition >= 0 ? row.values[nameColumnPosition] : '';
  const title = toDocumentTitle(rawName, row.rowNumber);

  elements.paperRowTag.textContent = `第 ${row.rowNumber} 行`;
  elements.paperDocTitle.textContent = title;
  elements.paperDocMeta.textContent = [
    `来源：${parse.fileName}`,
    parse.selectedSheet,
    `第 ${row.rowNumber} 行`,
  ].join('  ·  ');

  let fields = parse.columns.map((column, position) => ({
    label: column.label,
    value: row.values[position] || '',
  }));

  if (state.skipEmpty) {
    fields = fields.filter((field) => field.value.trim() !== '');
  }

  if (fields.length === 0) {
    fields.push({ label: '说明', value: '—' });
  }

  for (const field of fields) {
    const tr = document.createElement('tr');
    const th = createElement('th', '', field.label);
    th.scope = 'row';
    const value = field.value || '—';
    const td = createElement('td', field.value ? '' : 'is-empty', value);
    tr.appendChild(th);
    tr.appendChild(td);
    elements.paperTableBody.appendChild(tr);
  }
}

function renderPreview() {
  const parse = state.parse;
  if (!parse) {
    return;
  }

  elements.previewCountTag.textContent = `共 ${parse.totalRows} 条`;
  renderPreviewTable();
  renderPreviewFoot();
  renderPaperPreview();
}

function renderSetup() {
  renderFileBar();
  renderControls();
  renderPreview();
  syncControlAvailability();
  updateDocumentTitle();
}

function updateDocumentTitle() {
  if (state.parse) {
    document.title = `${state.parse.sourceBaseName}｜拆成单`;
    return;
  }
  document.title = '拆成单｜Excel 按行拆成 Word';
}

function showUploadView() {
  elements.uploadPanel.hidden = false;
  elements.setupPanel.hidden = true;
  elements.successPanel.hidden = true;
  setStep(1);
  updateDocumentTitle();
}

function showSetupView({ scroll = true } = {}) {
  elements.uploadPanel.hidden = true;
  elements.setupPanel.hidden = false;
  elements.successPanel.hidden = true;
  setStep(2);
  renderSetup();
  if (scroll) {
    requestAnimationFrame(() => {
      elements.setupPanel.scrollIntoView({ behavior: 'smooth', block: 'start' });
    });
  }
}

function showSuccessView() {
  const zip = state.lastZip;
  const parse = state.parse;
  if (!zip || !parse) {
    return;
  }

  elements.successCount.textContent = String(zip.count);
  elements.successZipName.textContent = zip.name;
  elements.successSheet.textContent = zip.sheet;
  elements.successNameColumn.textContent = zip.nameColumnLabel;
  elements.successSkipEmpty.textContent = zip.skipEmpty ? '已跳过' : '保留为 —';
  elements.successZipSize.textContent = formatBytes(zip.size);

  elements.successFileList.replaceChildren();
  const shownRows = parse.previewRows.slice(0, 8);
  for (const row of shownRows) {
    const chip = createElement('span', 'file-chip');
    chip.appendChild(createElement('span', 'doc-badge', 'W'));
    const label = createElement('span', '', row.fileName);
    label.title = row.fileName;
    chip.appendChild(label);
    elements.successFileList.appendChild(chip);
  }

  const remaining = zip.count - shownRows.length;
  elements.successFileMore.hidden = remaining <= 0;
  elements.successFileMore.textContent =
    remaining > 0 ? `其余 ${remaining} 份已一并打包在 ZIP 中。` : '';

  elements.uploadPanel.hidden = true;
  elements.setupPanel.hidden = true;
  elements.successPanel.hidden = false;
  setStep(3);
  document.title = `已生成 ${zip.count} 份 Word｜拆成单`;

  requestAnimationFrame(() => {
    elements.successPanel.scrollIntoView({ behavior: 'smooth', block: 'start' });
  });
}

function selectedNameColumnLabel() {
  const parse = state.parse;
  const column = parse?.columns.find((item) => item.index === parse.nameColumn);
  return column ? column.label : '—';
}

async function handleFileSelected(file, { fromSetup = false } = {}) {
  if (state.busyKind) {
    return;
  }

  const validationMessage = validateFile(file);
  if (validationMessage) {
    if (fromSetup) {
      showToast(validationMessage, 'error');
    } else {
      setDropzoneLoading(false);
      showUploadError(validationMessage);
      showUploadView();
    }
    return;
  }

  if (fromSetup) {
    if (state.refreshing) {
      return;
    }
    setRefreshing(true, '正在读取新表格…');
  } else {
    clearUploadError();
    setDropzoneLoading(true);
  }

  try {
    const payload = await requestParse(file, {});
    const keepSkipSetting = fromSetup ? state.skipEmpty : true;
    clearLastZip();
    state.file = file;
    state.skipEmpty = keepSkipSetting;
    state.previewIndex = 0;
    applyParse(payload);
    setDropzoneLoading(false);
    setRefreshing(false);
    showSetupView({ scroll: true });
  } catch (error) {
    setDropzoneLoading(false);
    setRefreshing(false);
    if (fromSetup) {
      showToast(error.message || '读取表格失败，请重试。', 'error');
    } else {
      state.file = null;
      state.parse = null;
      showUploadError(error.message || '读取表格失败，请重试。');
      showUploadView();
    }
  }
}

async function refreshParse({ sheetName, headerRow, nameColumn }) {
  if (!state.file || state.busyKind || state.refreshing) {
    return;
  }

  const snapshot = {
    parse: state.parse,
    selectedSheet: state.selectedSheet,
    headerRow: state.headerRow,
    nameColumn: state.nameColumn,
    previewIndex: state.previewIndex,
  };
  const sequence = ++state.parseSequence;
  setRefreshing(true, '正在更新预览…');

  try {
    const payload = await requestParse(state.file, { sheetName, headerRow, nameColumn });
    if (sequence !== state.parseSequence) {
      return;
    }
    state.previewIndex = 0;
    applyParse(payload);
    renderSetup();
  } catch (error) {
    if (sequence !== state.parseSequence) {
      return;
    }
    state.parse = snapshot.parse;
    state.selectedSheet = snapshot.selectedSheet;
    state.headerRow = snapshot.headerRow;
    state.nameColumn = snapshot.nameColumn;
    state.previewIndex = snapshot.previewIndex;
    renderSetup();
    showToast(error.message || '更新预览失败，请重试。', 'error');
  } finally {
    if (sequence === state.parseSequence) {
      setRefreshing(false);
    }
  }
}

function selectPreviewRow(index, { focus = false } = {}) {
  const previewRows = state.parse?.previewRows || [];
  if (index < 0 || index >= previewRows.length) {
    return;
  }

  state.previewIndex = index;
  for (const rowElement of elements.previewTableBody.querySelectorAll('tr[data-index]')) {
    const isSelected = Number(rowElement.dataset.index) === index;
    rowElement.classList.toggle('is-selected', isSelected);
    rowElement.setAttribute('aria-selected', isSelected ? 'true' : 'false');
    if (isSelected && focus) {
      rowElement.focus();
    }
  }

  renderPaperPreview();
  updatePreviewButtonLabel();
}

async function generateBatch() {
  if (state.busyKind || state.refreshing || !state.file || !state.parse) {
    return;
  }

  const parse = state.parse;
  if (!parse.columns.length || parse.totalRows === 0 || parse.tooManyRows) {
    return;
  }

  setBusy('batch');

  try {
    const formData = buildFormData(state.file, {
      sheetName: state.selectedSheet,
      headerRow: state.headerRow,
      nameColumn: state.nameColumn,
      skipEmpty: state.skipEmpty,
    });
    const response = await fetch('/api/generate', {
      method: 'POST',
      body: formData,
    });

    if (!response.ok) {
      throw new Error(await parseErrorResponse(response, '生成 Word 失败'));
    }

    const blob = await response.blob();
    const fallbackName = `${parse.sourceBaseName}-Word.zip`;
    const zipName = fileNameFromDisposition(
      response.headers.get('Content-Disposition'),
      fallbackName,
    );

    clearLastZip();
    const url = URL.createObjectURL(blob);
    state.lastZip = {
      url,
      name: zipName,
      size: blob.size,
      count: parse.totalRows,
      sheet: parse.selectedSheet,
      nameColumnLabel: selectedNameColumnLabel(),
      skipEmpty: state.skipEmpty,
    };

    triggerDownload(url, zipName);
    showSuccessView();
  } catch (error) {
    showToast(error.message || '生成失败，请重试。', 'error');
  } finally {
    setBusy(null);
  }
}

async function downloadCurrentPreview() {
  if (state.busyKind || state.refreshing || !state.file || !state.parse) {
    return;
  }

  const previewRow = state.parse.previewRows[state.previewIndex];
  if (!previewRow) {
    return;
  }

  setBusy('preview');

  try {
    const formData = buildFormData(state.file, {
      sheetName: state.selectedSheet,
      headerRow: state.headerRow,
      nameColumn: state.nameColumn,
      skipEmpty: state.skipEmpty,
      previewRow: state.previewIndex,
    });
    const response = await fetch('/api/generate', {
      method: 'POST',
      body: formData,
    });

    if (!response.ok) {
      throw new Error(await parseErrorResponse(response, '生成 Word 失败'));
    }

    const blob = await response.blob();
    const fallbackName = previewRow.fileName || '记录.docx';
    const documentName = fileNameFromDisposition(
      response.headers.get('Content-Disposition'),
      fallbackName,
    );
    const url = URL.createObjectURL(blob);
    triggerDownload(url, documentName);
    window.setTimeout(() => URL.revokeObjectURL(url), 30000);
    showToast(`已下载：${documentName}`);
  } catch (error) {
    showToast(error.message || '生成 Word 失败，请重试。', 'error');
  } finally {
    setBusy(null);
  }
}

function resetToUpload() {
  if (state.busyKind) {
    return;
  }

  clearLastZip();
  state.parseSequence += 1;
  state.file = null;
  state.parse = null;
  state.selectedSheet = '';
  state.headerRow = null;
  state.nameColumn = null;
  state.previewIndex = 0;
  state.skipEmpty = true;
  state.refreshing = false;
  setDropzoneLoading(false);
  setRefreshing(false);
  clearUploadError();
  elements.fileInput.value = '';
  elements.fileName.textContent = '';
  elements.fileMeta.textContent = '';
  elements.previewTableHead.replaceChildren();
  elements.previewTableBody.replaceChildren();
  elements.paperTableBody.replaceChildren();
  elements.paperDocTitle.textContent = '记录标题';
  elements.paperDocMeta.textContent = '';
  elements.previewFoot.replaceChildren();
  elements.controlWarning.hidden = true;
  showUploadView();
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

function bindEvents() {
  elements.dropzone.addEventListener('click', () => {
    if (!elements.dropzone.classList.contains('is-loading')) {
      elements.fileInput.click();
    }
  });

  elements.dropzone.addEventListener('keydown', (event) => {
    if (event.key === 'Enter' || event.key === ' ') {
      event.preventDefault();
      if (!elements.dropzone.classList.contains('is-loading')) {
        elements.fileInput.click();
      }
    }
  });

  elements.fileInput.addEventListener('change', () => {
    const [file] = elements.fileInput.files;
    elements.fileInput.value = '';
    if (file) {
      handleFileSelected(file, { fromSetup: !elements.setupPanel.hidden });
    }
  });

  elements.changeFileBtn.addEventListener('click', () => {
    if (!state.busyKind) {
      elements.fileInput.click();
    }
  });

  elements.dropzone.addEventListener('dragenter', (event) => {
    event.preventDefault();
    event.stopPropagation();
    state.dragDepth += 1;
    elements.dropzone.classList.add('is-dragging');
  });

  elements.dropzone.addEventListener('dragover', (event) => {
    event.preventDefault();
    event.stopPropagation();
    if (event.dataTransfer) {
      event.dataTransfer.dropEffect = 'copy';
    }
  });

  elements.dropzone.addEventListener('dragleave', (event) => {
    event.preventDefault();
    event.stopPropagation();
    state.dragDepth = Math.max(0, state.dragDepth - 1);
    if (state.dragDepth === 0) {
      elements.dropzone.classList.remove('is-dragging');
    }
  });

  elements.dropzone.addEventListener('drop', (event) => {
    event.preventDefault();
    event.stopPropagation();
    state.dragDepth = 0;
    elements.dropzone.classList.remove('is-dragging');
    const [file] = event.dataTransfer?.files || [];
    if (file) {
      handleFileSelected(file, { fromSetup: false });
    }
  });

  window.addEventListener('dragover', (event) => {
    if (event.dataTransfer?.types?.includes('Files')) {
      event.preventDefault();
    }
  });

  window.addEventListener('drop', (event) => {
    event.preventDefault();
    if (!elements.uploadPanel.hidden) {
      const [file] = event.dataTransfer?.files || [];
      if (file) {
        handleFileSelected(file, { fromSetup: false });
      }
    }
  });

  elements.sheetSelect.addEventListener('change', () => {
    refreshParse({ sheetName: elements.sheetSelect.value });
  });

  elements.headerRowInput.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
      event.preventDefault();
      elements.headerRowInput.blur();
    }
  });

  elements.headerRowInput.addEventListener('change', () => {
    const value = Number(elements.headerRowInput.value);
    if (!Number.isInteger(value) || value < 1) {
      elements.headerRowInput.value = String(state.headerRow);
      showToast('表头行需要是大于等于 1 的整数。', 'error');
      return;
    }

    if (value === state.headerRow) {
      return;
    }

    refreshParse({
      sheetName: state.selectedSheet,
      headerRow: value,
      nameColumn: state.nameColumn,
    });
  });

  elements.nameColumnSelect.addEventListener('change', () => {
    const value = Number(elements.nameColumnSelect.value);
    if (!Number.isInteger(value) || value === state.nameColumn) {
      return;
    }

    refreshParse({
      sheetName: state.selectedSheet,
      headerRow: state.headerRow,
      nameColumn: value,
    });
  });

  elements.skipEmptyToggle.addEventListener('change', () => {
    state.skipEmpty = elements.skipEmptyToggle.checked;
    renderPaperPreview();
  });

  elements.previewTableBody.addEventListener('click', (event) => {
    const rowElement = event.target.closest('tr[data-index]');
    if (rowElement) {
      selectPreviewRow(Number(rowElement.dataset.index));
    }
  });

  elements.previewTableBody.addEventListener('keydown', (event) => {
    if (event.key !== 'Enter' && event.key !== ' ') {
      return;
    }
    const rowElement = event.target.closest('tr[data-index]');
    if (!rowElement) {
      return;
    }
    event.preventDefault();
    selectPreviewRow(Number(rowElement.dataset.index), { focus: true });
  });

  elements.generateBtn.addEventListener('click', generateBatch);
  elements.previewDownloadBtn.addEventListener('click', downloadCurrentPreview);

  elements.downloadAgainBtn.addEventListener('click', () => {
    if (!state.lastZip?.url) {
      return;
    }
    triggerDownload(state.lastZip.url, state.lastZip.name);
    showToast('已再次开始下载压缩包。');
  });

  elements.backToSetupBtn.addEventListener('click', () => {
    if (state.busyKind) {
      return;
    }
    showSetupView({ scroll: true });
  });

  elements.resetAnotherBtn.addEventListener('click', resetToUpload);

  window.addEventListener('pagehide', clearLastZip);
}

bindEvents();
showUploadView();

