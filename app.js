/* ==========================================================================
   University GPA Calculator & Excel Auto-Parser
   ========================================================================== */

const GRADE_POINTS = {
  'A+': 4.0,
  'A': 4.0,
  'A-': 3.7,
  'B+': 3.3,
  'B': 3.0,
  'B-': 2.7,
  'C+': 2.3,
  'C': 2.0,
  'C-': 1.7,
  'D+': 1.3,
  'D': 1.0,
  'E': 0.0
};

const GRADE_LIST = Object.keys(GRADE_POINTS);
const LEVELS = ['1000L', '2000L', '3000L', '4000L'];
const DEFAULT_WEIGHTS = { '1000L': 20, '2000L': 20, '3000L': 30, '4000L': 30 };

const STORAGE_KEYS = {
  courses: 'gpa_calc_courses_v1',
  weights: 'gpa_calc_weights_v1',
  major: 'gpa_calc_selected_major_v1'
};

const SAMPLE_COURSES = [
  { id: createId(), level: '1000L', code: 'CHE1013', credits: 3, grade: 'A' },
  { id: createId(), level: '2000L', code: 'BIO2013', credits: 3, grade: 'A-' },
  { id: createId(), level: '3000L', code: 'CHE3024', credits: 4, grade: 'A+' },
  { id: createId(), level: '4000L', code: 'CHE4013', credits: 3, grade: 'B+' }
];

// Application State
let state = {
  courses: [],
  weights: { ...DEFAULT_WEIGHTS },
  selectedMajor: 'CHE',
  activeFilter: 'all',
  doughnutScope: 'upper',
  workbook: null,
  sheetName: '',
  headerRowIndex: 0,
  colMap: { level: -1, code: -1, credits: -1, grade: -1 },
  rawRows: []
};

let levelBarChart = null;
let gradeDoughnutChart = null;

// DOM Elements
const els = {
  dropzone: document.getElementById('dropzone'),
  fileInput: document.getElementById('fileInput'),
  uploadStatus: document.getElementById('uploadStatus'),
  mappingBar: document.getElementById('mappingBar'),
  mappingSummaryMeta: document.getElementById('mappingSummaryMeta'),
  sheetSelect: document.getElementById('sheetSelect'),
  headerRowInput: document.getElementById('headerRowInput'),
  mapLevelSelect: document.getElementById('mapLevelSelect'),
  mapCodeSelect: document.getElementById('mapCodeSelect'),
  mapCreditsSelect: document.getElementById('mapCreditsSelect'),
  mapGradeSelect: document.getElementById('mapGradeSelect'),
  applyMappingBtn: document.getElementById('applyMappingBtn'),

  weightsSummaryMeta: document.getElementById('weightsSummaryMeta'),
  weight1000: document.getElementById('weight1000'),
  weight2000: document.getElementById('weight2000'),
  weight3000: document.getElementById('weight3000'),
  weight4000: document.getElementById('weight4000'),
  weightTotalBadge: document.getElementById('weightTotalBadge'),
  resetWeightsBtn: document.getElementById('resetWeightsBtn'),

  kpiWeightedGpa: document.getElementById('kpiWeightedGpa'),
  kpiWeightedSub: document.getElementById('kpiWeightedSub'),
  kpiCumulativeGpa: document.getElementById('kpiCumulativeGpa'),
  kpiTotalCredits: document.getElementById('kpiTotalCredits'),
  majorSelect: document.getElementById('majorSelect'),
  kpiMajorGpa: document.getElementById('kpiMajorGpa'),
  kpiMajorSub: document.getElementById('kpiMajorSub'),
  kpiUpperGpa: document.getElementById('kpiUpperGpa'),
  kpiUpperSub: document.getElementById('kpiUpperSub'),

  doughnutScopeSelect: document.getElementById('doughnutScopeSelect'),
  breakdownBody: document.getElementById('breakdownBody'),
  coursesBody: document.getElementById('coursesBody'),
  coursesCountText: document.getElementById('coursesCountText'),
  emptyCoursesState: document.getElementById('emptyCoursesState'),
  filterTablist: document.getElementById('filterTablist'),
  majorFilterTab: document.getElementById('majorFilterTab'),

  addCourseBtn: document.getElementById('addCourseBtn'),
  exportCsvBtn: document.getElementById('exportCsvBtn'),
  resetBtn: document.getElementById('resetBtn'),

  openBulkPasteBtn: document.getElementById('openBulkPasteBtn'),
  bulkPasteDialog: document.getElementById('bulkPasteDialog'),
  closeBulkPasteBtn: document.getElementById('closeBulkPasteBtn'),
  cancelBulkPasteBtn: document.getElementById('cancelBulkPasteBtn'),
  importBulkPasteBtn: document.getElementById('importBulkPasteBtn'),
  bulkPasteTextarea: document.getElementById('bulkPasteTextarea'),
  bulkReplaceCheckbox: document.getElementById('bulkReplaceCheckbox'),
  bulkPasteFeedback: document.getElementById('bulkPasteFeedback')
};

function createId() {
  return 'c_' + Math.random().toString(36).slice(2, 10) + Date.now().toString(36).slice(-4);
}

/* ==========================================================================
   Persistence
   ========================================================================== */
function loadState() {
  try {
    const savedCourses = localStorage.getItem(STORAGE_KEYS.courses);
    if (savedCourses !== null) {
      const parsed = JSON.parse(savedCourses);
      if (Array.isArray(parsed)) {
        state.courses = parsed.map(normalizeCourseObject).filter(Boolean);
      }
    } else {
      state.courses = SAMPLE_COURSES.map(c => ({ ...c, id: createId() }));
    }

    const savedWeights = localStorage.getItem(STORAGE_KEYS.weights);
    if (savedWeights) {
      const w = JSON.parse(savedWeights);
      LEVELS.forEach(lvl => {
        if (typeof w[lvl] === 'number' && !Number.isNaN(w[lvl])) {
          state.weights[lvl] = w[lvl];
        }
      });
    }

    const savedMajor = localStorage.getItem(STORAGE_KEYS.major);
    if (savedMajor) {
      state.selectedMajor = savedMajor;
    }
  } catch {
    state.courses = SAMPLE_COURSES.map(c => ({ ...c, id: createId() }));
  }
}

function saveState() {
  try {
    localStorage.setItem(STORAGE_KEYS.courses, JSON.stringify(state.courses));
    localStorage.setItem(STORAGE_KEYS.weights, JSON.stringify(state.weights));
    localStorage.setItem(STORAGE_KEYS.major, state.selectedMajor);
  } catch {
    // Ignore storage quota errors
  }
}

function normalizeCourseObject(c) {
  if (!c || typeof c !== 'object') return null;
  const grade = normalizeGrade(c.grade);
  if (!grade) return null;
  const code = String(c.code || '').trim().toUpperCase();
  const level = normalizeLevel(c.level, code) || '1000L';
  const credits = parseCredits(c.credits, code);
  return {
    id: c.id || createId(),
    level,
    code,
    credits,
    grade
  };
}

/* ==========================================================================
   Normalization & Inference Helpers
   ========================================================================== */
function normalizeGrade(raw) {
  if (raw === null || raw === undefined) return null;
  const cleaned = String(raw).trim().toUpperCase().replace(/\s+/g, '');
  return Object.prototype.hasOwnProperty.call(GRADE_POINTS, cleaned) ? cleaned : null;
}

function normalizeLevel(rawLevel, courseCode = '') {
  if (rawLevel !== null && rawLevel !== undefined && String(rawLevel).trim() !== '') {
    const s = String(rawLevel).trim().toUpperCase();
    const match = s.match(/([1-4])/);
    if (match) {
      return `${match[1]}000L`;
    }
  }
  // Infer from first digit of Course Code (e.g. CHE1013 -> 1000L, BIO 201 -> 2000L)
  const codeMatch = String(courseCode).trim().match(/[A-Z]*\s*([1-4])\d{2,3}/i);
  if (codeMatch) {
    return `${codeMatch[1]}000L`;
  }
  return null;
}

function parseCredits(rawCredits, courseCode = '') {
  if (rawCredits !== null && rawCredits !== undefined && String(rawCredits).trim() !== '') {
    const num = parseFloat(String(rawCredits).replace(/[^\d.]/g, ''));
    if (!Number.isNaN(num) && num > 0 && num <= 30) {
      return num;
    }
  }
  // Infer from last digit of standard 4-digit codes like CHE1013 -> 3
  const fourDigitMatch = String(courseCode).trim().match(/(\d{4})\b/);
  if (fourDigitMatch) {
    const lastDigit = parseInt(fourDigitMatch[1][3], 10);
    if (lastDigit >= 1 && lastDigit <= 9) {
      return lastDigit;
    }
  }
  return 3;
}

function isValidCourseCode(raw) {
  if (raw === null || raw === undefined) return false;
  const s = String(raw).trim().toUpperCase();
  if (!s || s.length < 2 || s.length > 20) return false;
  // Must start with letters and contain at least one digit (e.g., CHE1013, BIO 201, CS101)
  // Rejects summary words like "TOTAL", "GPA", "AVERAGE", or pure numbers
  if (/^(TOTAL|OVERALL|AVERAGE|MEAN|GPA|CGPA|SUMMARY|WEIGHT|GRADE|LEVEL)\b/i.test(s)) {
    return false;
  }
  return /^[A-Z]{2,8}[\s\-_]?\d{3,4}[A-Z]?$/.test(s);
}

function extractSubjectPrefix(code) {
  const match = String(code || '').trim().toUpperCase().match(/^([A-Z]+)/);
  return match ? match[1] : '';
}

/* ==========================================================================
   Calculations
   ========================================================================== */
function computeStats(coursesList) {
  let totalCredits = 0;
  let totalQualityPoints = 0;
  let aPlusACredits = 0;
  let aMinusCredits = 0;
  let bPlusBCredits = 0;
  let bMinusBelowCredits = 0;

  for (const c of coursesList) {
    const cr = Number(c.credits) || 0;
    const gp = GRADE_POINTS[c.grade] ?? 0;
    totalCredits += cr;
    totalQualityPoints += cr * gp;

    if (c.grade === 'A+' || c.grade === 'A') {
      aPlusACredits += cr;
    } else if (c.grade === 'A-') {
      aMinusCredits += cr;
    } else if (c.grade === 'B+' || c.grade === 'B') {
      bPlusBCredits += cr;
    } else {
      bMinusBelowCredits += cr;
    }
  }

  const gpa = totalCredits > 0 ? totalQualityPoints / totalCredits : 0;
  const aPct = totalCredits > 0 ? (aPlusACredits / totalCredits) * 100 : 0;

  return {
    count: coursesList.length,
    credits: totalCredits,
    qualityPoints: totalQualityPoints,
    gpa,
    aPlusACredits,
    aPct,
    distribution: [aPlusACredits, aMinusCredits, bPlusBCredits, bMinusBelowCredits]
  };
}

function getAllSubjectPrefixes() {
  const creditByPrefix = new Map();
  for (const c of state.courses) {
    const prefix = extractSubjectPrefix(c.code);
    if (!prefix) continue;
    creditByPrefix.set(prefix, (creditByPrefix.get(prefix) || 0) + (Number(c.credits) || 0));
  }
  return Array.from(creditByPrefix.entries()).sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]));
}

function resolveDefaultMajor(prefixesWithCredits) {
  if (prefixesWithCredits.length === 0) return 'CHE';
  const prefixes = prefixesWithCredits.map(([p]) => p);
  if (prefixes.includes(state.selectedMajor)) {
    return state.selectedMajor;
  }
  if (prefixes.includes('CHE')) {
    return 'CHE';
  }
  return prefixes[0];
}

function getFilteredCourses(filterKey) {
  switch (filterKey) {
    case 'major':
      return state.courses.filter(c => extractSubjectPrefix(c.code) === state.selectedMajor);
    case 'lower':
      return state.courses.filter(c => c.level === '1000L' || c.level === '2000L');
    case 'upper':
      return state.courses.filter(c => c.level === '3000L' || c.level === '4000L');
    case '1000L':
    case '2000L':
    case '3000L':
    case '4000L':
      return state.courses.filter(c => c.level === filterKey);
    case 'all':
    default:
      return state.courses;
  }
}

/* ==========================================================================
   Universal Excel (.xlsx / .xls / .csv) Auto-Parser
   ========================================================================== */
const HEADER_PATTERNS = {
  level: /^(level|year|semester|yr|lvl)$/i,
  code: /^(course\s*code|code|course|subject|module|course\s*id|course\s*no\.?)$/i,
  credits: /^(credits?|units?|weight|credit\s*hours?|hrs?|ch)$/i,
  grade: /^(grade|letter\s*grade|result|final\s*grade|grd)$/i
};

function detectHeaderAndColumns(rows) {
  let bestRowIdx = -1;
  let bestScore = 0;
  let bestMap = { level: -1, code: -1, credits: -1, grade: -1 };

  const scanLimit = Math.min(rows.length, 30);
  for (let r = 0; r < scanLimit; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;

    const map = { level: -1, code: -1, credits: -1, grade: -1 };
    let score = 0;

    row.forEach((cell, cIdx) => {
      const val = String(cell ?? '').trim();
      if (!val || val.length > 40) return;

      if (map.code === -1 && HEADER_PATTERNS.code.test(val)) {
        map.code = cIdx;
        score += 3;
      } else if (map.grade === -1 && HEADER_PATTERNS.grade.test(val)) {
        map.grade = cIdx;
        score += 3;
      } else if (map.credits === -1 && HEADER_PATTERNS.credits.test(val)) {
        map.credits = cIdx;
        score += 2;
      } else if (map.level === -1 && HEADER_PATTERNS.level.test(val)) {
        map.level = cIdx;
        score += 2;
      }
    });

    if (map.code !== -1 && map.grade !== -1 && score > bestScore) {
      bestScore = score;
      bestRowIdx = r;
      bestMap = map;
    }
  }

  // Fallback if no explicit header row found: infer columns from row content
  if (bestRowIdx === -1) {
    bestMap = inferColumnsFromData(rows);
    bestRowIdx = 0;
  }

  return { headerRowIndex: bestRowIdx, colMap: bestMap };
}

function inferColumnsFromData(rows) {
  const colCounts = {};
  rows.slice(0, 50).forEach(row => {
    if (!Array.isArray(row)) return;
    row.forEach((cell, idx) => {
      if (!colCounts[idx]) colCounts[idx] = { code: 0, grade: 0, level: 0, credits: 0 };
      const str = String(cell ?? '').trim();
      if (!str) return;
      if (isValidCourseCode(str)) colCounts[idx].code++;
      if (normalizeGrade(str)) colCounts[idx].grade++;
      if (/^(1000|2000|3000|4000)L?$/i.test(str)) colCounts[idx].level++;
      if (/^[1-9](\.\d+)?$/.test(str)) colCounts[idx].credits++;
    });
  });

  const pickBest = (key, exclude = []) => {
    let bestIdx = -1;
    let maxCount = 0;
    for (const [idxStr, counts] of Object.entries(colCounts)) {
      const idx = Number(idxStr);
      if (exclude.includes(idx)) continue;
      if (counts[key] > maxCount) {
        maxCount = counts[key];
        bestIdx = idx;
      }
    }
    return maxCount > 0 ? bestIdx : -1;
  };

  const code = pickBest('code');
  const grade = pickBest('grade', [code]);
  const level = pickBest('level', [code, grade]);
  const credits = pickBest('credits', [code, grade, level]);
  return { level, code, credits, grade };
}

function extractCoursesFromRows(rows, startRowIdx, colMap) {
  if (colMap.code === -1 || colMap.grade === -1) return [];
  const imported = [];

  for (let r = startRowIdx; r < rows.length; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;

    const rawCode = row[colMap.code];
    const rawGrade = row[colMap.grade];

    if (!isValidCourseCode(rawCode)) continue;
    const grade = normalizeGrade(rawGrade);
    if (!grade) continue;

    const code = String(rawCode).trim().toUpperCase().replace(/\s+/g, '');
    const rawLevel = colMap.level >= 0 ? row[colMap.level] : '';
    const rawCredits = colMap.credits >= 0 ? row[colMap.credits] : '';

    const level = normalizeLevel(rawLevel, code) || '1000L';
    const credits = parseCredits(rawCredits, code);

    imported.push({
      id: createId(),
      level,
      code,
      credits,
      grade
    });
  }

  return imported;
}

function handleWorkbook(workbook, fileName) {
  if (!workbook || !workbook.SheetNames || workbook.SheetNames.length === 0) {
    showUploadStatus('Could not find any worksheets in the uploaded file.', true);
    return;
  }

  state.workbook = workbook;
  const candidates = workbook.SheetNames.map(name => {
    const sheet = workbook.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const detected = detectHeaderAndColumns(rows);
    const dataStart = detected.headerRowIndex >= 0 ? detected.headerRowIndex + 1 : 0;
    const courses = extractCoursesFromRows(rows, dataStart, detected.colMap);
    return { name, rows, detected, courses };
  });

  // Prioritize sheets named "Overall GPA", "Overall", "Courses", or most valid course rows
  const priorityNames = ['overall gpa', 'overall', 'courses'];
  let chosen = null;

  for (const pName of priorityNames) {
    const match = candidates.find(c => c.name.trim().toLowerCase() === pName && c.courses.length > 0);
    if (match) {
      chosen = match;
      break;
    }
  }

  if (!chosen) {
    chosen = candidates.slice().sort((a, b) => b.courses.length - a.courses.length)[0];
  }

  applySheetSelection(chosen.name, chosen.rows, chosen.detected, chosen.courses, fileName);
}

function applySheetSelection(sheetName, rows, detected, courses, fileName = '') {
  state.sheetName = sheetName;
  state.rawRows = rows;
  state.headerRowIndex = detected.headerRowIndex;
  state.colMap = { ...detected.colMap };

  populateMappingControls();
  els.mappingBar.hidden = false;

  if (courses.length === 0) {
    showUploadStatus(`Loaded "${sheetName}", but found 0 valid course rows. Adjust the Sheet & Column Mapping below if needed.`, true);
  } else {
    state.courses = courses;
    // Auto-select CHE if present, else highest-credit prefix
    state.selectedMajor = resolveDefaultMajor(getAllSubjectPrefixes());
    saveState();
    renderAll();
    const prefixText = fileName ? `${fileName} &rarr; ` : '';
    showUploadStatus(`Imported ${courses.length} course${courses.length === 1 ? '' : 's'} from ${prefixText}"${sheetName}".`, false);
  }
}

function populateMappingControls() {
  if (!state.workbook) return;

  els.sheetSelect.innerHTML = '';
  state.workbook.SheetNames.forEach(name => {
    const opt = document.createElement('option');
    opt.value = name;
    opt.textContent = name;
    if (name === state.sheetName) opt.selected = true;
    els.sheetSelect.appendChild(opt);
  });

  els.headerRowInput.value = String(state.headerRowIndex + 1);

  const headerRow = state.rawRows[state.headerRowIndex] || [];
  const maxCols = Math.max(headerRow.length, 10);

  const fillColSelect = (selectEl, selectedIdx, allowNone) => {
    selectEl.innerHTML = '';
    if (allowNone) {
      const noneOpt = document.createElement('option');
      noneOpt.value = '-1';
      noneOpt.textContent = 'Auto / Infer';
      if (selectedIdx === -1) noneOpt.selected = true;
      selectEl.appendChild(noneOpt);
    }
    for (let i = 0; i < maxCols; i++) {
      const colLetter = XLSX.utils.encode_col(i);
      const headerLabel = String(headerRow[i] ?? '').trim();
      const opt = document.createElement('option');
      opt.value = String(i);
      opt.textContent = headerLabel ? `Col ${colLetter}: ${headerLabel}` : `Col ${colLetter}`;
      if (i === selectedIdx) opt.selected = true;
      selectEl.appendChild(opt);
    }
  };

  fillColSelect(els.mapLevelSelect, state.colMap.level, true);
  fillColSelect(els.mapCodeSelect, state.colMap.code, false);
  fillColSelect(els.mapCreditsSelect, state.colMap.credits, true);
  fillColSelect(els.mapGradeSelect, state.colMap.grade, false);

  els.mappingSummaryMeta.textContent = `Sheet: ${state.sheetName}`;
}

function showUploadStatus(htmlMsg, isError) {
  els.uploadStatus.innerHTML = htmlMsg;
  els.uploadStatus.classList.toggle('is-error', Boolean(isError));
  els.uploadStatus.hidden = false;
}

/* ==========================================================================
   Rendering
   ========================================================================== */
function renderAll() {
  const prefixes = getAllSubjectPrefixes();
  state.selectedMajor = resolveDefaultMajor(prefixes);
  saveState();

  renderMajorDropdowns(prefixes);
  renderWeightsUI();
  renderKPIs();
  renderBreakdownTable();
  renderCoursesTable();
  updateCharts();
}

function renderMajorDropdowns(prefixesWithCredits) {
  const prefixes = prefixesWithCredits.map(([p]) => p);
  if (!prefixes.includes(state.selectedMajor)) {
    prefixes.unshift(state.selectedMajor);
  }

  els.majorSelect.innerHTML = '';
  prefixes.forEach(p => {
    const opt = document.createElement('option');
    opt.value = p;
    opt.textContent = p === 'CHE' ? 'Chemistry (CHE)' : p;
    if (p === state.selectedMajor) opt.selected = true;
    els.majorSelect.appendChild(opt);
  });

  const majorLabel = state.selectedMajor === 'CHE' ? 'Chemistry (CHE)' : `Major (${state.selectedMajor})`;
  els.majorFilterTab.textContent = majorLabel;

  const doughnutMajorOpt = els.doughnutScopeSelect.querySelector('option[value="major"]');
  if (doughnutMajorOpt) {
    doughnutMajorOpt.textContent = majorLabel;
  }
}

function renderWeightsUI() {
  els.weight1000.value = state.weights['1000L'];
  els.weight2000.value = state.weights['2000L'];
  els.weight3000.value = state.weights['3000L'];
  els.weight4000.value = state.weights['4000L'];

  const wSum = LEVELS.reduce((acc, lvl) => acc + (Number(state.weights[lvl]) || 0), 0);
  const label = `${state.weights['1000L']}% / ${state.weights['2000L']}% / ${state.weights['3000L']}% / ${state.weights['4000L']}%`;
  els.weightsSummaryMeta.textContent = label;
  els.kpiWeightedSub.textContent = `Weights: ${label}`;

  els.weightTotalBadge.textContent = `Total: ${wSum}%`;
  els.weightTotalBadge.className = `badge ${Math.abs(wSum - 100) < 0.01 ? 'badge-ok' : 'badge-warn'}`;
}

function renderKPIs() {
  const levelStats = {};
  LEVELS.forEach(lvl => {
    levelStats[lvl] = computeStats(state.courses.filter(c => c.level === lvl));
  });

  const weightedFinal = LEVELS.reduce((sum, lvl) => {
    const w = (Number(state.weights[lvl]) || 0) / 100;
    return sum + w * levelStats[lvl].gpa;
  }, 0);

  const overall = computeStats(state.courses);
  const majorStats = computeStats(state.courses.filter(c => extractSubjectPrefix(c.code) === state.selectedMajor));
  const upperStats = computeStats(state.courses.filter(c => c.level === '3000L' || c.level === '4000L'));

  els.kpiWeightedGpa.textContent = weightedFinal.toFixed(2);
  els.kpiCumulativeGpa.textContent = overall.gpa.toFixed(2);
  els.kpiTotalCredits.textContent = `${formatNum(overall.credits)} Credits • ${overall.count} Course${overall.count === 1 ? '' : 's'}`;

  els.kpiMajorGpa.textContent = majorStats.gpa.toFixed(2);
  els.kpiMajorSub.textContent = `${state.selectedMajor} • ${formatNum(majorStats.credits)} Credits`;

  els.kpiUpperGpa.textContent = upperStats.gpa.toFixed(2);
  els.kpiUpperSub.textContent = `A/A+: ${formatNum(upperStats.aPlusACredits)} cr (${upperStats.aPct.toFixed(1)}%)`;
}

function renderBreakdownTable() {
  const majorLabel = state.selectedMajor === 'CHE'
    ? 'Selected Major (CHE)'
    : `Selected Major (${state.selectedMajor})`;

  const categories = [
    { label: '1000L', list: state.courses.filter(c => c.level === '1000L') },
    { label: '2000L', list: state.courses.filter(c => c.level === '2000L') },
    { label: '3000L', list: state.courses.filter(c => c.level === '3000L') },
    { label: '4000L', list: state.courses.filter(c => c.level === '4000L') },
    { label: '1000L & 2000L', list: state.courses.filter(c => c.level === '1000L' || c.level === '2000L'), cls: 'row-highlight' },
    { label: '3000L & 4000L', list: state.courses.filter(c => c.level === '3000L' || c.level === '4000L'), cls: 'row-highlight' },
    { label: majorLabel, list: state.courses.filter(c => extractSubjectPrefix(c.code) === state.selectedMajor) },
    { label: 'Overall', list: state.courses, cls: 'row-overall' }
  ];

  els.breakdownBody.innerHTML = '';
  for (const cat of categories) {
    const s = computeStats(cat.list);
    const tr = document.createElement('tr');
    if (cat.cls) tr.className = cat.cls;

    tr.innerHTML = `
      <th scope="row">${escapeHtml(cat.label)}</th>
      <td class="num">${formatNum(s.credits)}</td>
      <td class="num">${s.qualityPoints.toFixed(2)}</td>
      <td class="num">${s.credits > 0 ? s.gpa.toFixed(2) : '0.00'}</td>
      <td class="num">${formatNum(s.aPlusACredits)}</td>
      <td class="num">${s.aPct.toFixed(1)}%</td>
    `;
    els.breakdownBody.appendChild(tr);
  }
}

function renderCoursesTable() {
  const filtered = getFilteredCourses(state.activeFilter);
  els.coursesCountText.textContent = `Showing ${filtered.length} of ${state.courses.length} course${state.courses.length === 1 ? '' : 's'}`;
  els.emptyCoursesState.hidden = filtered.length > 0;
  els.coursesBody.innerHTML = '';

  for (const course of filtered) {
    const gp = GRADE_POINTS[course.grade] ?? 0;
    const qp = (Number(course.credits) || 0) * gp;

    const tr = document.createElement('tr');
    tr.dataset.id = course.id;

    // Level cell
    const tdLevel = document.createElement('td');
    tdLevel.dataset.label = 'Level';
    const selLevel = document.createElement('select');
    selLevel.className = 'cell-select';
    selLevel.setAttribute('aria-label', 'Course Level');
    LEVELS.forEach(lvl => {
      const opt = document.createElement('option');
      opt.value = lvl;
      opt.textContent = lvl;
      if (lvl === course.level) opt.selected = true;
      selLevel.appendChild(opt);
    });
    selLevel.addEventListener('change', () => updateCourseField(course.id, 'level', selLevel.value));
    tdLevel.appendChild(selLevel);

    // Course Code cell
    const tdCode = document.createElement('td');
    tdCode.dataset.label = 'Course Code';
    const inpCode = document.createElement('input');
    inpCode.type = 'text';
    inpCode.className = 'cell-input';
    inpCode.value = course.code;
    inpCode.placeholder = 'e.g. CHE1013';
    inpCode.setAttribute('aria-label', 'Course Code');
    inpCode.addEventListener('change', () => {
      const val = inpCode.value.trim().toUpperCase();
      inpCode.value = val;
      updateCourseField(course.id, 'code', val);
    });
    tdCode.appendChild(inpCode);

    // Credits cell
    const tdCredits = document.createElement('td');
    tdCredits.dataset.label = 'Credits';
    tdCredits.className = 'num';
    const inpCredits = document.createElement('input');
    inpCredits.type = 'number';
    inpCredits.min = '0.5';
    inpCredits.max = '30';
    inpCredits.step = '0.5';
    inpCredits.className = 'cell-input';
    inpCredits.value = String(course.credits);
    inpCredits.setAttribute('aria-label', 'Course Credits');
    inpCredits.addEventListener('change', () => {
      const num = Math.max(0, parseFloat(inpCredits.value) || 0);
      inpCredits.value = String(num);
      updateCourseField(course.id, 'credits', num);
    });
    tdCredits.appendChild(inpCredits);

    // Grade cell
    const tdGrade = document.createElement('td');
    tdGrade.dataset.label = 'Grade';
    const selGrade = document.createElement('select');
    selGrade.className = 'cell-select';
    selGrade.setAttribute('aria-label', 'Course Grade');
    GRADE_LIST.forEach(g => {
      const opt = document.createElement('option');
      opt.value = g;
      opt.textContent = g;
      if (g === course.grade) opt.selected = true;
      selGrade.appendChild(opt);
    });
    selGrade.addEventListener('change', () => updateCourseField(course.id, 'grade', selGrade.value));
    tdGrade.appendChild(selGrade);

    // Grade Points cell
    const tdGp = document.createElement('td');
    tdGp.dataset.label = 'Grade Pts';
    tdGp.className = 'num tabular-nums';
    tdGp.textContent = gp.toFixed(1);

    // Quality Points cell
    const tdQp = document.createElement('td');
    tdQp.dataset.label = 'Quality Pts';
    tdQp.className = 'num tabular-nums';
    tdQp.textContent = qp.toFixed(2);

    // Delete Action cell
    const tdAction = document.createElement('td');
    tdAction.className = 'cell-actions';
    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'btn-icon btn-delete-row';
    delBtn.setAttribute('aria-label', `Delete ${course.code || 'course'}`);
    delBtn.innerHTML = '&#128465;';
    delBtn.addEventListener('click', () => deleteCourse(course.id));
    tdAction.appendChild(delBtn);

    tr.append(tdLevel, tdCode, tdCredits, tdGrade, tdGp, tdQp, tdAction);
    els.coursesBody.appendChild(tr);
  }
}

function updateCourseField(id, field, value) {
  const idx = state.courses.findIndex(c => c.id === id);
  if (idx === -1) return;
  state.courses[idx] = { ...state.courses[idx], [field]: value };
  saveState();
  renderAll();
}

function deleteCourse(id) {
  state.courses = state.courses.filter(c => c.id !== id);
  saveState();
  renderAll();
}

/* ==========================================================================
   Chart.js Analytics (update via chart.update() without recreating canvas)
   ========================================================================== */
function initCharts() {
  if (typeof Chart === 'undefined') return;

  const barCtx = document.getElementById('levelBarChart').getContext('2d');
  levelBarChart = new Chart(barCtx, {
    type: 'bar',
    data: {
      labels: LEVELS,
      datasets: [
        {
          label: 'Level GPA',
          data: [0, 0, 0, 0],
          backgroundColor: 'rgba(37, 99, 235, 0.85)',
          borderRadius: 6,
          yAxisID: 'yGpa'
        },
        {
          label: '% A & A+ Credits',
          data: [0, 0, 0, 0],
          backgroundColor: 'rgba(5, 150, 105, 0.80)',
          borderRadius: 6,
          yAxisID: 'yPct'
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      scales: {
        yGpa: {
          type: 'linear',
          position: 'left',
          min: 0,
          max: 4.0,
          title: { display: true, text: 'GPA (0 - 4.0)' }
        },
        yPct: {
          type: 'linear',
          position: 'right',
          min: 0,
          max: 100,
          grid: { drawOnChartArea: false },
          title: { display: true, text: 'A & A+ (%)' },
          ticks: {
            callback: val => `${val}%`
          }
        }
      },
      plugins: {
        legend: { position: 'bottom' }
      }
    }
  });

  const doughCtx = document.getElementById('gradeDoughnutChart').getContext('2d');
  gradeDoughnutChart = new Chart(doughCtx, {
    type: 'doughnut',
    data: {
      labels: ['A & A+', 'A-', 'B+ & B', 'B- & Below'],
      datasets: [
        {
          data: [0, 0, 0, 0],
          backgroundColor: ['#059669', '#3b82f6', '#f59e0b', '#94a3b8'],
          borderWidth: 2,
          borderColor: '#ffffff'
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: '60%',
      plugins: {
        legend: { position: 'bottom' },
        tooltip: {
          callbacks: {
            label: ctx => {
              const val = ctx.parsed || 0;
              const total = ctx.dataset.data.reduce((a, b) => a + b, 0);
              const pct = total > 0 ? ((val / total) * 100).toFixed(1) : '0.0';
              return `${ctx.label}: ${formatNum(val)} cr (${pct}%)`;
            }
          }
        }
      }
    }
  });
}

function updateCharts() {
  if (!levelBarChart || !gradeDoughnutChart) return;

  const gpaData = [];
  const pctData = [];
  for (const lvl of LEVELS) {
    const s = computeStats(state.courses.filter(c => c.level === lvl));
    gpaData.push(Number(s.gpa.toFixed(2)));
    pctData.push(Number(s.aPct.toFixed(1)));
  }

  levelBarChart.data.datasets[0].data = gpaData;
  levelBarChart.data.datasets[1].data = pctData;
  levelBarChart.update();

  const scopedCourses = getFilteredCourses(state.doughnutScope);
  const scopedStats = computeStats(scopedCourses);
  gradeDoughnutChart.data.datasets[0].data = scopedStats.distribution;
  gradeDoughnutChart.update();
}

/* ==========================================================================
   Bulk Paste & CSV Export
   ========================================================================== */
function parseBulkPasteText(text) {
  const lines = text.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  const parsed = [];

  for (const line of lines) {
    const tokens = line.split(/[\t,;]+|\s{2,}|\s+/).map(t => t.trim()).filter(Boolean);
    if (tokens.length < 2) continue;

    let rawLevel = '';
    let rawCode = '';
    let rawCredits = '';
    let rawGrade = '';

    for (const tok of tokens) {
      if (!rawCode && isValidCourseCode(tok)) {
        rawCode = tok;
      } else if (!rawGrade && normalizeGrade(tok)) {
        rawGrade = tok;
      } else if (!rawLevel && /^(1000|2000|3000|4000)L?$/i.test(tok)) {
        rawLevel = tok;
      } else if (!rawCredits && /^\d+(\.\d+)?$/.test(tok)) {
        rawCredits = tok;
      }
    }

    const grade = normalizeGrade(rawGrade);
    if (!rawCode || !grade) continue;

    const code = rawCode.toUpperCase();
    const level = normalizeLevel(rawLevel, code) || '1000L';
    const credits = parseCredits(rawCredits, code);

    parsed.push({
      id: createId(),
      level,
      code,
      credits,
      grade
    });
  }

  return parsed;
}

function exportCoursesCsv() {
  const header = ['Level', 'Course Code', 'Credits', 'Grade', 'Grade Points', 'Quality Points'];
  const rows = state.courses.map(c => {
    const gp = GRADE_POINTS[c.grade] ?? 0;
    const qp = (Number(c.credits) || 0) * gp;
    return [c.level, c.code, c.credits, c.grade, gp.toFixed(1), qp.toFixed(2)];
  });

  const csvContent = [header, ...rows]
    .map(r => r.map(v => `"${String(v).replace(/"/g, '""')}"`).join(','))
    .join('\r\n');

  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'gpa_courses_export.csv';
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

/* ==========================================================================
   Utilities & Event Binding
   ========================================================================== */
function formatNum(n) {
  const num = Number(n) || 0;
  return Number.isInteger(num) ? String(num) : num.toFixed(1);
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function setupEventListeners() {
  // File Dropzone
  els.dropzone.addEventListener('click', () => els.fileInput.click());
  els.dropzone.addEventListener('keydown', e => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      els.fileInput.click();
    }
  });

  els.dropzone.addEventListener('dragover', e => {
    e.preventDefault();
    els.dropzone.classList.add('drag-over');
  });

  els.dropzone.addEventListener('dragleave', () => {
    els.dropzone.classList.remove('drag-over');
  });

  els.dropzone.addEventListener('drop', e => {
    e.preventDefault();
    els.dropzone.classList.remove('drag-over');
    const file = e.dataTransfer?.files?.[0];
    if (file) readUploadedFile(file);
  });

  els.fileInput.addEventListener('change', e => {
    const file = e.target.files?.[0];
    if (file) readUploadedFile(file);
    els.fileInput.value = '';
  });

  // Mapping Bar
  els.sheetSelect.addEventListener('change', () => {
    if (!state.workbook) return;
    const name = els.sheetSelect.value;
    const sheet = state.workbook.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
    const detected = detectHeaderAndColumns(rows);
    const dataStart = detected.headerRowIndex >= 0 ? detected.headerRowIndex + 1 : 0;
    const courses = extractCoursesFromRows(rows, dataStart, detected.colMap);
    applySheetSelection(name, rows, detected, courses);
  });

  els.applyMappingBtn.addEventListener('click', () => {
    if (!state.workbook) return;
    const headerIdx = Math.max(0, (parseInt(els.headerRowInput.value, 10) || 1) - 1);
    const customMap = {
      level: parseInt(els.mapLevelSelect.value, 10),
      code: parseInt(els.mapCodeSelect.value, 10),
      credits: parseInt(els.mapCreditsSelect.value, 10),
      grade: parseInt(els.mapGradeSelect.value, 10)
    };
    state.headerRowIndex = headerIdx;
    state.colMap = customMap;
    const courses = extractCoursesFromRows(state.rawRows, headerIdx + 1, customMap);
    if (courses.length === 0) {
      showUploadStatus('No valid course rows matched the selected column mapping.', true);
      return;
    }
    state.courses = courses;
    state.selectedMajor = resolveDefaultMajor(getAllSubjectPrefixes());
    saveState();
    renderAll();
    showUploadStatus(`Re-imported ${courses.length} courses from "${state.sheetName}".`, false);
  });

  // Degree Weighting Inputs
  const weightInputs = [
    [els.weight1000, '1000L'],
    [els.weight2000, '2000L'],
    [els.weight3000, '3000L'],
    [els.weight4000, '4000L']
  ];
  weightInputs.forEach(([inputEl, lvl]) => {
    inputEl.addEventListener('input', () => {
      state.weights[lvl] = Math.max(0, parseFloat(inputEl.value) || 0);
      saveState();
      renderWeightsUI();
      renderKPIs();
    });
  });

  els.resetWeightsBtn.addEventListener('click', () => {
    state.weights = { ...DEFAULT_WEIGHTS };
    saveState();
    renderWeightsUI();
    renderKPIs();
  });

  // Major Selector & Doughnut Scope
  els.majorSelect.addEventListener('change', () => {
    state.selectedMajor = els.majorSelect.value;
    saveState();
    renderAll();
  });

  els.doughnutScopeSelect.addEventListener('change', () => {
    state.doughnutScope = els.doughnutScopeSelect.value;
    updateCharts();
  });

  // Filter Tabs
  els.filterTablist.addEventListener('click', e => {
    const tab = e.target.closest('[role="tab"]');
    if (!tab) return;
    state.activeFilter = tab.dataset.filter;
    els.filterTablist.querySelectorAll('[role="tab"]').forEach(t => {
      t.setAttribute('aria-selected', t === tab ? 'true' : 'false');
    });
    renderCoursesTable();
  });

  // Add Course
  els.addCourseBtn.addEventListener('click', () => {
    const defaultLevel = LEVELS.includes(state.activeFilter)
      ? state.activeFilter
      : (state.activeFilter === 'upper' ? '3000L' : '1000L');
    const prefix = state.activeFilter === 'major' ? state.selectedMajor : 'CHE';
    state.courses.push({
      id: createId(),
      level: defaultLevel,
      code: `${prefix}${defaultLevel[0]}013`,
      credits: 3,
      grade: 'A'
    });
    saveState();
    renderAll();
  });

  // Export CSV & Reset
  els.exportCsvBtn.addEventListener('click', exportCoursesCsv);

  els.resetBtn.addEventListener('click', () => {
    state.courses = [];
    state.weights = { ...DEFAULT_WEIGHTS };
    state.selectedMajor = 'CHE';
    state.workbook = null;
    els.mappingBar.hidden = true;
    els.uploadStatus.hidden = true;
    saveState();
    renderAll();
  });

  // Bulk Paste Modal
  els.openBulkPasteBtn.addEventListener('click', () => {
    els.bulkPasteFeedback.textContent = '';
    els.bulkPasteDialog.showModal();
  });
  els.closeBulkPasteBtn.addEventListener('click', () => els.bulkPasteDialog.close());
  els.cancelBulkPasteBtn.addEventListener('click', () => els.bulkPasteDialog.close());

  // Fallback light-dismiss for browsers without closedby="any"
  if (!('closedBy' in HTMLDialogElement.prototype)) {
    let pressedOutside = false;
    const isOutside = (e, dlg) => {
      const r = dlg.getBoundingClientRect();
      return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
    };
    els.bulkPasteDialog.addEventListener('pointerdown', e => {
      pressedOutside = isOutside(e, els.bulkPasteDialog);
    });
    els.bulkPasteDialog.addEventListener('pointerup', e => {
      if (pressedOutside && isOutside(e, els.bulkPasteDialog)) {
        els.bulkPasteDialog.close();
      }
    });
  }

  els.importBulkPasteBtn.addEventListener('click', () => {
    const parsed = parseBulkPasteText(els.bulkPasteTextarea.value);
    if (parsed.length === 0) {
      els.bulkPasteFeedback.textContent = 'No valid rows found. Ensure each line has at least a Course Code (e.g. CHE1013) and a valid Grade (e.g. A, B+).';
      return;
    }
    if (els.bulkReplaceCheckbox.checked) {
      state.courses = parsed;
    } else {
      state.courses = [...state.courses, ...parsed];
    }
    state.selectedMajor = resolveDefaultMajor(getAllSubjectPrefixes());
    saveState();
    renderAll();
    els.bulkPasteTextarea.value = '';
    els.bulkPasteDialog.close();
    showUploadStatus(`Imported ${parsed.length} pasted course row${parsed.length === 1 ? '' : 's'}.`, false);
  });
}

function readUploadedFile(file) {
  if (typeof XLSX === 'undefined') {
    showUploadStatus('SheetJS library failed to load. Please check your internet connection.', true);
    return;
  }
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array' });
      handleWorkbook(workbook, file.name);
    } catch (err) {
      showUploadStatus(`Failed to parse file: ${escapeHtml(err.message || 'Invalid format')}`, true);
    }
  };
  reader.onerror = () => {
    showUploadStatus('Failed to read the selected file.', true);
  };
  reader.readAsArrayBuffer(file);
}

// Initialize
document.addEventListener('DOMContentLoaded', () => {
  loadState();
  initCharts();
  setupEventListeners();
  renderAll();
});
