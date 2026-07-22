/**
 * NutriTrack Pro - Application Logic
 * -----------------------------------
 * Multi-Person Tracking, Auto Date Range Generator (Start to End Date),
 * Multi-Format Exporters (Excel, PDF, Word), and Google Sheets Sync.
 */

// --- Translations Data Dictionary ---
const translations = {
  en: {
    appTitle: "NutriTrack Pro",
    appSubTitle: "Executive Food & Expense Intelligence",
    todayTotal: "Today's Expense",
    todayDate: "Today's Date:",
    monthTotal: "This Month Total",
    monthName: "Month:",
    dailyAvg: "Daily Average",
    loggedDays: "Logged Days:",
    budgetStatus: "Monthly Budget Status",
    budgetTotal: "Budget:",
    budgetRemaining: "remaining",
    formHeading: "Single Day Entry",
    lblPersonName: "👤 Person Name (நபர் பெயர்):",
    lblDate: "Date:",
    lblBreakfast: "Breakfast",
    lblLunch: "Lunch",
    lblDinner: "Dinner",
    lblSnacks: "Snacks / Coffee",
    calcTotal: "Daily Total:",
    lblNotes: "Optional Notes:",
    btnSave: "Save Log",
    btnUpdate: "Update Log",
    btnClear: "Clear",
    toolsHeading: "📥 Download & Export Reports",
    chartHeading: "📈 Monthly Analytics",
    chartPie: "Meal Breakdown Ratio",
    chartBar: "Daily Expense Trend",
    chartPerson: "Per-Person Spending Comparison (நபர் ஒப்பீடு)",
    historyHeading: "📋 Expense History Logs",
    monthFilter: "Month:",
    searchPlaceholder: "Search name or notes...",
    thPerson: "Person (நபர்)",
    thDate: "Date",
    thBreakfast: "Breakfast (₹)",
    thLunch: "Lunch (₹)",
    thDinner: "Dinner (₹)",
    thSnacks: "Snacks (₹)",
    thTotal: "Total (₹)",
    thNotes: "Notes",
    thAction: "Action",
    emptyMsg: "No logs found for this month. Add a new expense log above!",
    footerText: "NutriTrack Pro © 2026 | Executive Food & Expense Intelligence",
    budgetTitle: "🎯 Set Monthly Budget",
    budgetDesc: "Update your target monthly food budget (₹):",
    btnSaveBudget: "Save Budget",
    btnCloseBudget: "Close",
    personSummaryHeading: "👥 Per-Person Summary (நபர் வாரியாக)"
  },
  ta: {
    appTitle: "NutriTrack Pro",
    appSubTitle: "நபர்கள் உணவு கணக்கு & ஆட்டோமேஷன்",
    todayTotal: "இன்றைய செலவு",
    todayDate: "இன்றைய தேதி:",
    monthTotal: "இந்த மாத மொத்தம்",
    monthName: "மாதம்:",
    dailyAvg: "தினசரி சராசரி",
    loggedDays: "பதிவு செய்த நாட்கள்:",
    budgetStatus: "மாத பட்ஜெட் நிலை",
    budgetTotal: "பட்ஜெட்:",
    budgetRemaining: "மீதி",
    formHeading: "ஒற்றை நாள் பதிவு",
    lblPersonName: "👤 நபர் பெயர் (Person Name):",
    lblDate: "தேதி (Date):",
    lblBreakfast: "காலை (Breakfast)",
    lblLunch: "மதியம் (Lunch)",
    lblDinner: "இரவு (Dinner)",
    lblSnacks: "சிற்றுண்டி (Snacks)",
    calcTotal: "இந்த நாளின் மொத்தம்:",
    lblNotes: "குறிப்புகள் (Optional Notes):",
    btnSave: "பதிவு செய் (Save Log)",
    btnUpdate: "புதுப்பி (Update Log)",
    btnClear: "அழி (Clear)",
    toolsHeading: "📥 பதிவிறக்கம் & அறிக்கைகள் (Export Reports)",
    chartHeading: "📈 இந்த மாத பகுப்பாய்வு (Analytics)",
    chartPie: "உணவு வகை வாரியாக (Meal Breakdown)",
    chartBar: "தினசரி செலவு போக்கு (Daily Trend)",
    chartPerson: "நபர் வாரியான ஒப்பீடு (Person Comparison)",
    historyHeading: "📋 செலவு பதிவுகள் (Logs History)",
    monthFilter: "மாதம்:",
    searchPlaceholder: "பெயர் அல்லது குறிப்பு தேடு...",
    thPerson: "நபர் (Person)",
    thDate: "தேதி (Date)",
    thBreakfast: "காலை (₹)",
    thLunch: "மதியம் (₹)",
    thDinner: "இரவு (₹)",
    thSnacks: "சிற்றுண்டி (₹)",
    thTotal: "மொத்தம் (Total ₹)",
    thNotes: "குறிப்பு",
    thAction: "செயல்",
    emptyMsg: "இந்த மாதத்தில் பதிவுகள் எதுவும் இல்லை. புதிய செலவை மேலே உள்ளிடவும்!",
    footerText: "NutriTrack Pro © 2026 | Safe & Local Storage",
    budgetTitle: "🎯 மாதாந்திர பட்ஜெட் நிர்ணயம்",
    budgetDesc: "உங்கள் மாத உணவு செலவு பட்ஜெட் தொகையை (₹) மாற்றவும்:",
    btnSaveBudget: "சேமி (Save)",
    btnCloseBudget: "மூடு (Close)",
    personSummaryHeading: "👥 நபர் வாரியான சுருக்கம் (Per-Person Summary)"
  }
};

// --- Application State ---
let currentLang = localStorage.getItem('app_lang') || 'en';
let currentTheme = localStorage.getItem('app_theme') || 'dark';
let monthlyBudget = parseFloat(localStorage.getItem('app_budget')) || 10000;

let savedGSheetUrl = localStorage.getItem('app_gsheet_url') || '';
let mealLogs = JSON.parse(localStorage.getItem('app_meal_logs')) || [];
let editingId = null;
let selectedPersonFilter = 'ALL';

// Chart Instances
let pieChartInstance = null;
let barChartInstance = null;
let personChartInstance = null;

// Month Names Helper
const monthNamesEn = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const monthNamesTa = ['ஜனவரி', 'பிப்ரவரி', 'மார்ச்', 'ஏப்ரல்', 'மே', 'ஜூன்', 'ஜூலை', 'ஆகஸ்ட்', 'செப்டம்பர்', 'அக்டோபர்', 'நவம்பர்', 'டிசம்பர்'];

// --- Initialization ---
document.addEventListener('DOMContentLoaded', () => {
  initApp();
});

function initApp() {
  document.documentElement.setAttribute('data-theme', currentTheme);
  updateThemeIcon();

  const todayStr = new Date().toISOString().split('T')[0];
  document.getElementById('entry-date').value = todayStr;
  document.getElementById('range-start-date').value = todayStr;
  
  // Set default end date to end of current month
  const now = new Date();
  const lastDay = new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate();
  const monthStr = String(now.getMonth() + 1).padStart(2, '0');
  document.getElementById('range-end-date').value = `${now.getFullYear()}-${monthStr}-${String(lastDay).padStart(2, '0')}`;

  if (savedGSheetUrl) {
    document.getElementById('gsheet-url-input').value = savedGSheetUrl;
  }

  setupEventListeners();
  applyLanguage(currentLang);

  if (mealLogs.length === 0 && !savedGSheetUrl) {
    loadMultiPersonDemoData(false);
  }

  updatePersonDatalists();
  populateMonthFilter();
  refreshDashboard();

  if (savedGSheetUrl) {
    syncAllFromCloud();
  }
}

function setupEventListeners() {
  // Mode Switcher Tabs
  document.getElementById('tab-btn-single').addEventListener('click', () => switchTab('single'));
  document.getElementById('tab-btn-range').addEventListener('click', () => switchTab('range'));

  // Language & Theme Toggle
  document.getElementById('lang-toggle-btn').addEventListener('click', () => {
    currentLang = currentLang === 'en' ? 'ta' : 'en';
    localStorage.setItem('app_lang', currentLang);
    applyLanguage(currentLang);
    populateMonthFilter();
    refreshDashboard();
    showToast(currentLang === 'en' ? 'Language set to English' : 'தமிழ் மொழி தேர்ந்தெடுக்கப்பட்டது', 'info');
  });

  document.getElementById('theme-toggle-btn').addEventListener('click', () => {
    currentTheme = currentTheme === 'dark' ? 'light' : 'dark';
    localStorage.setItem('app_theme', currentTheme);
    document.documentElement.setAttribute('data-theme', currentTheme);
    updateThemeIcon();
    refreshCharts();
  });

  document.getElementById('global-person-filter').addEventListener('change', (e) => {
    selectedPersonFilter = e.target.value;
    refreshDashboard();
  });

  // Single Day Input Live Calculation
  const amtInputs = ['amt-breakfast', 'amt-lunch', 'amt-dinner', 'amt-snacks'];
  amtInputs.forEach(id => {
    document.getElementById(id).addEventListener('input', calculateFormLiveTotal);
  });

  // Form Submissions
  document.getElementById('expense-form').addEventListener('submit', handleSingleFormSubmit);
  document.getElementById('range-generator-form').addEventListener('submit', handleRangeGeneratorSubmit);

  document.getElementById('btn-clear-form').addEventListener('click', resetSingleForm);

  // Export Toolbar Listeners
  document.getElementById('btn-export-excel').addEventListener('click', exportToExcel);
  document.getElementById('btn-export-pdf').addEventListener('click', exportToPDF);
  document.getElementById('btn-export-word').addEventListener('click', exportToWord);

  // Demo & Reset
  document.getElementById('btn-load-demo').addEventListener('click', () => loadMultiPersonDemoData(true));
  document.getElementById('btn-clear-all').addEventListener('click', clearAllData);

  // Filters
  document.getElementById('month-filter').addEventListener('change', refreshDashboard);
  document.getElementById('search-input').addEventListener('input', renderLogsTable);

  // Modals
  document.getElementById('btn-open-gsheet-modal').addEventListener('click', () => document.getElementById('gsheet-modal').classList.remove('hidden'));
  document.getElementById('btn-close-gsheet').addEventListener('click', () => document.getElementById('gsheet-modal').classList.add('hidden'));
  document.getElementById('btn-save-gsheet-url').addEventListener('click', saveGSheetUrl);
  document.getElementById('btn-fetch-gsheet').addEventListener('click', fetchFromGSheetUrl);

  document.getElementById('btn-set-budget').addEventListener('click', () => {
    document.getElementById('input-budget-val').value = monthlyBudget;
    document.getElementById('budget-modal').classList.remove('hidden');
  });
  document.getElementById('btn-close-budget').addEventListener('click', () => document.getElementById('budget-modal').classList.add('hidden'));
  document.getElementById('btn-save-budget').addEventListener('click', saveBudget);
}

function updateThemeIcon() {
  document.getElementById('theme-icon').textContent = currentTheme === 'dark' ? '🌙' : '☀️';
}

function switchTab(mode) {
  const singleBtn = document.getElementById('tab-btn-single');
  const rangeBtn = document.getElementById('tab-btn-range');
  const singleForm = document.getElementById('expense-form');
  const rangeForm = document.getElementById('range-generator-form');

  if (mode === 'single') {
    singleBtn.classList.add('active');
    rangeBtn.classList.remove('active');
    singleForm.classList.add('active');
    rangeForm.classList.remove('active');
  } else {
    rangeBtn.classList.add('active');
    singleBtn.classList.remove('active');
    rangeForm.classList.add('active');
    singleForm.classList.remove('active');

    // Pre-fill person name if already entered in single form
    const singlePerson = document.getElementById('person-name-input').value;
    if (singlePerson) {
      document.getElementById('range-person-name').value = singlePerson;
    }
  }
}

// --- Single Day Form Submit ---
function calculateFormLiveTotal() {
  const b = parseFloat(document.getElementById('amt-breakfast').value) || 0;
  const l = parseFloat(document.getElementById('amt-lunch').value) || 0;
  const d = parseFloat(document.getElementById('amt-dinner').value) || 0;
  const s = parseFloat(document.getElementById('amt-snacks').value) || 0;
  
  const total = b + l + d + s;
  document.getElementById('calculated-daily-total').textContent = `₹${total.toLocaleString('en-IN')}`;
  return total;
}

function handleSingleFormSubmit(e) {
  e.preventDefault();

  const personName = document.getElementById('person-name-input').value.trim();
  const dateVal = document.getElementById('entry-date').value;
  const breakfast = parseFloat(document.getElementById('amt-breakfast').value) || 0;
  const lunch = parseFloat(document.getElementById('amt-lunch').value) || 0;
  const dinner = parseFloat(document.getElementById('amt-dinner').value) || 0;
  const snacks = parseFloat(document.getElementById('amt-snacks').value) || 0;
  const notes = document.getElementById('entry-notes').value.trim();

  if (!personName) {
    showToast(currentLang === 'en' ? 'Please enter person name!' : 'தயவுசெய்து நபரின் பெயரை உள்ளிடவும்!', 'warning');
    return;
  }

  const total = breakfast + lunch + dinner + snacks;

  let savedItem = null;

  if (editingId) {
    const index = mealLogs.findIndex(item => item.id === editingId);
    if (index !== -1) {
      mealLogs[index] = { id: editingId, personName, date: dateVal, breakfast, lunch, dinner, snacks, total, notes };
      savedItem = mealLogs[index];
      showToast(currentLang === 'en' ? `Updated entry for ${personName}!` : `${personName}-ன் பதிவு புதுப்பிக்கப்பட்டது!`, 'success');
    }
  } else {
    const existingIndex = mealLogs.findIndex(item => item.personName.toLowerCase() === personName.toLowerCase() && item.date === dateVal);
    if (existingIndex !== -1) {
      mealLogs[existingIndex] = {
        id: mealLogs[existingIndex].id,
        personName,
        date: dateVal,
        breakfast, lunch, dinner, snacks, total, notes
      };
      savedItem = mealLogs[existingIndex];
      showToast(currentLang === 'en' ? `Updated ${personName}'s entry for this date!` : `${personName}-ன் இந்த தேதிக்கான பதிவு அப்டேட் செய்யப்பட்டது!`, 'success');
    } else {
      const newLog = {
        id: Date.now().toString(),
        personName,
        date: dateVal,
        breakfast, lunch, dinner, snacks, total, notes
      };
      mealLogs.push(newLog);
      savedItem = newLog;
      showToast(currentLang === 'en' ? `Logged meal expense for ${personName}!` : `${personName}-க்கு புதிய உணவு செலவு பதிவு செய்யப்பட்டது!`, 'success');
    }
  }

  saveLogsToStorage();

  if (savedGSheetUrl && savedItem) {
    saveToCloud(savedItem);
  }

  resetSingleForm();
  updatePersonDatalists();
  populateMonthFilter();
  refreshDashboard();
}

function resetSingleForm() {
  editingId = null;
  const currentPerson = document.getElementById('person-name-input').value;
  document.getElementById('expense-form').reset();
  if (currentPerson) {
    document.getElementById('person-name-input').value = currentPerson;
  }
  const todayStr = new Date().toISOString().split('T')[0];
  document.getElementById('entry-date').value = todayStr;
  document.getElementById('calculated-daily-total').textContent = '₹0';
  document.getElementById('btn-save-text').textContent = translations[currentLang].btnSave;
}

// --- Auto Date Range Generator Submit (Start Date to End Date Loop) ---
function handleRangeGeneratorSubmit(e) {
  e.preventDefault();

  const personName = document.getElementById('range-person-name').value.trim();
  const startDateStr = document.getElementById('range-start-date').value;
  const endDateStr = document.getElementById('range-end-date').value;

  const b = parseFloat(document.getElementById('range-amt-breakfast').value) || 0;
  const l = parseFloat(document.getElementById('range-amt-lunch').value) || 0;
  const d = parseFloat(document.getElementById('range-amt-dinner').value) || 0;
  const s = parseFloat(document.getElementById('range-amt-snacks').value) || 0;
  const notes = document.getElementById('range-notes').value.trim();

  if (!personName || !startDateStr || !endDateStr) {
    showToast(currentLang === 'en' ? 'Please fill person name, start date, and end date!' : 'தயவுசெய்து நபர் பெயர், தொடக்க மற்றும் முடிவு தேதியை பூர்த்தி செய்யவும்!', 'warning');
    return;
  }

  const start = new Date(startDateStr);
  const end = new Date(endDateStr);

  if (start > end) {
    showToast(currentLang === 'en' ? 'Start date cannot be after end date!' : 'தொடக்க தேதி முடிவு தேதிக்கு பின் இருக்கக்கூடாது!', 'warning');
    return;
  }

  let generatedCount = 0;
  let curr = new Date(start);
  const generatedItems = [];

  while (curr <= end) {
    const dateVal = curr.toISOString().split('T')[0];
    const total = b + l + d + s;

    const existingIdx = mealLogs.findIndex(item => item.personName.toLowerCase() === personName.toLowerCase() && item.date === dateVal);
    let logItem = null;
    
    if (existingIdx !== -1) {
      mealLogs[existingIdx] = {
        id: mealLogs[existingIdx].id,
        personName,
        date: dateVal,
        breakfast: b, lunch: l, dinner: d, snacks: s, total, notes
      };
      logItem = mealLogs[existingIdx];
    } else {
      logItem = {
        id: `range-${Date.now()}-${generatedCount}`,
        personName,
        date: dateVal,
        breakfast: b, lunch: l, dinner: d, snacks: s, total, notes
      };
      mealLogs.push(logItem);
    }

    generatedItems.push(logItem);
    generatedCount++;
    curr.setDate(curr.getDate() + 1);
  }

  saveLogsToStorage();

  if (savedGSheetUrl && generatedItems.length > 0) {
    batchSaveToCloud(generatedItems);
  }

  updatePersonDatalists();
  populateMonthFilter();
  refreshDashboard();

  showToast(currentLang === 'en' ? `Auto-generated ${generatedCount} daily logs for ${personName}!` : `${personName}-க்கு ${generatedCount} தினசரி செலவு பதிவுகள் ஆட்டோ-ஜெனரேட் செய்யப்பட்டன!`, 'success');
}

// --- LocalStorage Logic ---
function saveLogsToStorage() {
  mealLogs.sort((a, b) => new Date(b.date) - new Date(a.date));
  localStorage.setItem('app_meal_logs', JSON.stringify(mealLogs));
}

// --- Datalists & Filters ---
function updatePersonDatalists() {
  const personsSet = new Set(mealLogs.map(log => log.personName).filter(Boolean));
  const personsArray = Array.from(personsSet).sort();

  const datalist = document.getElementById('persons-datalist');
  datalist.innerHTML = '';
  personsArray.forEach(name => {
    const opt = document.createElement('option');
    opt.value = name;
    datalist.appendChild(opt);
  });

  const filterSelect = document.getElementById('global-person-filter');
  const prevVal = filterSelect.value || 'ALL';
  filterSelect.innerHTML = `<option value="ALL">${currentLang === 'en' ? 'All People (All Members)' : 'அனைத்து நபர்களும்'}</option>`;
  
  personsArray.forEach(name => {
    const opt = document.createElement('option');
    opt.value = name;
    opt.textContent = `👤 ${name}`;
    if (name === prevVal) opt.selected = true;
    filterSelect.appendChild(opt);
  });

  document.getElementById('person-count-badge').textContent = `${personsArray.length} ${currentLang === 'en' ? 'Persons Active' : 'நபர்கள் பதிவில் உள்ளனர்'}`;
}

// --- Dashboard & Analytics ---
function refreshDashboard() {
  const selectedMonthKey = document.getElementById('month-filter').value || getCurrentMonthKey();

  let monthLogs = mealLogs.filter(log => log.date.startsWith(selectedMonthKey));

  if (selectedPersonFilter !== 'ALL') {
    monthLogs = monthLogs.filter(log => log.personName.toLowerCase() === selectedPersonFilter.toLowerCase());
  }

  const todayStr = new Date().toISOString().split('T')[0];
  let todayLogs = mealLogs.filter(log => log.date === todayStr);
  if (selectedPersonFilter !== 'ALL') {
    todayLogs = todayLogs.filter(log => log.personName.toLowerCase() === selectedPersonFilter.toLowerCase());
  }
  const todayTotal = todayLogs.reduce((sum, item) => sum + item.total, 0);

  document.getElementById('val-today-total').textContent = `₹${todayTotal.toLocaleString('en-IN')}`;
  document.getElementById('val-today-date').textContent = `${translations[currentLang].todayDate} ${formatDateDisplay(todayStr)}`;

  const monthTotal = monthLogs.reduce((sum, item) => sum + item.total, 0);
  const loggedDaysCount = new Set(monthLogs.map(l => l.date)).size;
  const dailyAvg = loggedDaysCount > 0 ? Math.round(monthTotal / loggedDaysCount) : 0;

  document.getElementById('val-month-total').textContent = `₹${monthTotal.toLocaleString('en-IN')}`;
  
  const [yearStr, monthStr] = selectedMonthKey.split('-');
  const monthIdx = parseInt(monthStr, 10) - 1;
  const monthName = currentLang === 'en' ? monthNamesEn[monthIdx] : monthNamesTa[monthIdx];
  document.getElementById('val-month-name').textContent = `${translations[currentLang].monthName} ${monthName} ${yearStr}`;

  document.getElementById('val-daily-avg').textContent = `₹${dailyAvg.toLocaleString('en-IN')} / ${currentLang === 'en' ? 'day' : 'நாள்'}`;
  document.getElementById('val-logged-days').textContent = `${translations[currentLang].loggedDays} ${loggedDaysCount}`;

  const remainingBudget = monthlyBudget - monthTotal;
  const progressPercent = Math.min(Math.round((monthTotal / monthlyBudget) * 100), 100);

  const budgetProgressBar = document.getElementById('budget-progress-bar');
  budgetProgressBar.style.width = `${progressPercent}%`;

  if (monthTotal > monthlyBudget) {
    budgetProgressBar.classList.add('over-budget');
    document.getElementById('val-budget-remaining').textContent = `₹${Math.abs(remainingBudget).toLocaleString('en-IN')} ${currentLang === 'en' ? 'over!' : 'அதிகம்!'}`;
    document.getElementById('val-budget-remaining').style.color = 'var(--danger)';
  } else {
    budgetProgressBar.classList.remove('over-budget');
    document.getElementById('val-budget-remaining').textContent = `₹${remainingBudget.toLocaleString('en-IN')} ${translations[currentLang].budgetRemaining}`;
    document.getElementById('val-budget-remaining').style.color = 'var(--text-main)';
  }

  document.getElementById('val-budget-total').textContent = `${translations[currentLang].budgetTotal} ₹${monthlyBudget.toLocaleString('en-IN')}`;

  // Update Printable Meta Header
  document.getElementById('print-meta-text').textContent = `Report Month: ${monthName} ${yearStr} | Person Filter: ${selectedPersonFilter === 'ALL' ? 'All Members' : selectedPersonFilter}`;
  document.getElementById('print-total-text').textContent = `Total Expense: ₹${monthTotal.toLocaleString('en-IN')}`;
  document.getElementById('print-count-text').textContent = `Total Records: ${monthLogs.length}`;

  renderPerPersonSummary(selectedMonthKey);
  renderLogsTable(monthLogs);
  renderCharts(monthLogs, selectedMonthKey);
}

function renderPerPersonSummary(selectedMonthKey) {
  const container = document.getElementById('person-summary-list');
  container.innerHTML = '';

  const monthLogs = mealLogs.filter(log => log.date.startsWith(selectedMonthKey));
  
  const personMap = {};
  monthLogs.forEach(log => {
    const name = log.personName || 'Unknown';
    if (!personMap[name]) {
      personMap[name] = { total: 0, days: 0, zeroDays: 0 };
    }
    personMap[name].total += log.total;
    personMap[name].days += 1;
    if (log.total === 0) {
      personMap[name].zeroDays += 1;
    }
  });

  const names = Object.keys(personMap).sort();

  if (names.length === 0) {
    container.innerHTML = `<div class="text-dim text-center" style="font-size:0.85rem;">No member logs for this month.</div>`;
    return;
  }

  names.forEach(name => {
    const data = personMap[name];
    const itemDiv = document.createElement('div');
    itemDiv.className = 'person-item';
    
    itemDiv.innerHTML = `
      <div class="person-item-name">
        <span>👤 ${escapeHtml(name)}</span>
        ${data.zeroDays > 0 ? `<span class="zero-badge">${data.zeroDays} zero days</span>` : ''}
      </div>
      <div class="person-item-stats">
        <span class="person-item-amt">₹${data.total.toLocaleString('en-IN')}</span>
        <span class="person-item-sub">${data.days} logs</span>
      </div>
    `;
    container.appendChild(itemDiv);
  });
}

function renderLogsTable(logsToDisplay) {
  if (!Array.isArray(logsToDisplay)) {
    const selectedMonthKey = document.getElementById('month-filter').value || getCurrentMonthKey();
    logsToDisplay = mealLogs.filter(log => log.date.startsWith(selectedMonthKey));
    if (selectedPersonFilter !== 'ALL') {
      logsToDisplay = logsToDisplay.filter(log => log.personName.toLowerCase() === selectedPersonFilter.toLowerCase());
    }
  }

  const query = document.getElementById('search-input').value.toLowerCase().trim();
  if (query) {
    logsToDisplay = logsToDisplay.filter(log => 
      (log.personName && log.personName.toLowerCase().includes(query)) ||
      (log.notes && log.notes.toLowerCase().includes(query)) ||
      log.date.includes(query)
    );
  }

  const tbody = document.getElementById('logs-table-body');
  const emptyState = document.getElementById('empty-state');
  tbody.innerHTML = '';

  if (logsToDisplay.length === 0) {
    emptyState.classList.remove('hidden');
    return;
  }

  emptyState.classList.add('hidden');

  logsToDisplay.forEach(log => {
    const tr = document.createElement('tr');
    const totalDisplayClass = log.total === 0 ? 'font-bold zero-amt' : 'font-bold text-primary';

    tr.innerHTML = `
      <td><span class="person-pill">👤 ${escapeHtml(log.personName)}</span></td>
      <td>${formatDateDisplay(log.date)}</td>
      <td>₹${log.breakfast}</td>
      <td>₹${log.lunch}</td>
      <td>₹${log.dinner}</td>
      <td>₹${log.snacks}</td>
      <td class="${totalDisplayClass}">₹${log.total.toLocaleString('en-IN')}</td>
      <td class="text-muted-td">${escapeHtml(log.notes || '-')}</td>
      <td class="print-hide">
        <div class="action-btns">
          <button class="btn-icon-only btn-edit" title="Edit" onclick="editLog('${log.id}')">✏️</button>
          <button class="btn-icon-only btn-delete" title="Delete" onclick="deleteLog('${log.id}')">🗑️</button>
        </div>
      </td>
    `;
    tbody.appendChild(tr);
  });
}

window.editLog = function(id) {
  const item = mealLogs.find(log => log.id === id);
  if (!item) return;

  switchTab('single');

  editingId = item.id;
  document.getElementById('person-name-input').value = item.personName;
  document.getElementById('entry-date').value = item.date;
  document.getElementById('amt-breakfast').value = item.breakfast;
  document.getElementById('amt-lunch').value = item.lunch;
  document.getElementById('amt-dinner').value = item.dinner;
  document.getElementById('amt-snacks').value = item.snacks;
  document.getElementById('entry-notes').value = item.notes || '';

  calculateFormLiveTotal();
  document.getElementById('btn-save-text').textContent = translations[currentLang].btnUpdate;

  document.getElementById('form-heading').scrollIntoView({ behavior: 'smooth' });
};

window.deleteLog = function(id) {
  if (confirm(currentLang === 'en' ? 'Are you sure you want to delete this log?' : 'இந்த பதிவை நிச்சயமாக நீக்க விரும்புகிறீர்களா?')) {
    mealLogs = mealLogs.filter(log => log.id !== id);
    saveLogsToStorage();

    if (savedGSheetUrl) {
      deleteFromCloud(id);
    }

    updatePersonDatalists();
    populateMonthFilter();
    refreshDashboard();
    showToast(currentLang === 'en' ? 'Log deleted!' : 'பதிவு நீக்கப்பட்டது!', 'info');
  }
};

// --- Render Charts ---
function renderCharts(filteredLogs, selectedMonthKey) {
  const isDark = currentTheme === 'dark';
  const textColor = isDark ? '#f8fafc' : '#0f172a';
  const gridColor = isDark ? 'rgba(255, 255, 255, 0.1)' : 'rgba(0, 0, 0, 0.08)';

  let totalBreakfast = 0, totalLunch = 0, totalDinner = 0, totalSnacks = 0;
  filteredLogs.forEach(log => {
    totalBreakfast += log.breakfast || 0;
    totalLunch += log.lunch || 0;
    totalDinner += log.dinner || 0;
    totalSnacks += log.snacks || 0;
  });

  const pieCtx = document.getElementById('mealPieChart').getContext('2d');
  if (pieChartInstance) pieChartInstance.destroy();

  pieChartInstance = new Chart(pieCtx, {
    type: 'doughnut',
    data: {
      labels: [
        translations[currentLang].lblBreakfast,
        translations[currentLang].lblLunch,
        translations[currentLang].lblDinner,
        translations[currentLang].lblSnacks
      ],
      datasets: [{
        data: [totalBreakfast, totalLunch, totalDinner, totalSnacks],
        backgroundColor: ['#f59e0b', '#10b981', '#8b5cf6', '#06b6d4'],
        borderWidth: 2,
        borderColor: isDark ? '#1e293b' : '#ffffff'
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position: 'bottom', labels: { color: textColor, font: { family: 'inherit', size: 11 } } }
      }
    }
  });

  const sortedLogs = [...filteredLogs].sort((a, b) => new Date(a.date) - new Date(b.date));
  const datesLabels = sortedLogs.map(log => log.date.slice(8, 10));
  const dailyTotals = sortedLogs.map(log => log.total);

  const barCtx = document.getElementById('dailyBarChart').getContext('2d');
  if (barChartInstance) barChartInstance.destroy();

  barChartInstance = new Chart(barCtx, {
    type: 'bar',
    data: {
      labels: datesLabels,
      datasets: [{
        label: currentLang === 'en' ? 'Expense (₹)' : 'செலவு (₹)',
        data: dailyTotals,
        backgroundColor: 'rgba(99, 102, 241, 0.75)',
        borderColor: '#6366f1',
        borderWidth: 1,
        borderRadius: 6
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      scales: {
        x: { grid: { color: gridColor }, ticks: { color: textColor } },
        y: { grid: { color: gridColor }, ticks: { color: textColor } }
      },
      plugins: { legend: { display: false } }
    }
  });

  const monthAllLogs = mealLogs.filter(log => log.date.startsWith(selectedMonthKey));
  const personTotalsMap = {};
  monthAllLogs.forEach(log => {
    const name = log.personName || 'Unknown';
    personTotalsMap[name] = (personTotalsMap[name] || 0) + log.total;
  });

  const personNamesArr = Object.keys(personTotalsMap).sort();
  const personTotalsArr = personNamesArr.map(n => personTotalsMap[n]);

  const personCtx = document.getElementById('personBarChart').getContext('2d');
  if (personChartInstance) personChartInstance.destroy();

  personChartInstance = new Chart(personCtx, {
    type: 'bar',
    data: {
      labels: personNamesArr,
      datasets: [{
        label: currentLang === 'en' ? 'Total Spent (₹)' : 'மொத்த செலவு (₹)',
        data: personTotalsArr,
        backgroundColor: [
          'rgba(16, 185, 129, 0.8)',
          'rgba(99, 102, 241, 0.8)',
          'rgba(245, 158, 11, 0.8)',
          'rgba(139, 92, 246, 0.8)',
          'rgba(6, 182, 212, 0.8)'
        ],
        borderRadius: 8
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      scales: {
        x: { grid: { color: gridColor }, ticks: { color: textColor } },
        y: { grid: { color: gridColor }, ticks: { color: textColor } }
      },
      plugins: { legend: { display: false } }
    }
  });
}

function refreshCharts() {
  const selectedMonthKey = document.getElementById('month-filter').value || getCurrentMonthKey();
  let monthLogs = mealLogs.filter(log => log.date.startsWith(selectedMonthKey));
  if (selectedPersonFilter !== 'ALL') {
    monthLogs = monthLogs.filter(log => log.personName.toLowerCase() === selectedPersonFilter.toLowerCase());
  }
  renderCharts(monthLogs, selectedMonthKey);
}

// --- Month Dropdown Helper ---
function populateMonthFilter() {
  const monthSelect = document.getElementById('month-filter');
  const currentSelection = monthSelect.value;
  monthSelect.innerHTML = '';

  const currentMonthKey = getCurrentMonthKey();
  const monthKeysSet = new Set(mealLogs.map(log => log.date.slice(0, 7)));
  monthKeysSet.add(currentMonthKey);

  const sortedKeys = Array.from(monthKeysSet).sort().reverse();

  sortedKeys.forEach(key => {
    const [year, month] = key.split('-');
    const mIdx = parseInt(month, 10) - 1;
    const name = currentLang === 'en' ? monthNamesEn[mIdx] : monthNamesTa[mIdx];
    
    const option = document.createElement('option');
    option.value = key;
    option.textContent = `${name} ${year}`;
    if (key === currentSelection || (!currentSelection && key === currentMonthKey)) {
      option.selected = true;
    }
    monthSelect.appendChild(option);
  });
}

function getCurrentMonthKey() {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  return `${year}-${month}`;
}

// --- Google Sheets URL Sync ---
// --- Google Sheets Real-time Cloud Database Integration ---

function updateDbStatus(status, text) {
  const dot = document.getElementById('db-status-dot');
  const label = document.getElementById('db-status-text');
  if (dot && label) {
    dot.className = `status-dot ${status}`;
    label.textContent = text;
  }
}

async function syncAllFromCloud() {
  if (!savedGSheetUrl) {
    updateDbStatus('disconnected', currentLang === 'en' ? 'Local Mode' : 'லோக்கல் மோடு');
    return;
  }

  updateDbStatus('syncing', currentLang === 'en' ? 'Syncing...' : 'ஒத்திசைக்கப்படுகிறது...');

  try {
    const response = await fetch(savedGSheetUrl);
    if (!response.ok) throw new Error("Cloud fetch failed");
    const cloudData = await response.json();
    
    if (Array.isArray(cloudData)) {
      // Map properties from Google Sheet columns
      mealLogs = cloudData.map(row => ({
        id: String(row.id),
        personName: String(row.personName || 'Unknown'),
        date: String(row.date),
        breakfast: parseFloat(row.breakfast) || 0,
        lunch: parseFloat(row.lunch) || 0,
        dinner: parseFloat(row.dinner) || 0,
        snacks: parseFloat(row.snacks) || 0,
        total: parseFloat(row.total) || 0,
        notes: String(row.notes || '')
      }));

      saveLogsToStorage();
      updateDbStatus('connected', currentLang === 'en' ? 'Cloud Synced' : 'இணைக்கப்பட்டது');
      updatePersonDatalists();
      populateMonthFilter();
      refreshDashboard();
    }
  } catch (error) {
    console.error("Cloud DB sync failed:", error);
    updateDbStatus('disconnected', currentLang === 'en' ? 'Sync Offline' : 'இணைப்பு தோல்வி');
  }
}

async function saveToCloud(logItem) {
  if (!savedGSheetUrl) return;
  updateDbStatus('syncing', currentLang === 'en' ? 'Syncing...' : 'ஒத்திசைக்கப்படுகிறது...');
  try {
    await fetch(savedGSheetUrl, {
      method: 'POST',
      mode: 'no-cors',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ action: 'save', data: logItem })
    });
    setTimeout(syncAllFromCloud, 1000);
  } catch (error) {
    console.error("Failed to save row to Cloud DB:", error);
    updateDbStatus('disconnected', currentLang === 'en' ? 'Sync Offline' : 'இணைப்பு தோல்வி');
  }
}

async function batchSaveToCloud(logItemsArray) {
  if (!savedGSheetUrl) return;
  updateDbStatus('syncing', currentLang === 'en' ? 'Syncing...' : 'ஒத்திசைக்கப்படுகிறது...');
  try {
    await fetch(savedGSheetUrl, {
      method: 'POST',
      mode: 'no-cors',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ action: 'batch_save', data: logItemsArray })
    });
    setTimeout(syncAllFromCloud, 1000);
  } catch (error) {
    console.error("Failed to batch save to Cloud DB:", error);
    updateDbStatus('disconnected', currentLang === 'en' ? 'Sync Offline' : 'இணைப்பு தோல்வி');
  }
}

async function deleteFromCloud(id) {
  if (!savedGSheetUrl) return;
  updateDbStatus('syncing', currentLang === 'en' ? 'Syncing...' : 'ஒத்திசைக்கப்படுகிறது...');
  try {
    await fetch(savedGSheetUrl, {
      method: 'POST',
      mode: 'no-cors',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ action: 'delete', id: id })
    });
    setTimeout(syncAllFromCloud, 1000);
  } catch (error) {
    console.error("Failed to delete from Cloud DB:", error);
    updateDbStatus('disconnected', currentLang === 'en' ? 'Sync Offline' : 'இணைப்பு தோல்வி');
  }
}

async function clearAllFromCloud() {
  if (!savedGSheetUrl) return;
  updateDbStatus('syncing', currentLang === 'en' ? 'Syncing...' : 'ஒத்திசைக்கப்படுகிறது...');
  try {
    await fetch(savedGSheetUrl, {
      method: 'POST',
      mode: 'no-cors',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ action: 'clear_all' })
    });
    setTimeout(syncAllFromCloud, 1000);
  } catch (error) {
    console.error("Failed to clear Cloud DB:", error);
    updateDbStatus('disconnected', currentLang === 'en' ? 'Sync Offline' : 'இணைப்பு தோல்வி');
  }
}

function saveGSheetUrl() {
  const url = document.getElementById('gsheet-url-input').value.trim();
  if (url) {
    savedGSheetUrl = url;
    localStorage.setItem('app_gsheet_url', savedGSheetUrl);
    showToast(currentLang === 'en' ? 'Cloud database API link saved!' : 'கிளவுட் டேட்டாபேஸ் இணைப்பு சேமிக்கப்பட்டது!', 'success');
  }
}

async function fetchFromGSheetUrl() {
  const url = document.getElementById('gsheet-url-input').value.trim();
  if (!url) {
    showToast(currentLang === 'en' ? 'Please enter a valid Google Sheets Apps Script Web App URL!' : 'தயவுசெய்து செல்லுபடியாகும் கூகுள் ஆப்ஸ் ஸ்கிரிப்ட் வெப் ஆப் URL-ஐ உள்ளிடவும்!', 'warning');
    return;
  }

  saveGSheetUrl();
  document.getElementById('gsheet-modal').classList.add('hidden');
  await syncAllFromCloud();
  showToast(currentLang === 'en' ? 'Connected and synced with Cloud Database!' : 'கிளவுட் டேட்டாபேஸுடன் இணைக்கப்பட்டு ஒத்திசைக்கப்பட்டது!', 'success');
}

// --- Multi-Format Exporters (Excel, PDF, Word) ---

// 1. Export Excel (.csv / .xlsx compatible)
function exportToExcel() {
  if (mealLogs.length === 0) {
    showToast(currentLang === 'en' ? 'No data available to export!' : 'பதிவிறக்கம் செய்ய தரவு எதுவும் இல்லை!', 'warning');
    return;
  }

  const selectedMonthKey = document.getElementById('month-filter').value || getCurrentMonthKey();
  let monthLogs = mealLogs.filter(log => log.date.startsWith(selectedMonthKey));

  if (selectedPersonFilter !== 'ALL') {
    monthLogs = monthLogs.filter(log => log.personName.toLowerCase() === selectedPersonFilter.toLowerCase());
  }

  const headers = [
    translations[currentLang].thPerson,
    translations[currentLang].thDate,
    translations[currentLang].lblBreakfast,
    translations[currentLang].lblLunch,
    translations[currentLang].lblDinner,
    translations[currentLang].lblSnacks,
    translations[currentLang].thTotal,
    translations[currentLang].thNotes
  ];

  let csvContent = headers.join(',') + '\n';

  monthLogs.forEach(log => {
    const row = [
      `"${log.personName}"`,
      `"${log.date}"`,
      log.breakfast,
      log.lunch,
      log.dinner,
      log.snacks,
      log.total,
      `"${(log.notes || '').replace(/"/g, '""')}"`
    ];
    csvContent += row.join(',') + '\n';
  });

  const blob = new Blob(['\uFEFF' + csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  
  const link = document.createElement('a');
  link.setAttribute('href', url);
  link.setAttribute('download', `NutriTrack_Expenses_${selectedPersonFilter}_${selectedMonthKey}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);

  showToast(currentLang === 'en' ? 'Excel Sheet exported successfully!' : 'எக்செல் ஷீட் பதிவிறக்கம் செய்யப்பட்டது!', 'success');
}

// 2. Export / Print PDF Report (.pdf)
function exportToPDF() {
  showToast(currentLang === 'en' ? 'Preparing PDF Report...' : 'PDF அறிக்கை தயாரிக்கப்படுகிறது...', 'info');
  setTimeout(() => {
    window.print();
  }, 300);
}

// 3. Export Word Document (.doc)
function exportToWord() {
  if (mealLogs.length === 0) {
    showToast(currentLang === 'en' ? 'No data to export!' : 'தரவு இல்லை!', 'warning');
    return;
  }

  const selectedMonthKey = document.getElementById('month-filter').value || getCurrentMonthKey();
  let monthLogs = mealLogs.filter(log => log.date.startsWith(selectedMonthKey));

  if (selectedPersonFilter !== 'ALL') {
    monthLogs = monthLogs.filter(log => log.personName.toLowerCase() === selectedPersonFilter.toLowerCase());
  }

  const monthTotal = monthLogs.reduce((sum, i) => sum + i.total, 0);

  let docHTML = `
    <html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word' xmlns='http://www.w3.org/TR/REC-html40'>
    <head><meta charset='utf-8'><title>NutriTrack Pro Expense Report</title>
    <style>
      body { font-family: Arial, sans-serif; margin: 20px; }
      h1 { color: #4F46E5; border-bottom: 2px solid #4F46E5; padding-bottom: 5px; }
      table { width: 100%; border-collapse: collapse; margin-top: 15px; }
      th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
      th { background-color: #4F46E5; color: white; }
      .summary-box { margin-top: 20px; background: #f3f4f6; padding: 15px; border-radius: 5px; font-weight: bold; }
    </style>
    </head>
    <body>
      <h1>NutriTrack Pro - Meal Expense Report</h1>
      <p><b>Report Period:</b> ${selectedMonthKey}</p>
      <p><b>Filter:</b> ${selectedPersonFilter === 'ALL' ? 'All Members' : selectedPersonFilter}</p>
      
      <table>
        <thead>
          <tr>
            <th>Person</th>
            <th>Date</th>
            <th>Breakfast (₹)</th>
            <th>Lunch (₹)</th>
            <th>Dinner (₹)</th>
            <th>Snacks (₹)</th>
            <th>Total (₹)</th>
            <th>Notes</th>
          </tr>
        </thead>
        <tbody>
  `;

  monthLogs.forEach(log => {
    docHTML += `
      <tr>
        <td>${escapeHtml(log.personName)}</td>
        <td>${log.date}</td>
        <td>₹${log.breakfast}</td>
        <td>₹${log.lunch}</td>
        <td>₹${log.dinner}</td>
        <td>₹${log.snacks}</td>
        <td><b>₹${log.total}</b></td>
        <td>${escapeHtml(log.notes || '-')}</td>
      </tr>
    `;
  });

  docHTML += `
        </tbody>
      </table>

      <div class="summary-box">
        <p>Total Monthly Expenditure: ₹${monthTotal.toLocaleString('en-IN')}</p>
        <p>Total Statement Records: ${monthLogs.length}</p>
      </div>
    </body>
    </html>
  `;

  const blob = new Blob(['\uFEFF' + docHTML], { type: 'application/msword' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `NutriTrack_Report_${selectedPersonFilter}_${selectedMonthKey}.doc`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);

  showToast(currentLang === 'en' ? 'Word Document (.doc) exported!' : 'Word கோப்பு பதிவிறக்கம் செய்யப்பட்டது!', 'success');
}

// --- Load Multi-Person Demo Data ---
function loadMultiPersonDemoData(showNotification = true) {
  const currentMonth = getCurrentMonthKey();
  const year = currentMonth.slice(0, 4);
  const month = currentMonth.slice(5, 7);

  const people = ['Ramesh', 'Suresh', 'Priya'];
  mealLogs = [];
  let idCount = 1;

  for (let i = 1; i <= 15; i++) {
    const dayStr = String(i).padStart(2, '0');
    const dateStr = `${year}-${month}-${dayStr}`;

    people.forEach((person, pIdx) => {
      let b = 40 + (pIdx * 10) + (i % 3) * 10;
      let l = 100 + (pIdx * 20) + (i % 4) * 15;
      let d = 70 + (pIdx * 15) + (i % 2) * 10;
      let s = 25 + (i % 3) * 5;

      if (i % 5 === 0 && pIdx === 1) {
        b = 0; l = 0; d = 0; s = 0;
      }

      const total = b + l + d + s;

      mealLogs.push({
        id: `demo-${idCount++}`,
        personName: person,
        date: dateStr,
        breakfast: b,
        lunch: l,
        dinner: d,
        snacks: s,
        total: total,
        notes: total === 0 ? 'Fasting / Free Lunch' : `${person}'s meals`
      });
    });
  }

  saveLogsToStorage();
  updatePersonDatalists();
  populateMonthFilter();
  refreshDashboard();

  if (showNotification) {
    showToast(currentLang === 'en' ? 'Multi-person demo data loaded!' : 'மாதிரி உணவு தரவு ஏற்றப்பட்டது!', 'success');
  }
}

function clearAllData() {
  if (confirm(currentLang === 'en' ? 'Are you sure you want to clear all log history?' : 'அனைத்து செலவுப் பதிவுகளையும் அழிக்க விரும்புகிறீர்களா?')) {
    mealLogs = [];
    localStorage.removeItem('app_meal_logs');

    if (savedGSheetUrl) {
      clearAllFromCloud();
    }

    updatePersonDatalists();
    populateMonthFilter();
    refreshDashboard();
    showToast(currentLang === 'en' ? 'All data cleared!' : 'அனைத்து தரவும் அழிக்கப்பட்டது!', 'warning');
  }
}

function saveBudget() {
  const val = parseFloat(document.getElementById('input-budget-val').value);
  if (val > 0) {
    monthlyBudget = val;
    localStorage.setItem('app_budget', monthlyBudget);
    document.getElementById('budget-modal').classList.add('hidden');
    refreshDashboard();
    showToast(currentLang === 'en' ? 'Monthly budget updated!' : 'மாத பட்ஜெட் புதுப்பிக்கப்பட்டது!', 'success');
  }
}

function applyLanguage(lang) {
  const dict = translations[lang];

  document.getElementById('app-title').textContent = dict.appTitle;
  document.getElementById('app-subtitle').textContent = dict.appSubTitle;
  document.getElementById('lbl-today-total').textContent = dict.todayTotal;
  document.getElementById('lbl-month-total').textContent = dict.monthTotal;
  document.getElementById('lbl-daily-avg').textContent = dict.dailyAvg;
  document.getElementById('lbl-budget-status').textContent = dict.budgetStatus;
  
  document.getElementById('form-heading').textContent = dict.formHeading;
  document.getElementById('lbl-person-name').textContent = dict.lblPersonName;
  document.getElementById('lbl-date').textContent = dict.lblDate;
  document.getElementById('lbl-breakfast').textContent = dict.lblBreakfast;
  document.getElementById('lbl-lunch').textContent = dict.lblLunch;
  document.getElementById('lbl-dinner').textContent = dict.lblDinner;
  document.getElementById('lbl-snacks').textContent = dict.lblSnacks;
  document.getElementById('lbl-calculated-total').textContent = dict.calcTotal;
  document.getElementById('lbl-notes').textContent = dict.lblNotes;

  document.getElementById('btn-save-text').textContent = editingId ? dict.btnUpdate : dict.btnSave;
  document.getElementById('btn-clear-text').textContent = dict.btnClear;
  
  document.getElementById('person-summary-heading').textContent = dict.personSummaryHeading;
  document.getElementById('tools-heading').textContent = dict.toolsHeading;
  
  document.getElementById('chart-heading').textContent = dict.chartHeading;
  document.getElementById('lbl-chart-pie').textContent = dict.chartPie;
  document.getElementById('lbl-chart-bar').textContent = dict.chartBar;
  document.getElementById('lbl-chart-person').textContent = dict.chartPerson;

  document.getElementById('history-heading').textContent = dict.historyHeading;
  document.getElementById('lbl-month-filter').textContent = dict.monthFilter;
  document.getElementById('search-input').placeholder = dict.searchPlaceholder;

  document.getElementById('th-person').textContent = dict.thPerson;
  document.getElementById('th-date').textContent = dict.thDate;
  document.getElementById('th-breakfast').textContent = dict.thBreakfast;
  document.getElementById('th-lunch').textContent = dict.thLunch;
  document.getElementById('th-dinner').textContent = dict.thDinner;
  document.getElementById('th-snacks').textContent = dict.thSnacks;
  document.getElementById('th-total').textContent = dict.thTotal;
  document.getElementById('th-notes').textContent = dict.thNotes;

  document.getElementById('empty-msg').textContent = dict.emptyMsg;
  document.getElementById('footer-text').textContent = dict.footerText;

  document.getElementById('modal-budget-title').textContent = dict.budgetTitle;
  document.getElementById('modal-budget-desc').textContent = dict.budgetDesc;
  document.getElementById('btn-save-budget').textContent = dict.btnSaveBudget;
  document.getElementById('btn-close-budget').textContent = dict.btnCloseBudget;
}

function formatDateDisplay(dateStr) {
  if (!dateStr) return '';
  const parts = dateStr.split('-');
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

function escapeHtml(str) {
  return (str || '').replace(/[&<>'"]/g, 
    tag => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;' }[tag] || tag)
  );
}

function showToast(message, type = 'success') {
  const container = document.getElementById('toast-container');
  const toast = document.createElement('div');
  toast.className = `toast toast-${type}`;
  toast.textContent = message;

  container.appendChild(toast);

  setTimeout(() => {
    toast.style.opacity = '0';
    setTimeout(() => toast.remove(), 300);
  }, 2500);
}
