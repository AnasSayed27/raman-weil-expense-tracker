/* Raman & Weil — Employee Expenditure Tracker (Interactive Prototype)
   Frontend-only static application with localStorage persistence & SheetJS Excel I/O */

(function () {
  'use strict';

  const STORAGE_KEY = 'rw_expense_tracker_demo_v1';

  const BANDS = ['B01', 'B02', 'B03', 'B04'];
  const GRADES = ['Grade 1', 'Grade 2', 'Grade 3', 'Grade 4', 'Grade 5', 'Grade 6'];
  const GUEST_CATEGORY = 'Guest / Special Expenditure';

  const STANDARD_CATEGORIES = [
    'Local Conveyance',
    'Domestic Travel – Air',
    'International Travel – Air',
    'Hotel Accommodation',
    'Daily Allowance (DA)',
    'Taxi & Cab Expenses',
    'Mileage Reimbursement',
    'Railway & Bus Fare',
    'Visa & Travel Documentation',
    'Travel Insurance'
  ];

  // -------------------- Utilities --------------------

  function todayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function daysAgoISO(n) {
    const d = new Date();
    d.setDate(d.getDate() - n);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function nowTimestamp() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    const hh = String(d.getHours()).padStart(2, '0');
    const mm = String(d.getMinutes()).padStart(2, '0');
    const ss = String(d.getSeconds()).padStart(2, '0');
    return `${y}-${m}-${day} ${hh}:${mm}:${ss}`;
  }

  function formatNum(val) {
    const n = Number(val || 0);
    return n.toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function formatINR(val) {
    if (val === null || val === undefined || val === '') return '—';
    return '₹' + formatNum(val);
  }

  function esc(str) {
    if (str === null || str === undefined) return '';
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function showToast(message, type = 'info') {
    const root = document.getElementById('toast-root');
    if (!root) return;
    const el = document.createElement('div');
    el.className = `toast-item ${type === 'error' ? 'toast-error' : type === 'success' ? 'toast-success' : ''}`;
    el.textContent = message;
    root.appendChild(el);
    setTimeout(() => {
      el.remove();
    }, 3800);
  }

  function levelLabel(lvl) {
    if (lvl === 'L1') return 'L1 Director';
    if (lvl === 'L2') return 'L2 VP / Manager';
    if (lvl === 'L3') return 'L3 DGM / Manager';
    return 'L4 Staff';
  }

  function formatDDMMYYYY(iso) {
    if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || '';
    const [y, m, d] = iso.split('-');
    return `${d}-${m}-${y}`;
  }

  function initTomSelect(el, opts = {}) {
    if (!el || typeof TomSelect === 'undefined') return null;
    if (el.tomselect) {
      el.tomselect.destroy();
    }
    const isMulti = el.hasAttribute('multiple');
    const ts = new TomSelect(el, {
      create: false,
      persist: false,
      allowEmptyOption: true,
      openOnFocus: true,
      dropdownParent: 'body',
      plugins: isMulti ? ['remove_button'] : [],
      score: function (search) {
        const q = (search || '').trim().toLowerCase();
        return function (item) {
          if (!q) return 1;
          const t = (item.text || '').toLowerCase();
          if (t.startsWith(q)) return 1000;
          if (t.includes(q)) return 100;
          return 0;
        };
      },
      sortField: [
        { field: '$score', direction: 'desc' },
        { field: 'text', direction: 'asc' }
      ],
      render: {
        no_results: function () {
          return '<div class="no-results px-2.5 py-2 text-xs text-slate-500">No matching options found</div>';
        }
      },
      ...opts
    });
    if (opts.compact && ts.wrapper) {
      ts.wrapper.classList.add('compact-ts');
    }
    if (opts.topbar && ts.wrapper) {
      ts.wrapper.classList.add('topbar-ts');
    }
    return ts;
  }

  function initAllSelects(rootEl = document) {
    if (!rootEl) return;
    rootEl.querySelectorAll('select').forEach((sel) => {
      if (sel.id === 'role-switcher') return;
      if (sel.id === 'inp-co-employees') return; // initialized with custom onChange
      initTomSelect(sel, { compact: sel.classList.contains('rw-inline-select') });
    });
  }

  function initFlatpickr(el, opts = {}) {
    if (!el || typeof flatpickr === 'undefined') return null;
    if (el._flatpickr) {
      el._flatpickr.destroy();
    }
    return flatpickr(el, {
      dateFormat: 'Y-m-d',
      altInput: true,
      altFormat: 'd-m-Y',
      allowInput: false,
      ...opts
    });
  }

  // -------------------- Seed Data --------------------

  function buildPolicyMatrix() {
    // Monotonic caps: B01 >= B02 >= B03 >= B04, Grade 1 >= Grade 2 >= ... >= Grade 6
    const baseGrade1 = {
      'Local Conveyance': { B01: 1500, B02: 1200, B03: 900, B04: 650 },
      'Domestic Travel – Air': { B01: 18000, B02: 14000, B03: 10000, B04: 7500 },
      'International Travel – Air': { B01: 95000, B02: 75000, B03: 55000, B04: 40000 },
      'Hotel Accommodation': { B01: 9000, B02: 6500, B03: 4550, B04: 3500 },
      'Daily Allowance (DA)': { B01: 2500, B02: 1900, B03: 1400, B04: 1000 },
      'Taxi & Cab Expenses': { B01: 2200, B02: 1700, B03: 1300, B04: 1000 },
      'Mileage Reimbursement': { B01: 2000, B02: 1600, B03: 1200, B04: 900 },
      'Railway & Bus Fare': { B01: 4500, B02: 3500, B03: 2500, B04: 1800 },
      'Visa & Travel Documentation': { B01: 15000, B02: 12000, B03: 9000, B04: 7000 },
      'Travel Insurance': { B01: 5000, B02: 4000, B03: 3000, B04: 2200 }
    };
    const gradeFactors = {
      'Grade 1': 1.0,
      'Grade 2': 0.85,
      'Grade 3': 0.72,
      'Grade 4': 0.60,
      'Grade 5': 0.50,
      'Grade 6': 0.42
    };
    const matrix = {};
    for (const band of BANDS) {
      matrix[band] = {};
      for (const grade of GRADES) {
        matrix[band][grade] = {};
        const factor = gradeFactors[grade];
        for (const cat of STANDARD_CATEGORIES) {
          const raw = baseGrade1[cat][band] * factor;
          // Round to nearest 50 for clean INR figures
          matrix[band][grade][cat] = Math.round(raw / 50) * 50;
        }
      }
    }
    return matrix;
  }

  function createInitialState() {
    const employees = [
      { empCode: '5201', name: 'Ishwar Behera', roleTitle: 'Sr. Executive', level: 'L4', band: 'B04', managerCode: '4435', active: true },
      { empCode: '5202', name: 'Amit Verma', roleTitle: 'Field Executive', level: 'L4', band: 'B03', managerCode: '4435', active: true },
      { empCode: '4435', name: 'Satish Kshatriya', roleTitle: 'DGM', level: 'L3', band: 'B03', managerCode: '3423', active: true },
      { empCode: '3423', name: 'Rajesh Menon', roleTitle: 'VP Sales', level: 'L2', band: 'B02', managerCode: '2898', active: true },
      { empCode: '2898', name: 'Vikram Joshi', roleTitle: 'Director', level: 'L1', band: 'B01', managerCode: '', active: true }
    ];

    const cities = [
      { name: 'Mumbai', grade: 'Grade 1' },
      { name: 'Delhi', grade: 'Grade 1' },
      { name: 'Bengaluru', grade: 'Grade 1' },
      { name: 'Chennai', grade: 'Grade 1' },
      { name: 'Hyderabad', grade: 'Grade 1' },
      { name: 'Kolkata', grade: 'Grade 1' },
      { name: 'Pune', grade: 'Grade 1' },
      { name: 'Ahmedabad', grade: 'Grade 2' },
      { name: 'Jaipur', grade: 'Grade 2' },
      { name: 'Lucknow', grade: 'Grade 2' },
      { name: 'Kochi', grade: 'Grade 2' },
      { name: 'Nagpur', grade: 'Grade 2' },
      { name: 'Nashik', grade: 'Grade 3' },
      { name: 'Vadodara', grade: 'Grade 3' },
      { name: 'Indore', grade: 'Grade 3' },
      { name: 'Coimbatore', grade: 'Grade 3' },
      { name: 'Panaji', grade: 'Grade 4' },
      { name: 'Ajmer', grade: 'Grade 4' },
      { name: 'Latur', grade: 'Grade 4' },
      { name: 'Ahmednagar', grade: 'Grade 5' },
      { name: 'Itanagar', grade: 'Grade 5' },
      { name: 'Aligarh', grade: 'Grade 6' },
      { name: 'Bareilly', grade: 'Grade 6' }
    ];

    const categories = [...STANDARD_CATEGORIES, GUEST_CATEGORY];
    const policyMatrix = buildPolicyMatrix();
    const settings = {
      receiptThreshold: 500,
      escalationTier1: 5000,
      escalationTier2: 15000,
      cutoffDays: 30
    };

    const claims = [
      {
        id: 'CLM-1001',
        submitterCode: '5201',
        date: daysAgoISO(6),
        city: 'Pune',
        cityGrade: 'Grade 1',
        category: 'Local Conveyance',
        claimedAmount: 420,
        policyLimit: 650,
        isOverLimit: false,
        isGuest: false,
        guestName: '',
        businessReason: '',
        coEmployees: [],
        remarks: 'Client visits across Hinjewadi & Pimpri',
        receipt: null,
        status: 'Pending',
        approvedAmount: null,
        cappedAmount: null,
        duplicateOf: [],
        approvalChain: [
          { empCode: '4435', level: 'L3', status: 'Pending', decidedAt: '', note: '', approvedAmount: null }
        ],
        managerNote: '',
        createdAt: `${daysAgoISO(6)} 10:15:00`
      },
      {
        id: 'CLM-1002',
        submitterCode: '5201',
        date: daysAgoISO(5),
        city: 'Mumbai',
        cityGrade: 'Grade 1',
        category: 'Hotel Accommodation',
        claimedAmount: 4200,
        policyLimit: 3500,
        isOverLimit: true,
        isGuest: false,
        guestName: '',
        businessReason: '',
        coEmployees: [],
        remarks: 'Overnight stay near Andheri hospital cluster',
        receipt: { name: 'andheri_hotel_bill.pdf', type: 'application/pdf', size: 245000, dataUrl: '' },
        status: 'Pending',
        approvedAmount: null,
        cappedAmount: null,
        duplicateOf: [],
        approvalChain: [
          { empCode: '4435', level: 'L3', status: 'Pending', decidedAt: '', note: '', approvedAmount: null }
        ],
        managerNote: '',
        createdAt: `${daysAgoISO(5)} 18:40:00`
      },
      {
        id: 'CLM-1003',
        submitterCode: '5201',
        date: daysAgoISO(4),
        city: 'Bengaluru',
        cityGrade: 'Grade 1',
        category: 'Domestic Travel – Air',
        claimedAmount: 8400,
        policyLimit: 7500,
        isOverLimit: true,
        isGuest: false,
        guestName: '',
        businessReason: '',
        coEmployees: [],
        remarks: 'Urgent return flight for distributor review',
        receipt: { name: 'indigo_blr_ticket.pdf', type: 'application/pdf', size: 312000, dataUrl: '' },
        status: 'Pending',
        approvedAmount: null,
        cappedAmount: null,
        duplicateOf: [],
        approvalChain: [
          { empCode: '3423', level: 'L2', status: 'Pending', decidedAt: '', note: '', approvedAmount: null },
          { empCode: '4435', level: 'L3', status: 'Pending', decidedAt: '', note: '', approvedAmount: null }
        ],
        managerNote: '',
        createdAt: `${daysAgoISO(4)} 14:22:00`
      },
      {
        id: 'CLM-1004',
        submitterCode: '5201',
        date: daysAgoISO(3),
        city: 'Mumbai',
        cityGrade: 'Grade 1',
        category: GUEST_CATEGORY,
        claimedAmount: 18500,
        policyLimit: null,
        isOverLimit: false,
        isGuest: true,
        guestName: 'Dr. R. Mehta',
        businessReason: 'Hospital distributor dinner',
        coEmployees: [],
        remarks: 'Annual key account relationship dinner',
        receipt: { name: 'taj_dinner_invoice.jpg', type: 'image/jpeg', size: 540000, dataUrl: '' },
        status: 'Pending',
        approvedAmount: null,
        cappedAmount: null,
        duplicateOf: [],
        approvalChain: [
          { empCode: '2898', level: 'L1', status: 'Pending', decidedAt: '', note: '', approvedAmount: null },
          { empCode: '3423', level: 'L2', status: 'Pending', decidedAt: '', note: '', approvedAmount: null },
          { empCode: '4435', level: 'L3', status: 'Pending', decidedAt: '', note: '', approvedAmount: null }
        ],
        managerNote: '',
        createdAt: `${daysAgoISO(3)} 21:05:00`
      },
      {
        id: 'CLM-1005',
        submitterCode: '5201',
        date: daysAgoISO(2),
        city: 'Mumbai',
        cityGrade: 'Grade 1',
        category: 'Taxi & Cab Expenses',
        claimedAmount: 850,
        policyLimit: 1000,
        isOverLimit: false,
        isGuest: false,
        guestName: '',
        businessReason: '',
        coEmployees: [],
        remarks: 'Airport to Nariman Point cab',
        receipt: { name: 'uber_receipt_01.png', type: 'image/png', size: 120000, dataUrl: '' },
        status: 'Pending',
        approvedAmount: null,
        cappedAmount: null,
        duplicateOf: ['CLM-1006'],
        approvalChain: [
          { empCode: '4435', level: 'L3', status: 'Pending', decidedAt: '', note: '', approvedAmount: null }
        ],
        managerNote: '',
        createdAt: `${daysAgoISO(2)} 11:10:00`
      },
      {
        id: 'CLM-1006',
        submitterCode: '5201',
        date: daysAgoISO(2),
        city: 'Mumbai',
        cityGrade: 'Grade 1',
        category: 'Taxi & Cab Expenses',
        claimedAmount: 850,
        policyLimit: 1000,
        isOverLimit: false,
        isGuest: false,
        guestName: '',
        businessReason: '',
        coEmployees: [],
        remarks: 'Cab fare to distributor office',
        receipt: { name: 'uber_receipt_02.png', type: 'image/png', size: 118000, dataUrl: '' },
        status: 'Pending',
        approvedAmount: null,
        cappedAmount: null,
        duplicateOf: ['CLM-1005'],
        approvalChain: [
          { empCode: '4435', level: 'L3', status: 'Pending', decidedAt: '', note: '', approvedAmount: null }
        ],
        managerNote: '',
        createdAt: `${daysAgoISO(2)} 11:14:00`
      },
      {
        id: 'CLM-1007',
        submitterCode: '5202',
        date: daysAgoISO(8),
        city: 'Delhi',
        cityGrade: 'Grade 1',
        category: 'Daily Allowance (DA)',
        claimedAmount: 1200,
        policyLimit: 1400,
        isOverLimit: false,
        isGuest: false,
        guestName: '',
        businessReason: '',
        coEmployees: [],
        remarks: 'Full-day field coverage in South Delhi',
        receipt: null,
        status: 'Approved',
        approvedAmount: 1200,
        cappedAmount: null,
        duplicateOf: [],
        approvalChain: [
          { empCode: '4435', level: 'L3', status: 'Approved', decidedAt: `${daysAgoISO(7)} 16:00:00`, note: 'Verified field log', approvedAmount: 1200 }
        ],
        managerNote: 'Verified field log',
        createdAt: `${daysAgoISO(8)} 19:00:00`
      },
      {
        id: 'CLM-1008',
        submitterCode: '5202',
        date: daysAgoISO(7),
        city: 'Mumbai',
        cityGrade: 'Grade 1',
        category: 'Hotel Accommodation',
        claimedAmount: 5200,
        policyLimit: 4550,
        isOverLimit: true,
        isGuest: false,
        guestName: '',
        businessReason: '',
        coEmployees: [],
        remarks: 'Conference hotel stay',
        receipt: { name: 'mumbai_stay_inv.pdf', type: 'application/pdf', size: 280000, dataUrl: '' },
        status: 'Approved as per Rule',
        approvedAmount: 4550,
        cappedAmount: 4550,
        duplicateOf: [],
        approvalChain: [
          { empCode: '3423', level: 'L2', status: 'Approved as per Rule', decidedAt: `${daysAgoISO(6)} 11:30:00`, note: 'Capped to B03 Mumbai limit', approvedAmount: 4550 },
          { empCode: '4435', level: 'L3', status: 'Approved as per Rule', decidedAt: `${daysAgoISO(6)} 15:20:00`, note: 'Confirmed rule cap', approvedAmount: 4550 }
        ],
        managerNote: 'Confirmed rule cap',
        createdAt: `${daysAgoISO(7)} 20:15:00`
      }
    ];

    const notifications = [
      { id: 'NTF-1', recipient: '4435', message: 'CLM-1001 (₹420.00) from 5201 Ishwar Behera awaits your approval.', read: false, createdAt: `${daysAgoISO(6)} 10:15:00` },
      { id: 'NTF-2', recipient: '4435', message: 'CLM-1002 (₹4,200.00 — Over Limit) from 5201 Ishwar Behera awaits your review.', read: false, createdAt: `${daysAgoISO(5)} 18:40:00` },
      { id: 'NTF-3', recipient: '4435', message: 'Duplicate alert: CLM-1005 and CLM-1006 (₹850.00 Taxi & Cab) match date and amount.', read: false, createdAt: `${daysAgoISO(2)} 11:14:00` },
      { id: 'NTF-4', recipient: '3423', message: 'Escalated claim CLM-1003 (₹8,400.00) from 5201 Ishwar Behera awaits L2 approval first.', read: false, createdAt: `${daysAgoISO(4)} 14:22:00` },
      { id: 'NTF-5', recipient: '2898', message: 'Guest Claim CLM-1004 (₹18,500.00 — Dr. R. Mehta) awaits L1 Director approval first.', read: false, createdAt: `${daysAgoISO(3)} 21:05:00` },
      { id: 'NTF-6', recipient: '5202', message: 'CLM-1008 was Approved as per Rule for ₹4,550.00.', read: false, createdAt: `${daysAgoISO(6)} 15:20:00` }
    ];

    const auditLog = [
      { id: 'AUD-101', timestamp: `${daysAgoISO(8)} 19:00:00`, actor: '5202 Amit Verma', action: 'Claim Submitted', entityId: 'CLM-1007', details: 'Daily Allowance (DA), Delhi, ₹1,200.00 (Within Limit)' },
      { id: 'AUD-102', timestamp: `${daysAgoISO(7)} 16:00:00`, actor: '4435 Satish Kshatriya', action: 'Claim Approved', entityId: 'CLM-1007', details: 'Approved ₹1,200.00 (Before: Pending -> After: Approved)' },
      { id: 'AUD-103', timestamp: `${daysAgoISO(7)} 20:15:00`, actor: '5202 Amit Verma', action: 'Claim Submitted', entityId: 'CLM-1008', details: 'Hotel Accommodation, Mumbai, ₹5,200.00 (Over Limit; Cap ₹4,550.00)' },
      { id: 'AUD-104', timestamp: `${daysAgoISO(6)} 11:30:00`, actor: '3423 Rajesh Menon', action: 'Approved as per Rule', entityId: 'CLM-1008', details: 'L2 capped payout at ₹4,550.00 (Claimed ₹5,200.00)' },
      { id: 'AUD-105', timestamp: `${daysAgoISO(6)} 15:20:00`, actor: '4435 Satish Kshatriya', action: 'Approved as per Rule', entityId: 'CLM-1008', details: 'L3 finalized payout at ₹4,550.00' },
      { id: 'AUD-106', timestamp: `${daysAgoISO(3)} 21:05:00`, actor: '5201 Ishwar Behera', action: 'Guest Claim Submitted', entityId: 'CLM-1004', details: 'Dr. R. Mehta — Hospital distributor dinner, ₹18,500.00 (Escalated to L1 -> L2 -> L3)' },
      { id: 'AUD-107', timestamp: `${daysAgoISO(2)} 11:14:00`, actor: 'System', action: 'Duplicate Flag Raised', entityId: 'CLM-1006', details: 'Matched CLM-1005 on Date, Category (Taxi & Cab Expenses), and ₹850.00' }
    ];

    return {
      activeRole: '5201',
      nextClaimNum: 1009,
      nextAuditNum: 108,
      nextNotifNum: 7,
      employees,
      cities,
      categories,
      policyMatrix,
      settings,
      claims,
      notifications,
      auditLog
    };
  }

  // -------------------- State Management --------------------

  let state = loadState();

  const uiState = {
    managerMainTab: 'team', // 'team' | 'own'
    managerSubTab: 'standard', // 'standard' | 'guest'
    managerFilter: 'actionable', // 'actionable' | 'all' | 'finalized'
    adminTab: 'emp', // 'emp' | 'cities' | 'limits' | 'settings' | 'import' | 'audit' | 'export'
    empHistoryFilterStatus: 'ALL',
    empHistoryFilterCategory: 'ALL',
    empHistorySortField: 'date',
    empHistorySortDir: 'desc',
    selectedCoEmployees: [],
    coEmpMenuOpen: false,
    pendingReceipt: null,
    limitFilterBand: 'B04',
    limitFilterGrade: 'Grade 1',
    exportDateFrom: daysAgoISO(30),
    exportDateTo: todayISO(),
    exportBand: 'ALL',
    exportEmp: 'ALL',
    importErrors: null,
    importSuccessMsg: ''
  };

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && parsed.employees && parsed.claims) {
          return parsed;
        }
      }
    } catch (e) {
      // Fallback to fresh state
    }
    const fresh = createInitialState();
    saveState(fresh);
    return fresh;
  }

  function saveState(target = state) {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(target));
    } catch (e) {
      // Ignore storage quota errors in demo
    }
  }

  function resetDemoData() {
    state = createInitialState();
    uiState.selectedCoEmployees = [];
    uiState.pendingReceipt = null;
    uiState.importErrors = null;
    uiState.importSuccessMsg = '';
    saveState();
    syncRoleSwitcher();
    render();
    showToast('Demo data restored to initial seeded state.', 'success');
  }

  // -------------------- Domain Helpers --------------------

  function getEmployee(empCode) {
    return state.employees.find((e) => e.empCode === empCode) || null;
  }

  function getCity(cityName) {
    return state.cities.find((c) => c.name === cityName) || null;
  }

  function getMatrixLimit(band, grade, category) {
    if (category === GUEST_CATEGORY) return null;
    return state.policyMatrix?.[band]?.[grade]?.[category] ?? 0;
  }

  function computePolicyLimit(submitterCode, coEmpCodes, cityName, category) {
    if (category === GUEST_CATEGORY) return null;
    const city = getCity(cityName);
    if (!city) return 0;
    const codes = [submitterCode, ...(coEmpCodes || [])];
    let total = 0;
    for (const code of codes) {
      const emp = getEmployee(code);
      if (emp) {
        total += getMatrixLimit(emp.band, city.grade, category);
      }
    }
    return total;
  }

  function getManagerChain(empCode) {
    const chain = [];
    const seen = new Set([empCode]);
    let curr = getEmployee(empCode);
    while (curr && curr.managerCode && !seen.has(curr.managerCode)) {
      seen.add(curr.managerCode);
      const mgr = getEmployee(curr.managerCode);
      if (!mgr) break;
      chain.push(mgr);
      curr = mgr;
    }
    return chain;
  }

  function buildApprovalChain(submitterCode, amount) {
    const upward = getManagerChain(submitterCode); // [immediate, next, top]
    if (upward.length === 0) return [];
    let stepsNeeded = 1;
    if (amount > state.settings.escalationTier2) {
      stepsNeeded = 3;
    } else if (amount > state.settings.escalationTier1) {
      stepsNeeded = 2;
    }
    const selected = upward.slice(0, Math.min(stepsNeeded, upward.length));
    // Top-down cascade: highest manager acts first
    selected.reverse();
    return selected.map((m) => ({
      empCode: m.empCode,
      level: m.level,
      status: 'Pending',
      decidedAt: '',
      note: '',
      approvedAmount: null
    }));
  }

  function getActiveStep(claim) {
    if (claim.status !== 'Pending') return null;
    return claim.approvalChain.find((s) => s.status === 'Pending') || null;
  }

  function addAudit(actor, action, entityId, details) {
    const id = `AUD-${state.nextAuditNum++}`;
    state.auditLog.unshift({
      id,
      timestamp: nowTimestamp(),
      actor,
      action,
      entityId,
      details
    });
  }

  function addNotification(recipient, message) {
    const id = `NTF-${state.nextNotifNum++}`;
    state.notifications.unshift({
      id,
      recipient,
      message,
      read: false,
      createdAt: nowTimestamp()
    });
  }

  function detectDuplicatesForClaim(newClaim) {
    const newCovered = new Set([newClaim.submitterCode, ...(newClaim.coEmployees || [])]);
    const matchedIds = [];
    for (const c of state.claims) {
      if (c.id === newClaim.id) continue;
      if (c.status === 'Rejected') continue;
      if (
        c.date === newClaim.date &&
        Number(c.claimedAmount) === Number(newClaim.claimedAmount) &&
        c.category === newClaim.category
      ) {
        const existingCovered = [c.submitterCode, ...(c.coEmployees || [])];
        const overlaps = existingCovered.some((code) => newCovered.has(code));
        if (overlaps) {
          matchedIds.push(c.id);
          if (!c.duplicateOf.includes(newClaim.id)) {
            c.duplicateOf.push(newClaim.id);
          }
        }
      }
    }
    newClaim.duplicateOf = matchedIds;
    if (matchedIds.length > 0) {
      addAudit(
        'System',
        'Duplicate Flag Raised',
        newClaim.id,
        `Matched ${matchedIds.join(', ')} on Date (${newClaim.date}), Category (${newClaim.category}), and ${formatINR(newClaim.claimedAmount)}`
      );
    }
  }

  // -------------------- Modals --------------------

  function closeModal() {
    const root = document.getElementById('modal-root');
    if (root) root.innerHTML = '';
  }

  function openModal(html, large = false) {
    const root = document.getElementById('modal-root');
    if (!root) return;
    root.innerHTML = `
      <div class="modal-backdrop" id="modal-backdrop">
        <div class="modal-card ${large ? 'modal-card-lg' : ''}" role="dialog" aria-modal="true">
          ${html}
        </div>
      </div>
    `;
    document.getElementById('modal-backdrop').addEventListener('click', (e) => {
      if (e.target.id === 'modal-backdrop') closeModal();
    });
  }

  function openPreviewLoginModal() {
    openModal(`
      <div class="px-5 py-4 border-b border-slate-200 flex items-center justify-between bg-slate-50 rounded-t-md">
        <div>
          <h3 class="text-sm font-bold text-slate-900">Sign In — Raman &amp; Weil Expenditure Tracker</h3>
          <p class="text-xs text-slate-500">Login Screen Preview (In this demo, use the top Role Switcher for instant access)</p>
        </div>
        <button type="button" class="text-slate-400 hover:text-slate-700 text-lg font-bold" onclick="window.__rwCloseModal()">&times;</button>
      </div>
      <form id="login-preview-form" class="p-5 space-y-3">
        <div>
          <label class="block text-xs font-semibold text-slate-700 mb-1">Employee Code</label>
          <input type="text" id="login-emp-code" class="rw-input" placeholder="e.g. 5201, 4435, 3423, 2898, or ADMIN" value="5201" required />
        </div>
        <div>
          <label class="block text-xs font-semibold text-slate-700 mb-1">Password</label>
          <input type="password" id="login-password" class="rw-input" placeholder="Enter password" value="demo1234" required />
        </div>
        <div id="login-preview-error" class="hidden text-xs text-red-600 bg-red-50 border border-red-200 rounded p-2"></div>
        <div class="flex items-center justify-between pt-2">
          <span class="text-[11px] text-slate-500">Demo accepts any active Emp Code + any password</span>
          <div class="flex gap-2">
            <button type="button" class="btn btn-secondary" onclick="window.__rwCloseModal()">Cancel</button>
            <button type="submit" class="btn btn-primary">Sign In</button>
          </div>
        </div>
      </form>
    `);

    document.getElementById('login-preview-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const code = document.getElementById('login-emp-code').value.trim().toUpperCase();
      const errEl = document.getElementById('login-preview-error');
      if (code === 'ADMIN') {
        state.activeRole = 'ADMIN';
        saveState();
        syncRoleSwitcher();
        closeModal();
        render();
        showToast('Signed in as Finance & Policy Admin', 'success');
        return;
      }
      const emp = getEmployee(code);
      if (!emp || !emp.active) {
        errEl.textContent = 'Invalid Employee Code or account is inactive.';
        errEl.classList.remove('hidden');
        return;
      }
      state.activeRole = emp.empCode;
      saveState();
      syncRoleSwitcher();
      closeModal();
      render();
      showToast(`Signed in as ${emp.empCode} ${emp.name}`, 'success');
    });
  }

  function openReceiptModal(claimId) {
    const claim = state.claims.find((c) => c.id === claimId);
    if (!claim || !claim.receipt) return;
    const r = claim.receipt;
    const sizeKB = Math.round((r.size || 0) / 1024);
    let previewHtml = '';
    if (r.dataUrl && r.type.startsWith('image/')) {
      previewHtml = `<img src="${r.dataUrl}" alt="${esc(r.name)}" class="max-h-80 mx-auto border border-slate-200 rounded" />`;
    } else if (r.dataUrl && r.type === 'application/pdf') {
      previewHtml = `<iframe src="${r.dataUrl}" class="w-full h-80 border border-slate-200 rounded"></iframe>`;
    } else {
      previewHtml = `
        <div class="border border-dashed border-slate-300 rounded p-6 bg-slate-50 text-center">
          <div class="text-xs font-semibold text-slate-700 mb-1">Attached Receipt Document</div>
          <div class="text-sm font-bold text-slate-900">${esc(r.name)}</div>
          <div class="text-xs text-slate-500 mt-1">Type: ${esc(r.type || 'Document')} &bull; Size: ${sizeKB} KB</div>
          <p class="text-[11px] text-slate-400 mt-3">(Seeded demo attachment preview — upload a live JPG/PNG/PDF on a new claim to view inline)</p>
        </div>
      `;
    }
    openModal(`
      <div class="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50 rounded-t-md">
        <h3 class="text-sm font-bold text-slate-900">Receipt Preview — ${esc(claim.id)}</h3>
        <button type="button" class="text-slate-400 hover:text-slate-700 text-lg font-bold" onclick="window.__rwCloseModal()">&times;</button>
      </div>
      <div class="p-5">${previewHtml}</div>
      <div class="px-5 py-3 border-t border-slate-200 flex justify-end bg-slate-50 rounded-b-md">
        <button type="button" class="btn btn-secondary" onclick="window.__rwCloseModal()">Close</button>
      </div>
    `, true);
  }

  function openDuplicateModal(claimId) {
    const claim = state.claims.find((c) => c.id === claimId);
    if (!claim) return;
    const related = (claim.duplicateOf || [])
      .map((id) => state.claims.find((c) => c.id === id))
      .filter(Boolean);
    const all = [claim, ...related];

    const rows = all.map((c) => {
      const emp = getEmployee(c.submitterCode);
      return `
        <tr>
          <td class="col-text font-semibold">${esc(c.id)}</td>
          <td class="col-text">${esc(c.submitterCode)} ${esc(emp ? emp.name : '')}</td>
          <td class="col-text">${esc(c.date)}</td>
          <td class="col-text">${esc(c.category)}</td>
          <td class="col-num">${formatINR(c.claimedAmount)}</td>
          <td class="col-text">${renderStatusBadge(c)}</td>
        </tr>
      `;
    }).join('');

    openModal(`
      <div class="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-red-50 rounded-t-md">
        <h3 class="text-sm font-bold text-red-900">Potential Duplicate Comparison</h3>
        <button type="button" class="text-slate-400 hover:text-slate-700 text-lg font-bold" onclick="window.__rwCloseModal()">&times;</button>
      </div>
      <div class="p-5 space-y-3">
        <p class="text-xs text-slate-600">
          These claims share the same <strong>Expense Date</strong>, <strong>Category</strong>, and <strong>Amount</strong> with overlapping covered employees.
        </p>
        <div class="excel-table-wrap">
          <table class="excel-table">
            <thead>
              <tr>
                <th class="col-text">Claim ID</th>
                <th class="col-text">Submitter</th>
                <th class="col-text">Date</th>
                <th class="col-text">Category</th>
                <th class="col-num">Amount</th>
                <th class="col-text">Status</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>
        </div>
      </div>
      <div class="px-5 py-3 border-t border-slate-200 flex justify-end bg-slate-50 rounded-b-md">
        <button type="button" class="btn btn-secondary" onclick="window.__rwCloseModal()">Close</button>
      </div>
    `, true);
  }

  // -------------------- Badge Renderers --------------------

  function renderStatusBadge(claim) {
    if (claim.status === 'Approved') {
      return '<span class="badge badge-approved">Approved</span>';
    }
    if (claim.status === 'Approved as per Rule') {
      return '<span class="badge badge-rule">Approved as per Rule</span>';
    }
    if (claim.status === 'Rejected') {
      return '<span class="badge badge-rejected">Rejected</span>';
    }
    const active = getActiveStep(claim);
    if (active) {
      return `<span class="badge badge-pending">Pending (${esc(active.level)} — ${esc(active.empCode)})</span>`;
    }
    return '<span class="badge badge-pending">Pending</span>';
  }

  function renderCoveredColumn(claim) {
    if (claim.isGuest) {
      return `<div class="font-semibold text-purple-900">${esc(claim.guestName)}</div><div class="text-[11px] text-slate-600">${esc(claim.businessReason)}</div>`;
    }
    const sub = getEmployee(claim.submitterCode);
    const coList = (claim.coEmployees || []).map((code) => {
      const e = getEmployee(code);
      return `${code} ${e ? e.name : ''}`;
    });
    if (coList.length === 0) {
      return `${esc(claim.submitterCode)} ${esc(sub ? sub.name : '')}`;
    }
    return `<div>${esc(claim.submitterCode)} ${esc(sub ? sub.name : '')}</div><div class="text-[11px] text-blue-700">+ Group: ${esc(coList.join(', '))}</div>`;
  }

  // -------------------- Notifications --------------------

  function renderNotifications() {
    const role = state.activeRole;
    const myNotifs = state.notifications.filter((n) => n.recipient === role);
    const unreadCount = myNotifs.filter((n) => !n.read).length;

    const badge = document.getElementById('notif-badge');
    if (badge) {
      if (unreadCount > 0) {
        badge.textContent = String(unreadCount);
        badge.classList.remove('hidden');
      } else {
        badge.classList.add('hidden');
      }
    }

    const popover = document.getElementById('notif-popover');
    if (!popover || popover.classList.contains('hidden')) return;

    const itemsHtml = myNotifs.length === 0
      ? '<div class="p-4 text-xs text-slate-500 text-center">No alerts for this role.</div>'
      : myNotifs.slice(0, 15).map((n) => `
        <div class="px-3.5 py-2.5 border-b border-slate-100 ${n.read ? 'bg-white' : 'bg-blue-50/70'}">
          <div class="text-xs text-slate-800 ${n.read ? '' : 'font-semibold'}">${esc(n.message)}</div>
          <div class="text-[10px] text-slate-400 mt-0.5">${esc(n.createdAt)}</div>
        </div>
      `).join('');

    popover.innerHTML = `
      <div class="px-3.5 py-2.5 border-b border-slate-200 flex items-center justify-between bg-slate-50 rounded-t-md">
        <span class="text-xs font-bold text-slate-800">In-App Alerts (${unreadCount} unread)</span>
        <button type="button" id="btn-mark-all-read" class="text-[11px] text-blue-700 hover:underline font-semibold">Mark all read</button>
      </div>
      <div class="overflow-y-auto max-h-80">${itemsHtml}</div>
    `;

    const markBtn = document.getElementById('btn-mark-all-read');
    if (markBtn) {
      markBtn.addEventListener('click', () => {
        for (const n of state.notifications) {
          if (n.recipient === role) n.read = true;
        }
        saveState();
        renderNotifications();
      });
    }
  }

  // -------------------- Employee View (My Expenses) --------------------

  function renderEmployeeView(container, empCode, isOwnTab = false) {
    const emp = getEmployee(empCode);
    const activeCities = state.cities;
    const activeCoEmployees = state.employees.filter((e) => e.active && e.empCode !== empCode);

    const minDate = daysAgoISO(state.settings.cutoffDays);
    const maxDate = todayISO();

    // Filter & sort personal claims
    let myClaims = state.claims.filter((c) => c.submitterCode === empCode);
    if (uiState.empHistoryFilterStatus !== 'ALL') {
      myClaims = myClaims.filter((c) => c.status === uiState.empHistoryFilterStatus);
    }
    if (uiState.empHistoryFilterCategory !== 'ALL') {
      myClaims = myClaims.filter((c) => c.category === uiState.empHistoryFilterCategory);
    }

    const sortField = uiState.empHistorySortField;
    const sortDir = uiState.empHistorySortDir === 'asc' ? 1 : -1;
    myClaims = [...myClaims].sort((a, b) => {
      if (sortField === 'claimedAmount') return (a.claimedAmount - b.claimedAmount) * sortDir;
      if (sortField === 'date') return a.date.localeCompare(b.date) * sortDir;
      return a.id.localeCompare(b.id) * sortDir;
    });

    const totalClaimed = myClaims.reduce((s, c) => s + Number(c.claimedAmount || 0), 0);
    const totalApproved = myClaims.reduce((s, c) => s + Number(c.approvedAmount || 0), 0);

    const rowsHtml = myClaims.length === 0
      ? `<tr><td colspan="10" class="text-center py-6 text-slate-500">No expense claims match the selected filters.</td></tr>`
      : myClaims.map((c) => {
          const receiptBtn = c.receipt
            ? `<button type="button" class="text-blue-700 hover:underline font-medium text-xs" onclick="window.__rwOpenReceipt('${esc(c.id)}')">View (${esc(c.receipt.name)})</button>`
            : '<span class="text-slate-400 text-xs">None</span>';
          const noteText = c.managerNote
            ? esc(c.managerNote)
            : (c.status === 'Rejected' ? '<span class="text-slate-400 italic">Rejected (Read-only)</span>' : '<span class="text-slate-400">—</span>');

          return `
            <tr>
              <td class="col-text font-semibold text-slate-800">${esc(c.id)}</td>
              <td class="col-text">${esc(c.date)}</td>
              <td class="col-text">${esc(c.city)}</td>
              <td class="col-text">${esc(c.category)}</td>
              <td class="col-text wrap-cell">${renderCoveredColumn(c)}</td>
              <td class="col-num font-semibold">${formatINR(c.claimedAmount)}</td>
              <td class="col-num font-semibold">${c.approvedAmount !== null ? formatINR(c.approvedAmount) : '—'}</td>
              <td class="col-text">${renderStatusBadge(c)}</td>
              <td class="col-text">${receiptBtn}</td>
              <td class="col-text wrap-cell">${noteText}</td>
            </tr>
          `;
        }).join('');

    const coOptions = activeCoEmployees.map((ce) => {
      const selected = uiState.selectedCoEmployees.includes(ce.empCode) ? 'selected' : '';
      return `<option value="${esc(ce.empCode)}" ${selected}>${esc(ce.empCode)} — ${esc(ce.name)} (${esc(ce.band)})</option>`;
    }).join('');

    container.innerHTML = `
      ${!isOwnTab ? `
        <div class="mb-3 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h2 class="text-base font-bold text-slate-900">My Expenses — ${esc(emp.empCode)} ${esc(emp.name)}</h2>
            <p class="text-xs text-slate-500">${esc(emp.roleTitle)} &bull; ${esc(levelLabel(emp.level))} &bull; Band ${esc(emp.band)}</p>
          </div>
          <div class="text-xs text-slate-600 bg-white border border-slate-200 rounded px-3 py-1.5">
            Submission Window: <strong>Last ${state.settings.cutoffDays} days</strong> &bull; Receipt Required Above: <strong>${formatINR(state.settings.receiptThreshold)}</strong>
          </div>
        </div>
      ` : ''}

      <!-- New Claim Entry Panel -->
      <section class="bg-white border border-slate-300 rounded shadow-sm mb-5">
        <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300 flex items-center justify-between">
          <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">New Expense Claim Entry</h3>
          <span class="text-[11px] text-slate-500">All fields marked * are required</span>
        </div>
        <form id="claim-entry-form" class="p-3 sm:p-4">
          <div class="grid grid-cols-2 lg:grid-cols-4 gap-2.5 sm:gap-3">
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">Expense Date *</label>
              <input type="text" id="inp-date" class="rw-input" value="${maxDate}" placeholder="dd-mm-yyyy" required />
              <p class="text-[10px] text-slate-400 mt-0.5 leading-tight">${formatDDMMYYYY(minDate)} to ${formatDDMMYYYY(maxDate)}</p>
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">City *</label>
              <select id="inp-city" class="rw-select" required>
                <option value="">-- Select City --</option>
                ${activeCities.map((c) => `<option value="${esc(c.name)}">${esc(c.name)}</option>`).join('')}
              </select>
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">Expense Category *</label>
              <select id="inp-category" class="rw-select" required>
                <option value="">-- Select Category --</option>
                ${state.categories.map((cat) => `<option value="${esc(cat)}">${esc(cat)}</option>`).join('')}
              </select>
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">Claimed Amount (₹) *</label>
              <input type="number" id="inp-amount" class="rw-input rw-input-num" step="0.01" min="0.01" placeholder="0.00" required />
            </div>

            <!-- Co-Employees (Standard Mode) -->
            <div id="wrap-co-employees" class="col-span-2">
              <label class="block text-xs font-semibold text-slate-700 mb-1">Co-Employees (Optional Group Claim)</label>
              <select id="inp-co-employees" multiple class="rw-select" placeholder="Search &amp; select active co-employees...">
                ${coOptions}
              </select>
            </div>

            <!-- Guest Fields (Hidden unless Guest Category selected) -->
            <div id="wrap-guest-name" class="hidden">
              <label class="block text-xs font-semibold text-purple-800 mb-1">Guest Name *</label>
              <input type="text" id="inp-guest-name" class="rw-input" placeholder="e.g. Dr. R. Mehta" />
            </div>
            <div id="wrap-guest-reason" class="hidden">
              <label class="block text-xs font-semibold text-purple-800 mb-1">Business Reason / Purpose *</label>
              <input type="text" id="inp-guest-reason" class="rw-input" placeholder="e.g. Hospital distributor dinner" />
            </div>

            <div class="col-span-2 lg:col-span-1">
              <label class="block text-xs font-semibold text-slate-700 mb-1">
                Receipt <span id="lbl-receipt-req" class="text-slate-400 font-normal">(&gt; ${formatINR(state.settings.receiptThreshold)})</span>
              </label>
              <div class="flex gap-2">
                <button type="button" id="btn-take-photo" class="btn btn-secondary flex-1 min-h-[44px] text-xs px-2">
                  &#128247; Take Photo
                </button>
                <button type="button" id="btn-upload-file" class="btn btn-secondary flex-1 min-h-[44px] text-xs px-2">
                  &#128196; Upload File / PDF
                </button>
              </div>
              <input type="file" id="inp-receipt-camera" class="hidden" accept="image/*" capture="environment" />
              <input type="file" id="inp-receipt-file" class="hidden" accept=".pdf,.jpg,.jpeg,.png" />
              <div id="receipt-preview-box" class="mt-1.5"></div>
            </div>
            <div class="col-span-2 lg:col-span-1">
              <label class="block text-xs font-semibold text-slate-700 mb-1">Remarks</label>
              <input type="text" id="inp-remarks" class="rw-input" placeholder="Optional trip or expense notes" />
            </div>
          </div>

          <div id="claim-form-error" class="hidden mt-3 text-xs text-red-700 bg-red-50 border border-red-200 rounded px-3 py-2 font-medium"></div>

          <div class="mt-4 flex items-center justify-end gap-2">
            <button type="button" id="btn-clear-form" class="btn btn-secondary">Clear</button>
            <button type="submit" class="btn btn-primary">Submit Expense Claim</button>
          </div>
        </form>
      </section>

      <!-- My History Table -->
      <section class="bg-white border border-slate-300 rounded shadow-sm">
        <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300 flex flex-wrap items-center justify-between gap-2">
          <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">My Claim History (${myClaims.length})</h3>
          <div class="flex flex-wrap items-center gap-2">
            <select id="filter-emp-status" class="rw-inline-select">
              <option value="ALL">All Statuses</option>
              <option value="Pending" ${uiState.empHistoryFilterStatus === 'Pending' ? 'selected' : ''}>Pending</option>
              <option value="Approved" ${uiState.empHistoryFilterStatus === 'Approved' ? 'selected' : ''}>Approved</option>
              <option value="Approved as per Rule" ${uiState.empHistoryFilterStatus === 'Approved as per Rule' ? 'selected' : ''}>Approved as per Rule</option>
              <option value="Rejected" ${uiState.empHistoryFilterStatus === 'Rejected' ? 'selected' : ''}>Rejected</option>
            </select>
            <select id="filter-emp-category" class="rw-inline-select">
              <option value="ALL">All Categories</option>
              ${state.categories.map((cat) => `<option value="${esc(cat)}" ${uiState.empHistoryFilterCategory === cat ? 'selected' : ''}>${esc(cat)}</option>`).join('')}
            </select>
          </div>
        </div>
        <div class="excel-table-wrap border-0 rounded-none">
          <table class="excel-table">
            <thead>
              <tr>
                <th class="col-text sortable-th" data-sort="id">Claim ID</th>
                <th class="col-text sortable-th" data-sort="date">Date</th>
                <th class="col-text">City</th>
                <th class="col-text">Category</th>
                <th class="col-text">Covered Staff / Guest</th>
                <th class="col-num sortable-th" data-sort="claimedAmount">Claimed (₹)</th>
                <th class="col-num">Approved (₹)</th>
                <th class="col-text">Status</th>
                <th class="col-text">Receipt</th>
                <th class="col-text">Manager Note</th>
              </tr>
            </thead>
            <tbody>${rowsHtml}</tbody>
            <tfoot>
              <tr>
                <td colspan="5" class="col-text text-slate-700">Totals (${myClaims.length} claims)</td>
                <td class="col-num">${formatINR(totalClaimed)}</td>
                <td class="col-num">${formatINR(totalApproved)}</td>
                <td colspan="3"></td>
              </tr>
            </tfoot>
          </table>
        </div>
      </section>
    `;

    bindEmployeeEvents(empCode);
  }

  function bindEmployeeEvents(empCode) {
    const catSelect = document.getElementById('inp-category');
    const amtInput = document.getElementById('inp-amount');
    const dateInput = document.getElementById('inp-date');
    const coSelect = document.getElementById('inp-co-employees');

    const minDate = daysAgoISO(state.settings.cutoffDays);
    const maxDate = todayISO();
    initFlatpickr(dateInput, {
      minDate,
      maxDate,
      defaultDate: maxDate
    });

    initTomSelect(coSelect, {
      onChange: (vals) => {
        uiState.selectedCoEmployees = Array.isArray(vals) ? vals : (vals ? [vals] : []);
      }
    });

    initAllSelects(document.getElementById('app-main'));

    function syncGuestMode() {
      const isGuest = catSelect.value === GUEST_CATEGORY;
      document.getElementById('wrap-co-employees').classList.toggle('hidden', isGuest);
      document.getElementById('wrap-guest-name').classList.toggle('hidden', !isGuest);
      document.getElementById('wrap-guest-reason').classList.toggle('hidden', !isGuest);
    }

    function syncReceiptLabel() {
      const amt = parseFloat(amtInput.value || '0');
      const lbl = document.getElementById('lbl-receipt-req');
      if (amt > state.settings.receiptThreshold) {
        lbl.textContent = '(Mandatory)';
        lbl.className = 'text-red-600 font-semibold';
      } else {
        lbl.textContent = `(Optional <= ${formatINR(state.settings.receiptThreshold)})`;
        lbl.className = 'text-slate-400 font-normal';
      }
    }

    catSelect.addEventListener('change', syncGuestMode);
    amtInput.addEventListener('input', syncReceiptLabel);

    const camInput = document.getElementById('inp-receipt-camera');
    const fileInput = document.getElementById('inp-receipt-file');
    document.getElementById('btn-take-photo').addEventListener('click', () => camInput.click());
    document.getElementById('btn-upload-file').addEventListener('click', () => fileInput.click());

    const onReceiptPicked = (inputEl) => {
      const f = inputEl.files && inputEl.files[0] ? inputEl.files[0] : null;
      if (!f) return;
      const errEl = document.getElementById('claim-form-error');
      errEl.classList.add('hidden');
      processReceiptFile(f, (result, errMsg) => {
        if (errMsg) {
          errEl.textContent = errMsg;
          errEl.classList.remove('hidden');
          inputEl.value = '';
          return;
        }
        uiState.pendingReceipt = result;
        renderReceiptPreview();
      });
    };

    camInput.addEventListener('change', () => onReceiptPicked(camInput));
    fileInput.addEventListener('change', () => onReceiptPicked(fileInput));
    renderReceiptPreview();

    document.getElementById('btn-clear-form').addEventListener('click', () => {
      uiState.selectedCoEmployees = [];
      uiState.pendingReceipt = null;
      render();
    });

    document.getElementById('filter-emp-status').addEventListener('change', (e) => {
      uiState.empHistoryFilterStatus = e.target.value;
      render();
    });

    document.getElementById('filter-emp-category').addEventListener('change', (e) => {
      uiState.empHistoryFilterCategory = e.target.value;
      render();
    });

    document.querySelectorAll('.sortable-th').forEach((th) => {
      th.addEventListener('click', () => {
        const f = th.getAttribute('data-sort');
        if (uiState.empHistorySortField === f) {
          uiState.empHistorySortDir = uiState.empHistorySortDir === 'asc' ? 'desc' : 'asc';
        } else {
          uiState.empHistorySortField = f;
          uiState.empHistorySortDir = 'desc';
        }
        render();
      });
    });

    document.getElementById('claim-entry-form').addEventListener('submit', (e) => {
      e.preventDefault();
      handleClaimSubmit(empCode);
    });
  }

  function handleClaimSubmit(empCode) {
    const errEl = document.getElementById('claim-form-error');
    const showError = (msg) => {
      errEl.textContent = msg;
      errEl.classList.remove('hidden');
    };
    errEl.classList.add('hidden');

    const date = document.getElementById('inp-date').value;
    const city = document.getElementById('inp-city').value;
    const category = document.getElementById('inp-category').value;
    const amountRaw = document.getElementById('inp-amount').value;
    const amount = Math.round(parseFloat(amountRaw) * 100) / 100;
    const remarks = document.getElementById('inp-remarks').value.trim();
    const guestName = document.getElementById('inp-guest-name').value.trim();
    const businessReason = document.getElementById('inp-guest-reason').value.trim();
    const receiptObj = uiState.pendingReceipt ? {
      name: uiState.pendingReceipt.name,
      type: uiState.pendingReceipt.type,
      size: uiState.pendingReceipt.size,
      dataUrl: uiState.pendingReceipt.dataUrl || ''
    } : null;

    const today = todayISO();
    const minDate = daysAgoISO(state.settings.cutoffDays);

    if (!date) return showError('Please select an Expense Date.');
    if (date > today) return showError('Future expense dates are not permitted.');
    if (date < minDate) {
      return showError(`Expense Date is outside the ${state.settings.cutoffDays}-day submission window (earliest allowed: ${minDate}).`);
    }
    if (!city) return showError('Please select a City from the dropdown.');
    if (!category) return showError('Please select an Expense Category.');
    if (isNaN(amount) || amount <= 0) return showError('Please enter a valid positive Claimed Amount.');

    const isGuest = category === GUEST_CATEGORY;
    if (isGuest) {
      if (!guestName) return showError('Guest Name is required for Guest / Special Expenditure.');
      if (!businessReason) return showError('Business Reason / Purpose is required for Guest / Special Expenditure.');
    }

    if (amount > state.settings.receiptThreshold && !receiptObj) {
      return showError(`A receipt attachment is mandatory for claims above ${formatINR(state.settings.receiptThreshold)}.`);
    }

    const finalizeSubmission = (receiptObj) => {
      const coEmps = isGuest ? [] : [...uiState.selectedCoEmployees];
      const computedLimit = computePolicyLimit(empCode, coEmps, city, category);
      const isOverLimit = !isGuest && amount > computedLimit;

      const doSave = () => {
        const cityObj = getCity(city);
        const approvalChain = buildApprovalChain(empCode, amount);
        const newId = `CLM-${state.nextClaimNum++}`;
        const newClaim = {
          id: newId,
          submitterCode: empCode,
          date,
          city,
          cityGrade: cityObj ? cityObj.grade : 'Grade 1',
          category,
          claimedAmount: amount,
          policyLimit: computedLimit,
          isOverLimit,
          isGuest,
          guestName: isGuest ? guestName : '',
          businessReason: isGuest ? businessReason : '',
          coEmployees: coEmps,
          remarks,
          receipt: receiptObj,
          status: approvalChain.length === 0 ? 'Approved' : 'Pending',
          approvedAmount: approvalChain.length === 0 ? amount : null,
          cappedAmount: null,
          duplicateOf: [],
          approvalChain,
          managerNote: '',
          createdAt: nowTimestamp()
        };

        state.claims.unshift(newClaim);
        detectDuplicatesForClaim(newClaim);

        const emp = getEmployee(empCode);
        addAudit(
          `${empCode} ${emp ? emp.name : ''}`,
          isGuest ? 'Guest Claim Submitted' : 'Claim Submitted',
          newId,
          `${category}, ${city}, ${formatINR(amount)}${isOverLimit ? ' (Over Limit)' : ''}`
        );

        const firstApprover = approvalChain[0];
        if (firstApprover) {
          addNotification(
            firstApprover.empCode,
            `${newId} (${formatINR(amount)}${isOverLimit ? ' — Over Limit' : ''}${isGuest ? ' — Guest' : ''}) from ${empCode} ${emp.name} awaits your review.`
          );
        }

        uiState.selectedCoEmployees = [];
        uiState.coEmpMenuOpen = false;
        uiState.pendingReceipt = null;
        saveState();
        render();
        showToast(`Claim ${newId} submitted successfully.`, 'success');
      };

      if (isOverLimit) {
        // Silent Policy Cap: NEVER reveal computedLimit to the submitting employee!
        openModal(`
          <div class="px-5 py-3.5 border-b border-amber-200 bg-amber-50 flex items-center justify-between rounded-t-md">
            <h3 class="text-sm font-bold text-amber-900">Policy Limit Notice</h3>
            <button type="button" class="text-slate-400 hover:text-slate-700 text-lg font-bold" onclick="window.__rwCloseModal()">&times;</button>
          </div>
          <div class="p-5">
            <p class="text-sm text-slate-800">
              This expense exceeds the policy limit. Do you still want to submit it for manager review?
            </p>
          </div>
          <div class="px-5 py-3 border-t border-slate-200 flex justify-end gap-2 bg-slate-50 rounded-b-md">
            <button type="button" class="btn btn-secondary" onclick="window.__rwCloseModal()">Cancel &amp; Edit</button>
            <button type="button" id="btn-confirm-overlimit" class="btn btn-primary">Yes, Submit for Review</button>
          </div>
        `);
        document.getElementById('btn-confirm-overlimit').addEventListener('click', () => {
          closeModal();
          doSave();
        });
      } else {
        doSave();
      }
    };

    finalizeSubmission(receiptObj);
  }

  function formatFileSize(bytes) {
    if (!bytes || bytes < 1024) return `${bytes || 0} B`;
    if (bytes < 1024 * 1024) return `${Math.round(bytes / 1024)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function processReceiptFile(file, callback) {
    const isPdf = file.type === 'application/pdf' || /\.pdf$/i.test(file.name);
    const isImage = (file.type && file.type.startsWith('image/')) || /\.(jpe?g|png|webp|heic)$/i.test(file.name);

    if (!isPdf && !isImage) {
      callback(null, 'Unsupported file format. Only PDF, JPG, and PNG files are accepted.');
      return;
    }

    if (isPdf) {
      if (file.size > 5 * 1024 * 1024) {
        callback(null, 'PDF file exceeds the maximum allowed size of 5 MB.');
        return;
      }
      const reader = new FileReader();
      reader.onload = () => {
        callback({
          name: file.name,
          type: 'application/pdf',
          size: file.size,
          dataUrl: file.size <= 350 * 1024 ? reader.result : '',
          previewUrl: ''
        }, null);
      };
      reader.onerror = () => callback(null, 'Could not read the selected PDF file.');
      reader.readAsDataURL(file);
      return;
    }

    // Client-side Canvas resize (max 1600px width) & JPEG compression (quality 0.8)
    const objUrl = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      URL.revokeObjectURL(objUrl);
      const maxWidth = 1600;
      let targetW = img.naturalWidth || img.width;
      let targetH = img.naturalHeight || img.height;
      if (targetW > maxWidth) {
        targetH = Math.round(targetH * (maxWidth / targetW));
        targetW = maxWidth;
      }
      const canvas = document.createElement('canvas');
      canvas.width = targetW;
      canvas.height = targetH;
      const ctx = canvas.getContext('2d');
      ctx.drawImage(img, 0, 0, targetW, targetH);

      canvas.toBlob((blob) => {
        if (!blob) {
          callback(null, 'Failed to compress image.');
          return;
        }
        if (blob.size > 5 * 1024 * 1024) {
          callback(null, 'Compressed image still exceeds the maximum allowed size of 5 MB.');
          return;
        }
        const jpgName = file.name.replace(/\.[^.]+$/, '') + '.jpg';
        const dataUrl = canvas.toDataURL('image/jpeg', 0.8);
        callback({
          name: jpgName,
          type: 'image/jpeg',
          size: blob.size,
          dataUrl: blob.size <= 350 * 1024 ? dataUrl : '',
          previewUrl: dataUrl
        }, null);
      }, 'image/jpeg', 0.8);
    };
    img.onerror = () => {
      URL.revokeObjectURL(objUrl);
      callback(null, 'Could not decode the selected image file.');
    };
    img.src = objUrl;
  }

  function renderReceiptPreview() {
    const box = document.getElementById('receipt-preview-box');
    if (!box) return;
    const r = uiState.pendingReceipt;
    if (!r) {
      box.innerHTML = '';
      return;
    }
    const thumb = r.type === 'application/pdf'
      ? '<span class="inline-flex items-center justify-center w-9 h-9 rounded bg-red-100 text-red-700 font-bold text-[10px] border border-red-200 shrink-0">PDF</span>'
      : `<img src="${r.previewUrl || r.dataUrl}" alt="${esc(r.name)}" class="w-9 h-9 object-cover rounded border border-slate-300 shrink-0" />`;

    box.innerHTML = `
      <div class="flex items-center justify-between gap-2 p-2 bg-slate-50 border border-slate-300 rounded">
        <div class="flex items-center gap-2 min-w-0">
          ${thumb}
          <div class="min-w-0">
            <div class="text-xs font-semibold text-slate-800 truncate">${esc(r.name)}</div>
            <div class="text-[11px] text-slate-500">${esc(formatFileSize(r.size))}</div>
          </div>
        </div>
        <button type="button" id="btn-remove-receipt" class="btn btn-secondary btn-xs shrink-0">Remove</button>
      </div>
    `;

    document.getElementById('btn-remove-receipt').addEventListener('click', () => {
      uiState.pendingReceipt = null;
      const cam = document.getElementById('inp-receipt-camera');
      const fil = document.getElementById('inp-receipt-file');
      if (cam) cam.value = '';
      if (fil) fil.value = '';
      renderReceiptPreview();
    });
  }

  // -------------------- Manager View (Team Approvals + Own Claims) --------------------

  function getManagerScopedClaims(mgrCode) {
    return state.claims.filter((c) => {
      if (c.submitterCode === mgrCode) return false;
      return c.approvalChain.some((s) => s.empCode === mgrCode);
    });
  }

  function renderManagerView(container, mgrCode) {
    const mgr = getEmployee(mgrCode);
    const scopedAll = getManagerScopedClaims(mgrCode);
    const actionableCount = scopedAll.filter((c) => {
      const active = getActiveStep(c);
      return active && active.empCode === mgrCode;
    }).length;

    container.innerHTML = `
      <div class="mb-3 flex flex-wrap items-center justify-between gap-2">
        <div>
          <h2 class="text-base font-bold text-slate-900">${esc(levelLabel(mgr.level))} — ${esc(mgr.empCode)} ${esc(mgr.name)}</h2>
          <p class="text-xs text-slate-500">${esc(mgr.roleTitle)} &bull; Band ${esc(mgr.band)} &bull; Scoped Team Queue &amp; Personal Expenses</p>
        </div>
      </div>

      <div class="tab-bar">
        <button type="button" class="tab-btn ${uiState.managerMainTab === 'team' ? 'active' : ''}" data-mgr-main="team">
          Team Approvals (${actionableCount} awaiting you)
        </button>
        <button type="button" class="tab-btn ${uiState.managerMainTab === 'own' ? 'active' : ''}" data-mgr-main="own">
          My Own Claims
        </button>
      </div>

      <div id="mgr-tab-body"></div>
    `;

    document.querySelectorAll('[data-mgr-main]').forEach((btn) => {
      btn.addEventListener('click', () => {
        uiState.managerMainTab = btn.getAttribute('data-mgr-main');
        render();
      });
    });

    const body = document.getElementById('mgr-tab-body');
    if (uiState.managerMainTab === 'own') {
      renderEmployeeView(body, mgrCode, true);
    } else {
      renderManagerTeamQueue(body, mgrCode, scopedAll);
    }
  }

  function renderManagerTeamQueue(container, mgrCode, scopedAll) {
    const standardClaims = scopedAll.filter((c) => !c.isGuest);
    const guestClaims = scopedAll.filter((c) => c.isGuest);

    const activeList = uiState.managerSubTab === 'guest' ? guestClaims : standardClaims;

    let filtered = activeList;
    if (uiState.managerFilter === 'actionable') {
      filtered = activeList.filter((c) => {
        const active = getActiveStep(c);
        return active && active.empCode === mgrCode;
      });
    } else if (uiState.managerFilter === 'finalized') {
      filtered = activeList.filter((c) => c.status !== 'Pending');
    }

    const isGuestTab = uiState.managerSubTab === 'guest';

    const rowsHtml = filtered.length === 0
      ? `<tr><td colspan="12" class="text-center py-6 text-slate-500">No claims in this view for the selected filter.</td></tr>`
      : filtered.map((c) => {
          const activeStep = getActiveStep(c);
          const myStepIndex = c.approvalChain.findIndex((s) => s.empCode === mgrCode);
          const activeIndex = activeStep ? c.approvalChain.indexOf(activeStep) : -1;
          const isMyTurn = activeStep && activeStep.empCode === mgrCode;
          const isLockedHigher = c.status === 'Pending' && activeIndex !== -1 && activeIndex < myStepIndex;

          const limitHtml = c.isGuest
            ? '<span class="badge badge-guest">Uncapped (Guest)</span>'
            : `<span class="col-num font-semibold">${formatINR(c.policyLimit)}</span>`;

          const overLimitBadge = c.isGuest
            ? ''
            : (c.isOverLimit
                ? '<span class="badge badge-overlimit ml-1">Over Limit</span>'
                : '<span class="badge badge-within ml-1">Within Limit</span>');

          const dupBadge = (c.duplicateOf && c.duplicateOf.length > 0)
            ? `<button type="button" class="badge badge-dup mt-1" onclick="window.__rwOpenDup('${esc(c.id)}')">Potential Duplicate (${esc(c.duplicateOf.join(', '))})</button>`
            : '';

          const receiptBtn = c.receipt
            ? `<button type="button" class="text-blue-700 hover:underline text-xs font-medium" onclick="window.__rwOpenReceipt('${esc(c.id)}')">View</button>`
            : '<span class="text-slate-400 text-xs">None</span>';

          let actionsHtml = '';
          if (c.status !== 'Pending') {
            actionsHtml = `<span class="text-xs text-slate-500">Finalized</span>`;
          } else if (isLockedHigher) {
            actionsHtml = `
              <div class="flex flex-col gap-1">
                <span class="badge badge-locked">Awaiting Higher Approval (${esc(activeStep.level)})</span>
                <div class="flex gap-1">
                  <button type="button" class="btn btn-approve btn-xs" disabled>Approve</button>
                  <button type="button" class="btn btn-reject btn-xs" disabled>Reject</button>
                </div>
              </div>
            `;
          } else if (isMyTurn) {
            const upperCapped = c.cappedAmount !== null && c.cappedAmount !== undefined;
            if (c.isOverLimit && !c.isGuest) {
              if (upperCapped) {
                actionsHtml = `
                  <div class="flex flex-wrap gap-1">
                    <button type="button" class="btn btn-rule btn-xs" onclick="window.__rwDecide('${esc(c.id)}', 'Approve as per Rule')">Confirm Rule Cap (${formatINR(c.cappedAmount)})</button>
                    <button type="button" class="btn btn-reject btn-xs" onclick="window.__rwDecide('${esc(c.id)}', 'Reject')">Reject</button>
                  </div>
                `;
              } else {
                actionsHtml = `
                  <div class="flex flex-wrap gap-1">
                    <button type="button" class="btn btn-approve btn-xs" onclick="window.__rwDecide('${esc(c.id)}', 'Approve')">Approve</button>
                    <button type="button" class="btn btn-rule btn-xs" onclick="window.__rwDecide('${esc(c.id)}', 'Approve as per Rule')">Approve as per Rule</button>
                    <button type="button" class="btn btn-reject btn-xs" onclick="window.__rwDecide('${esc(c.id)}', 'Reject')">Reject</button>
                  </div>
                `;
              }
            } else {
              actionsHtml = `
                <div class="flex flex-wrap gap-1">
                  <button type="button" class="btn btn-approve btn-xs" onclick="window.__rwDecide('${esc(c.id)}', 'Approve')">Approve</button>
                  <button type="button" class="btn btn-reject btn-xs" onclick="window.__rwDecide('${esc(c.id)}', 'Reject')">Reject</button>
                </div>
              `;
            }
          } else {
            actionsHtml = '<span class="text-xs text-slate-500">Reviewed by you</span>';
          }

          const chainStr = c.approvalChain.map((s) => `${s.level}:${s.status}`).join(' → ');

          return `
            <tr>
              <td class="col-text font-semibold">${esc(c.id)}<div>${dupBadge}</div></td>
              <td class="col-text">${esc(c.date)}</td>
              <td class="col-text">${esc(c.city)} <span class="text-[11px] text-slate-400">(${esc(c.cityGrade)})</span></td>
              <td class="col-text">${esc(c.category)}</td>
              <td class="col-text wrap-cell">${renderCoveredColumn(c)}</td>
              <td class="col-num font-semibold">${formatINR(c.claimedAmount)}${overLimitBadge}</td>
              <td class="${c.isGuest ? 'col-text' : 'col-num'}">${limitHtml}</td>
              <td class="col-num font-semibold">${c.approvedAmount !== null ? formatINR(c.approvedAmount) : (c.cappedAmount !== null ? formatINR(c.cappedAmount) + ' (Cap)' : '—')}</td>
              <td class="col-text">
                ${renderStatusBadge(c)}
                <div class="text-[10px] text-slate-400 mt-0.5">${esc(chainStr)}</div>
              </td>
              <td class="col-text">${receiptBtn}</td>
              <td class="col-text">${actionsHtml}</td>
            </tr>
          `;
        }).join('');

    container.innerHTML = `
      <div class="bg-white border border-slate-300 rounded shadow-sm overflow-hidden">
        <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300 flex flex-wrap items-center justify-between gap-2">
          <div class="flex flex-wrap items-center gap-2">
            <button type="button" class="btn ${!isGuestTab ? 'btn-primary' : 'btn-secondary'}" data-mgr-sub="standard">
              Standard &amp; Over-Limit Claims (${standardClaims.length})
            </button>
            <button type="button" class="btn ${isGuestTab ? 'btn-primary' : 'btn-secondary'}" data-mgr-sub="guest">
              Guest Claims (${guestClaims.length})
            </button>
          </div>
          <div class="flex items-center gap-2">
            <label class="text-xs text-slate-600 font-medium">Queue Filter:</label>
            <select id="mgr-queue-filter" class="rw-inline-select">
              <option value="actionable" ${uiState.managerFilter === 'actionable' ? 'selected' : ''}>Awaiting My Action</option>
              <option value="all" ${uiState.managerFilter === 'all' ? 'selected' : ''}>All Scoped Claims</option>
              <option value="finalized" ${uiState.managerFilter === 'finalized' ? 'selected' : ''}>Finalized Only</option>
            </select>
          </div>
        </div>
        <div class="excel-table-wrap border-0 rounded-none">
          <table class="excel-table">
            <thead>
              <tr>
                <th class="col-text">Claim ID / Alerts</th>
                <th class="col-text">Date</th>
                <th class="col-text">City (Grade)</th>
                <th class="col-text">Category</th>
                <th class="col-text">${isGuestTab ? 'Guest Name &amp; Business Reason' : 'Employee / Covered Group'}</th>
                <th class="col-num">Claimed (₹)</th>
                <th class="${isGuestTab ? 'col-text' : 'col-num'}">Policy Limit</th>
                <th class="col-num">Approved (₹)</th>
                <th class="col-text">Status / Escalation</th>
                <th class="col-text">Receipt</th>
                <th class="col-text">Decision</th>
              </tr>
            </thead>
            <tbody>${rowsHtml}</tbody>
          </table>
        </div>
      </div>
    `;

    document.querySelectorAll('[data-mgr-sub]').forEach((btn) => {
      btn.addEventListener('click', () => {
        uiState.managerSubTab = btn.getAttribute('data-mgr-sub');
        render();
      });
    });

    document.getElementById('mgr-queue-filter').addEventListener('change', (e) => {
      uiState.managerFilter = e.target.value;
      render();
    });

    initAllSelects(container);
  }

  function openDecisionModal(claimId, decision) {
    const claim = state.claims.find((c) => c.id === claimId);
    if (!claim) return;

    const mgrCode = state.activeRole;
    if (claim.submitterCode === mgrCode) {
      showToast('Access Restricted: Managers cannot approve or reject their own claims.', 'error');
      return;
    }

    const payoutPreview = decision === 'Reject'
      ? 0
      : (decision === 'Approve as per Rule'
          ? (claim.cappedAmount ?? claim.policyLimit)
          : (claim.cappedAmount ?? claim.claimedAmount));

    openModal(`
      <div class="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50 rounded-t-md">
        <h3 class="text-sm font-bold text-slate-900">Confirm Decision: ${esc(decision)} (${esc(claim.id)})</h3>
        <button type="button" class="text-slate-400 hover:text-slate-700 text-lg font-bold" onclick="window.__rwCloseModal()">&times;</button>
      </div>
      <form id="decision-form" class="p-5 space-y-3">
        <div class="text-xs text-slate-700 bg-slate-50 border border-slate-200 rounded p-3 space-y-1">
          <div><strong>Claimed Amount:</strong> ${formatINR(claim.claimedAmount)}</div>
          ${!claim.isGuest ? `<div><strong>Snapshotted Policy Limit:</strong> ${formatINR(claim.policyLimit)}</div>` : ''}
          <div><strong>Resulting Amount:</strong> <span class="font-bold text-slate-900">${formatINR(payoutPreview)}</span></div>
        </div>
        <div>
          <label class="block text-xs font-semibold text-slate-700 mb-1">Manager Comment (Optional)</label>
          <textarea id="inp-mgr-note" rows="2" class="rw-input h-auto py-1.5" placeholder="Optional note for employee / next approver"></textarea>
        </div>
        <div class="flex justify-end gap-2 pt-2">
          <button type="button" class="btn btn-secondary" onclick="window.__rwCloseModal()">Cancel</button>
          <button type="submit" class="btn ${decision === 'Reject' ? 'btn-reject' : decision === 'Approve as per Rule' ? 'btn-rule' : 'btn-approve'}">
            Confirm ${esc(decision)}
          </button>
        </div>
      </form>
    `);

    document.getElementById('decision-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const note = document.getElementById('inp-mgr-note').value.trim();
      executeManagerDecision(claimId, mgrCode, decision, note);
      closeModal();
    });
  }

  function executeManagerDecision(claimId, mgrCode, decision, note) {
    const claim = state.claims.find((c) => c.id === claimId);
    if (!claim || claim.status !== 'Pending') return;
    const step = getActiveStep(claim);
    if (!step || step.empCode !== mgrCode) return;

    const mgr = getEmployee(mgrCode);
    const actorStr = `${mgrCode} ${mgr ? mgr.name : ''}`;
    const ts = nowTimestamp();

    if (decision === 'Reject') {
      step.status = 'Rejected';
      step.decidedAt = ts;
      step.note = note;
      step.approvedAmount = 0;
      for (const s of claim.approvalChain) {
        if (s.status === 'Pending') s.status = 'Cancelled';
      }
      claim.status = 'Rejected';
      claim.approvedAmount = 0;
      claim.managerNote = note || 'Rejected by manager';
      addAudit(actorStr, 'Claim Rejected', claim.id, `Rejected at ${step.level}${note ? ` — "${note}"` : ''}`);
      addNotification(claim.submitterCode, `Your claim ${claim.id} (${formatINR(claim.claimedAmount)}) was Rejected by ${actorStr}.`);
    } else {
      const isRule = decision === 'Approve as per Rule';
      if (isRule) {
        claim.cappedAmount = claim.policyLimit;
      }
      const stepAmount = claim.cappedAmount !== null && claim.cappedAmount !== undefined
        ? claim.cappedAmount
        : claim.claimedAmount;

      step.status = isRule || claim.cappedAmount !== null ? 'Approved as per Rule' : 'Approved';
      step.decidedAt = ts;
      step.note = note;
      step.approvedAmount = stepAmount;
      if (note) claim.managerNote = note;

      const nextStep = getActiveStep(claim);
      if (nextStep) {
        addAudit(actorStr, step.status, claim.id, `${step.level} approved ${formatINR(stepAmount)}; cascaded to ${nextStep.level} (${nextStep.empCode})`);
        addNotification(nextStep.empCode, `${claim.id} (${formatINR(stepAmount)}) cleared ${step.level} and now awaits your ${nextStep.level} approval.`);
      } else {
        claim.status = claim.cappedAmount !== null ? 'Approved as per Rule' : 'Approved';
        claim.approvedAmount = stepAmount;
        addAudit(actorStr, `Final ${claim.status}`, claim.id, `Finalized payout at ${formatINR(stepAmount)}`);
        addNotification(claim.submitterCode, `Your claim ${claim.id} was ${claim.status} for ${formatINR(stepAmount)}.`);
      }
    }

    saveState();
    render();
    showToast(`${claim.id} updated: ${decision}`, 'success');
  }

  // -------------------- Admin View --------------------

  function renderAdminView(container) {
    const tabs = [
      { id: 'emp', label: 'EMP Master' },
      { id: 'cities', label: 'Cities & Grades' },
      { id: 'limits', label: 'Policy Limits' },
      { id: 'settings', label: 'Global Settings' },
      { id: 'import', label: 'Excel Import' },
      { id: 'audit', label: `Audit Trail (${state.auditLog.length})` },
      { id: 'export', label: 'Accounts Export (.xlsx)' }
    ];

    container.innerHTML = `
      <div class="mb-3">
        <h2 class="text-base font-bold text-slate-900">Finance &amp; Policy Admin Console</h2>
        <p class="text-xs text-slate-500">Master Data Setup, Policy Matrix, Immutable Audit Trail &amp; Accounts Payout Export</p>
      </div>
      <div class="tab-bar">
        ${tabs.map((t) => `<button type="button" class="tab-btn ${uiState.adminTab === t.id ? 'active' : ''}" data-admin-tab="${t.id}">${esc(t.label)}</button>`).join('')}
      </div>
      <div id="admin-tab-body"></div>
    `;

    document.querySelectorAll('[data-admin-tab]').forEach((btn) => {
      btn.addEventListener('click', () => {
        uiState.adminTab = btn.getAttribute('data-admin-tab');
        render();
      });
    });

    const body = document.getElementById('admin-tab-body');
    if (uiState.adminTab === 'emp') renderAdminEmp(body);
    else if (uiState.adminTab === 'cities') renderAdminCities(body);
    else if (uiState.adminTab === 'limits') renderAdminLimits(body);
    else if (uiState.adminTab === 'settings') renderAdminSettings(body);
    else if (uiState.adminTab === 'import') renderAdminImport(body);
    else if (uiState.adminTab === 'audit') renderAdminAudit(body);
    else if (uiState.adminTab === 'export') renderAdminExport(body);
  }

  function renderAdminEmp(body) {
    const rows = state.employees.map((e) => {
      const mgrOpts = [`<option value="">None (Top Tier)</option>`]
        .concat(
          state.employees
            .filter((m) => m.empCode !== e.empCode)
            .map((m) => `<option value="${esc(m.empCode)}" ${e.managerCode === m.empCode ? 'selected' : ''}>${esc(m.empCode)} — ${esc(m.name)} (${esc(m.level)})</option>`)
        ).join('');

      return `
        <tr>
          <td class="col-text font-semibold">${esc(e.empCode)}</td>
          <td class="col-text">${esc(e.name)}</td>
          <td class="col-text">${esc(e.roleTitle)}</td>
          <td class="col-text">
            <select class="rw-inline-select emp-edit-level" data-code="${esc(e.empCode)}">
              ${['L1', 'L2', 'L3', 'L4'].map((l) => `<option value="${l}" ${e.level === l ? 'selected' : ''}>${l}</option>`).join('')}
            </select>
          </td>
          <td class="col-text">
            <select class="rw-inline-select emp-edit-band" data-code="${esc(e.empCode)}">
              ${BANDS.map((b) => `<option value="${b}" ${e.band === b ? 'selected' : ''}>${b}</option>`).join('')}
            </select>
          </td>
          <td class="col-text">
            <select class="rw-inline-select emp-edit-mgr" data-code="${esc(e.empCode)}">${mgrOpts}</select>
          </td>
          <td class="col-text">
            <select class="rw-inline-select emp-edit-active" data-code="${esc(e.empCode)}">
              <option value="true" ${e.active ? 'selected' : ''}>Active</option>
              <option value="false" ${!e.active ? 'selected' : ''}>Inactive</option>
            </select>
          </td>
        </tr>
      `;
    }).join('');

    body.innerHTML = `
      <div class="bg-white border border-slate-300 rounded shadow-sm overflow-hidden">
        <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">EMP Master (${state.employees.length} Records)</h3>
            <span class="text-[11px] text-slate-500">Deactivating an employee preserves all historical claims &amp; audit logs</span>
          </div>
          <button type="button" id="btn-add-emp" class="btn btn-primary">+ Add New Employee</button>
        </div>
        <div class="excel-table-wrap border-0 rounded-none">
          <table class="excel-table">
            <thead>
              <tr>
                <th class="col-text">Emp Code</th>
                <th class="col-text">Employee Name</th>
                <th class="col-text">Designation</th>
                <th class="col-text">Level</th>
                <th class="col-text">Band</th>
                <th class="col-text">Immediate Manager</th>
                <th class="col-text">Status</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>
        </div>
      </div>
    `;

    document.getElementById('btn-add-emp').addEventListener('click', openAddEmployeeModal);

    body.querySelectorAll('.emp-edit-level').forEach((sel) => {
      sel.addEventListener('change', () => {
        const emp = getEmployee(sel.getAttribute('data-code'));
        const prev = emp.level;
        emp.level = sel.value;
        addAudit('Admin', 'EMP Master Updated', emp.empCode, `Level changed: ${prev} -> ${emp.level}`);
        saveState();
        showToast(`Updated ${emp.empCode} level to ${emp.level}`, 'success');
      });
    });

    body.querySelectorAll('.emp-edit-band').forEach((sel) => {
      sel.addEventListener('change', () => {
        const emp = getEmployee(sel.getAttribute('data-code'));
        const prev = emp.band;
        emp.band = sel.value;
        addAudit('Admin', 'EMP Master Updated', emp.empCode, `Band changed: ${prev} -> ${emp.band} (future claims only)`);
        saveState();
        showToast(`Updated ${emp.empCode} band to ${emp.band}`, 'success');
      });
    });

    body.querySelectorAll('.emp-edit-mgr').forEach((sel) => {
      sel.addEventListener('change', () => {
        const emp = getEmployee(sel.getAttribute('data-code'));
        const prev = emp.managerCode || 'None';
        emp.managerCode = sel.value;
        addAudit('Admin', 'EMP Master Updated', emp.empCode, `Manager changed: ${prev} -> ${emp.managerCode || 'None'}`);
        saveState();
        showToast(`Updated ${emp.empCode} reporting manager`, 'success');
      });
    });

    body.querySelectorAll('.emp-edit-active').forEach((sel) => {
      sel.addEventListener('change', () => {
        const emp = getEmployee(sel.getAttribute('data-code'));
        emp.active = sel.value === 'true';
        addAudit('Admin', 'EMP Master Status', emp.empCode, `Status set to ${emp.active ? 'Active' : 'Inactive'}`);
        saveState();
        syncRoleSwitcher();
        showToast(`${emp.empCode} marked ${emp.active ? 'Active' : 'Inactive'}`, 'success');
      });
    });

    initAllSelects(body);
  }

  function openAddEmployeeModal() {
    const activeStaff = state.employees.filter((e) => e.active);
    const mgrOptions = ['<option value="">None (Top Tier / L1 Only)</option>']
      .concat(activeStaff.map((e) => `<option value="${esc(e.empCode)}">${esc(e.empCode)} — ${esc(e.name)} (${esc(e.level)}, ${esc(e.band)})</option>`))
      .join('');

    openModal(`
      <div class="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between bg-slate-50 rounded-t-md">
        <h3 class="text-sm font-bold text-slate-900">Add New Employee to EMP Master</h3>
        <button type="button" class="text-slate-400 hover:text-slate-700 text-lg font-bold" onclick="window.__rwCloseModal()">&times;</button>
      </div>
      <form id="add-emp-form" class="p-4 sm:p-5 space-y-3">
        <div class="grid grid-cols-2 gap-2.5 sm:gap-3">
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Emp Code *</label>
            <input type="text" id="new-emp-code" class="rw-input" placeholder="e.g. 5203" required />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Employee Name *</label>
            <input type="text" id="new-emp-name" class="rw-input" placeholder="e.g. Priya Nair" required />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Designation *</label>
            <input type="text" id="new-emp-title" class="rw-input" placeholder="e.g. Area Sales Manager" required />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Initial Password *</label>
            <input type="password" id="new-emp-pass" class="rw-input" placeholder="Temporary password" required />
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Band *</label>
            <select id="new-emp-band" class="rw-select" required>
              ${BANDS.map((b) => `<option value="${b}" ${b === 'B04' ? 'selected' : ''}>${b}</option>`).join('')}
            </select>
          </div>
          <div>
            <label class="block text-xs font-semibold text-slate-700 mb-1">Level *</label>
            <select id="new-emp-level" class="rw-select" required>
              <option value="L4" selected>L4 (Field / Staff)</option>
              <option value="L3">L3 (DGM / Manager)</option>
              <option value="L2">L2 (VP / Manager)</option>
              <option value="L1">L1 (Director)</option>
            </select>
          </div>
          <div class="col-span-2">
            <label class="block text-xs font-semibold text-slate-700 mb-1">Immediate Manager (Active Staff)</label>
            <select id="new-emp-mgr" class="rw-select">
              ${mgrOptions}
            </select>
            <p id="new-emp-chain-preview" class="text-[11px] text-slate-500 mt-1">Derived Approval Chain: None (Top Tier)</p>
          </div>
        </div>
        <div id="add-emp-error" class="hidden text-xs text-red-700 bg-red-50 border border-red-200 rounded px-3 py-2 font-medium"></div>
        <div class="flex justify-end gap-2 pt-2">
          <button type="button" class="btn btn-secondary" onclick="window.__rwCloseModal()">Cancel</button>
          <button type="submit" class="btn btn-primary">Save Employee</button>
        </div>
      </form>
    `);

    const mgrSel = document.getElementById('new-emp-mgr');
    const chainPreview = document.getElementById('new-emp-chain-preview');
    function updateChainPreview() {
      const mCode = mgrSel.value;
      if (!mCode) {
        chainPreview.textContent = 'Derived Approval Chain: None (Top Tier)';
        return;
      }
      const mgr = getEmployee(mCode);
      const chain = mgr ? [mgr, ...getManagerChain(mCode)] : [];
      chainPreview.textContent = 'Derived Approval Chain: ' + chain.map((m) => `${m.level} (${m.empCode} ${m.name})`).join(' -> ');
    }
    mgrSel.addEventListener('change', updateChainPreview);

    initAllSelects(document.getElementById('modal-root'));

    document.getElementById('add-emp-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const errEl = document.getElementById('add-emp-error');
      const showErr = (msg) => {
        errEl.textContent = msg;
        errEl.classList.remove('hidden');
      };
      errEl.classList.add('hidden');

      const empCode = document.getElementById('new-emp-code').value.trim();
      const name = document.getElementById('new-emp-name').value.trim();
      const roleTitle = document.getElementById('new-emp-title').value.trim();
      const initialPassword = document.getElementById('new-emp-pass').value;
      const band = document.getElementById('new-emp-band').value;
      const level = document.getElementById('new-emp-level').value;
      const managerCode = document.getElementById('new-emp-mgr').value;

      if (!empCode) return showErr('Emp Code is required.');
      if (state.employees.some((x) => x.empCode.toLowerCase() === empCode.toLowerCase())) {
        return showErr(`Emp Code "${empCode}" already exists (active or inactive). Please enter a unique Emp Code.`);
      }
      if (!name) return showErr('Employee Name is required.');
      if (!roleTitle) return showErr('Designation is required.');
      if (!initialPassword) return showErr('Initial Password is required.');
      if (managerCode && managerCode.toLowerCase() === empCode.toLowerCase()) {
        return showErr('Self-reporting is not allowed.');
      }
      if (level !== 'L1' && !managerCode) {
        return showErr('Please select an Immediate Manager for L2–L4 employees.');
      }

      const newEmp = {
        empCode,
        name,
        roleTitle,
        level,
        band,
        managerCode,
        active: true,
        initialPassword
      };

      state.employees.push(newEmp);
      addAudit(
        'Admin',
        'EMP Master Added',
        empCode,
        `Added ${empCode} ${name} (${roleTitle}, ${level}, Band ${band}, Manager: ${managerCode || 'None'})`
      );
      saveState();
      syncRoleSwitcher();
      closeModal();
      render();
      showToast(`Added employee ${empCode} ${name}`, 'success');
    });
  }

  function renderAdminCities(body) {
    const rows = state.cities.map((c) => `
      <tr>
        <td class="col-text font-medium">${esc(c.name)}</td>
        <td class="col-text">
          <select class="rw-inline-select city-grade-edit" data-city="${esc(c.name)}">
            ${GRADES.map((g) => `<option value="${g}" ${c.grade === g ? 'selected' : ''}>${g}</option>`).join('')}
          </select>
        </td>
      </tr>
    `).join('');

    body.innerHTML = `
      <div class="grid grid-cols-1 lg:grid-cols-3 gap-4">
        <div class="lg:col-span-2 bg-white border border-slate-300 rounded shadow-sm">
          <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300">
            <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Cities &amp; Grades (${state.cities.length})</h3>
          </div>
          <div class="excel-table-wrap border-0 rounded-none max-h-[500px] overflow-y-auto">
            <table class="excel-table">
              <thead>
                <tr>
                  <th class="col-text">City Name</th>
                  <th class="col-text">City Grade</th>
                </tr>
              </thead>
              <tbody>${rows}</tbody>
            </table>
          </div>
        </div>
        <div class="bg-white border border-slate-300 rounded shadow-sm h-fit">
          <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300">
            <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Add New City</h3>
          </div>
          <form id="add-city-form" class="p-4 space-y-3">
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">City Name *</label>
              <input type="text" id="new-city-name" class="rw-input" placeholder="e.g. Thane" required />
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">City Grade *</label>
              <select id="new-city-grade" class="rw-select">
                ${GRADES.map((g) => `<option value="${g}">${g}</option>`).join('')}
              </select>
            </div>
            <button type="submit" class="btn btn-primary w-full">Add City</button>
          </form>
        </div>
      </div>
    `;

    body.querySelectorAll('.city-grade-edit').forEach((sel) => {
      sel.addEventListener('change', () => {
        const city = getCity(sel.getAttribute('data-city'));
        const prev = city.grade;
        city.grade = sel.value;
        addAudit('Admin', 'City Grade Updated', city.name, `${prev} -> ${city.grade}`);
        saveState();
        showToast(`${city.name} updated to ${city.grade}`, 'success');
      });
    });

    document.getElementById('add-city-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const name = document.getElementById('new-city-name').value.trim();
      const grade = document.getElementById('new-city-grade').value;
      if (!name) return;
      if (state.cities.some((c) => c.name.toLowerCase() === name.toLowerCase())) {
        showToast('City already exists in master list.', 'error');
        return;
      }
      state.cities.push({ name, grade });
      addAudit('Admin', 'City Added', name, `Added under ${grade}`);
      saveState();
      render();
      showToast(`Added city ${name} (${grade})`, 'success');
    });

    initAllSelects(body);
  }

  function renderAdminLimits(body) {
    const band = uiState.limitFilterBand;
    const grade = uiState.limitFilterGrade;

    const rows = STANDARD_CATEGORIES.map((cat) => {
      const val = getMatrixLimit(band, grade, cat);
      return `
        <tr>
          <td class="col-text font-medium">${esc(band)}</td>
          <td class="col-text">${esc(grade)}</td>
          <td class="col-text">${esc(cat)}</td>
          <td class="col-num">
            <input type="number" step="50" min="0" class="rw-inline-input rw-input-num w-32 limit-edit-input" data-cat="${esc(cat)}" value="${val}" />
          </td>
        </tr>
      `;
    }).join('');

    body.innerHTML = `
      <div class="bg-white border border-slate-300 rounded shadow-sm overflow-hidden">
        <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Policy Limits Matrix (Band &times; City Grade &times; Category)</h3>
            <p class="text-[11px] text-slate-500">Edits apply to future claims only; existing claims retain their submission snapshot.</p>
          </div>
          <div class="flex items-center gap-2">
            <select id="limit-band-sel" class="rw-inline-select">
              ${BANDS.map((b) => `<option value="${b}" ${b === band ? 'selected' : ''}>Band ${b}</option>`).join('')}
            </select>
            <select id="limit-grade-sel" class="rw-inline-select">
              ${GRADES.map((g) => `<option value="${g}" ${g === grade ? 'selected' : ''}>${g}</option>`).join('')}
            </select>
          </div>
        </div>
        <div class="excel-table-wrap border-0 rounded-none">
          <table class="excel-table">
            <thead>
              <tr>
                <th class="col-text">Band</th>
                <th class="col-text">City Grade</th>
                <th class="col-text">Expense Category</th>
                <th class="col-num">Policy Cap (₹)</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>
        </div>
      </div>
    `;

    document.getElementById('limit-band-sel').addEventListener('change', (e) => {
      uiState.limitFilterBand = e.target.value;
      render();
    });
    document.getElementById('limit-grade-sel').addEventListener('change', (e) => {
      uiState.limitFilterGrade = e.target.value;
      render();
    });

    body.querySelectorAll('.limit-edit-input').forEach((inp) => {
      inp.addEventListener('change', () => {
        const cat = inp.getAttribute('data-cat');
        const nextVal = Math.max(0, Number(inp.value || 0));
        const prevVal = state.policyMatrix[band][grade][cat];
        state.policyMatrix[band][grade][cat] = nextVal;
        addAudit('Admin', 'Policy Limit Updated', `${band}/${grade}/${cat}`, `${formatINR(prevVal)} -> ${formatINR(nextVal)}`);
        saveState();
        showToast(`Updated ${band} ${grade} ${cat} to ${formatINR(nextVal)}`, 'success');
      });
    });

    initAllSelects(body);
  }

  function renderAdminSettings(body) {
    const s = state.settings;
    body.innerHTML = `
      <div class="bg-white border border-slate-300 rounded shadow-sm max-w-xl">
        <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300">
          <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Global Policy Thresholds</h3>
        </div>
        <form id="settings-form" class="p-3 sm:p-4 space-y-3">
          <div class="grid grid-cols-2 gap-2.5 sm:gap-3">
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">Receipt Mandatory Above (₹)</label>
              <input type="number" id="set-receipt" class="rw-input rw-input-num" min="0" step="1" value="${s.receiptThreshold}" required />
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">Submission Cutoff Window (Days)</label>
              <input type="number" id="set-cutoff" class="rw-input rw-input-num" min="1" step="1" value="${s.cutoffDays}" required />
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">Escalation Tier 1 Above (₹) [L2 &rarr; L3]</label>
              <input type="number" id="set-t1" class="rw-input rw-input-num" min="0" step="100" value="${s.escalationTier1}" required />
            </div>
            <div>
              <label class="block text-xs font-semibold text-slate-700 mb-1">Escalation Tier 2 Above (₹) [L1 &rarr; L2 &rarr; L3]</label>
              <input type="number" id="set-t2" class="rw-input rw-input-num" min="0" step="100" value="${s.escalationTier2}" required />
            </div>
          </div>
          <div class="flex justify-end pt-2">
            <button type="submit" class="btn btn-primary">Save Settings</button>
          </div>
        </form>
      </div>
    `;

    document.getElementById('settings-form').addEventListener('submit', (e) => {
      e.preventDefault();
      const rt = Number(document.getElementById('set-receipt').value);
      const cd = Number(document.getElementById('set-cutoff').value);
      const t1 = Number(document.getElementById('set-t1').value);
      const t2 = Number(document.getElementById('set-t2').value);
      if (t2 < t1) {
        showToast('Escalation Tier 2 must be greater than or equal to Tier 1.', 'error');
        return;
      }
      state.settings = { receiptThreshold: rt, cutoffDays: cd, escalationTier1: t1, escalationTier2: t2 };
      addAudit('Admin', 'Global Settings Updated', 'SETTINGS', `Receipt > ${formatINR(rt)}, Tier1 > ${formatINR(t1)}, Tier2 > ${formatINR(t2)}, Cutoff ${cd}d`);
      saveState();
      showToast('Global thresholds updated.', 'success');
    });
  }

  function renderAdminImport(body) {
    const errTable = uiState.importErrors
      ? `
        <div class="mt-4 border border-red-300 rounded bg-red-50 p-3">
          <h4 class="text-xs font-bold text-red-900 mb-2">Upload Rejected — Fix All Errors Below (No Live Data Changed)</h4>
          <div class="excel-table-wrap">
            <table class="excel-table">
              <thead>
                <tr>
                  <th class="col-text">Sheet</th>
                  <th class="col-num">Row</th>
                  <th class="col-text">Column</th>
                  <th class="col-text">Error</th>
                </tr>
              </thead>
              <tbody>
                ${uiState.importErrors.map((er) => `
                  <tr>
                    <td class="col-text font-semibold">${esc(er.sheet)}</td>
                    <td class="col-num">${er.row}</td>
                    <td class="col-text">${esc(er.column)}</td>
                    <td class="col-text text-red-700">${esc(er.error)}</td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>
      `
      : '';

    const okBanner = uiState.importSuccessMsg
      ? `<div class="mt-4 border border-green-300 rounded bg-green-50 p-3 text-xs font-semibold text-green-800">${esc(uiState.importSuccessMsg)}</div>`
      : '';

    body.innerHTML = `
      <div class="bg-white border border-slate-300 rounded shadow-sm p-4 space-y-4">
        <div>
          <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Strict Master Workbook Import (.xlsx)</h3>
          <p class="text-xs text-slate-600 mt-1">
            Download the clean template, edit externally in Excel, and upload. Invalid Bands, Grades, duplicate Emp Codes, or circular manager chains reject the entire file atomically.
          </p>
        </div>
        <div class="flex flex-wrap items-center gap-3">
          <button type="button" id="btn-dl-template" class="btn btn-secondary">Download Clean Template (.xlsx)</button>
          <label class="btn btn-primary cursor-pointer">
            Upload Master (.xlsx)
            <input type="file" id="inp-upload-master" accept=".xlsx,.xls" class="hidden" />
          </label>
        </div>
        ${okBanner}
        ${errTable}
      </div>
    `;

    document.getElementById('btn-dl-template').addEventListener('click', downloadCleanTemplate);
    document.getElementById('inp-upload-master').addEventListener('change', handleMasterUpload);
  }

  function downloadCleanTemplate() {
    if (typeof XLSX === 'undefined') {
      showToast('Excel library is still loading. Please try again in a moment.', 'error');
      return;
    }
    const wb = XLSX.utils.book_new();

    const empRows = state.employees.map((e) => ({
      'Emp Code': e.empCode,
      'Employee Name': e.name,
      'Role Title': e.roleTitle,
      'Level': e.level,
      'Band': e.band,
      'Immediate Manager': e.managerCode || '',
      'Active': e.active ? 'TRUE' : 'FALSE'
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(empRows), 'EMP Master');

    const cityRows = state.cities.map((c) => ({
      'City': c.name,
      'City Grade': c.grade
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cityRows), 'Cities & Grades');

    const limitRows = [];
    for (const band of BANDS) {
      for (const grade of GRADES) {
        for (const cat of STANDARD_CATEGORIES) {
          limitRows.push({
            'Band': band,
            'City Grade': grade,
            'Category': cat,
            'Limit INR': getMatrixLimit(band, grade, cat)
          });
        }
      }
    }
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(limitRows), 'Policy Limits');

    XLSX.writeFile(wb, 'Raman_Weil_Master_Template.xlsx');
    showToast('Downloaded Raman_Weil_Master_Template.xlsx', 'success');
  }

  function handleMasterUpload(e) {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    if (typeof XLSX === 'undefined') {
      showToast('Excel library unavailable.', 'error');
      return;
    }

    const reader = new FileReader();
    reader.onload = (ev) => {
      try {
        const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array' });
        const errors = [];

        if (!wb.Sheets['EMP Master']) {
          errors.push({ sheet: 'Workbook', row: 1, column: 'Sheet Name', error: 'Missing required sheet: EMP Master' });
        }

        let parsedEmps = [];
        if (wb.Sheets['EMP Master']) {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets['EMP Master'], { defval: '' });
          const reqCols = ['Emp Code', 'Employee Name', 'Level', 'Band', 'Immediate Manager'];
          if (rows.length === 0) {
            errors.push({ sheet: 'EMP Master', row: 1, column: 'All', error: 'Sheet contains no data rows' });
          } else {
            const keys = Object.keys(rows[0]);
            for (const col of reqCols) {
              if (!keys.includes(col)) {
                errors.push({ sheet: 'EMP Master', row: 1, column: col, error: `Missing required column header "${col}"` });
              }
            }
          }

          const seenCodes = new Set();
          rows.forEach((r, idx) => {
            const rowNum = idx + 2;
            const code = String(r['Emp Code'] || '').trim();
            const name = String(r['Employee Name'] || '').trim();
            const roleTitle = String(r['Role Title'] || 'Staff').trim();
            const level = String(r['Level'] || '').trim();
            const band = String(r['Band'] || '').trim();
            const mgr = String(r['Immediate Manager'] || '').trim();
            const activeStr = String(r['Active'] || 'TRUE').trim().toUpperCase();

            if (!code) errors.push({ sheet: 'EMP Master', row: rowNum, column: 'Emp Code', error: 'Emp Code is required' });
            else if (seenCodes.has(code)) errors.push({ sheet: 'EMP Master', row: rowNum, column: 'Emp Code', error: `Duplicate Emp Code "${code}"` });
            seenCodes.add(code);

            if (!name) errors.push({ sheet: 'EMP Master', row: rowNum, column: 'Employee Name', error: 'Employee Name is required' });
            if (!['L1', 'L2', 'L3', 'L4'].includes(level)) {
              errors.push({ sheet: 'EMP Master', row: rowNum, column: 'Level', error: `Invalid Level "${level}" (expected L1–L4)` });
            }
            if (!BANDS.includes(band)) {
              errors.push({ sheet: 'EMP Master', row: rowNum, column: 'Band', error: `Invalid Band "${band}" (expected B01–B04)` });
            }
            parsedEmps.push({ empCode: code, name, roleTitle, level, band, managerCode: mgr, active: activeStr !== 'FALSE' });
          });

          // Validate manager references & circular loops
          const codeSet = new Set(parsedEmps.map((x) => x.empCode));
          const mgrMap = new Map(parsedEmps.map((x) => [x.empCode, x.managerCode]));
          parsedEmps.forEach((emp, idx) => {
            const rowNum = idx + 2;
            if (emp.managerCode && !codeSet.has(emp.managerCode)) {
              errors.push({ sheet: 'EMP Master', row: rowNum, column: 'Immediate Manager', error: `Manager Emp Code "${emp.managerCode}" not found` });
            } else if (emp.managerCode) {
              const visited = new Set([emp.empCode]);
              let curr = emp.managerCode;
              while (curr) {
                if (visited.has(curr)) {
                  errors.push({ sheet: 'EMP Master', row: rowNum, column: 'Immediate Manager', error: `Circular manager loop detected involving "${emp.empCode}" and "${curr}"` });
                  break;
                }
                visited.add(curr);
                curr = mgrMap.get(curr) || '';
              }
            }
          });
        }

        // Optional Cities & Grades validation if present
        let parsedCities = null;
        if (wb.Sheets['Cities & Grades']) {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets['Cities & Grades'], { defval: '' });
          parsedCities = [];
          rows.forEach((r, idx) => {
            const rowNum = idx + 2;
            const name = String(r['City'] || '').trim();
            const grade = String(r['City Grade'] || '').trim();
            if (!name) errors.push({ sheet: 'Cities & Grades', row: rowNum, column: 'City', error: 'City name is required' });
            if (!GRADES.includes(grade)) errors.push({ sheet: 'Cities & Grades', row: rowNum, column: 'City Grade', error: `Invalid Grade "${grade}" (expected Grade 1–Grade 6)` });
            parsedCities.push({ name, grade });
          });
        }

        if (errors.length > 0) {
          uiState.importErrors = errors;
          uiState.importSuccessMsg = '';
          render();
          showToast(`Upload rejected with ${errors.length} validation error(s).`, 'error');
          return;
        }

        // Atomic upsert
        const uploadedCodes = new Set(parsedEmps.map((x) => x.empCode));
        for (const existing of state.employees) {
          if (!uploadedCodes.has(existing.empCode)) {
            existing.active = false;
          }
        }
        for (const up of parsedEmps) {
          const idx = state.employees.findIndex((x) => x.empCode === up.empCode);
          if (idx >= 0) state.employees[idx] = up;
          else state.employees.push(up);
        }
        if (parsedCities && parsedCities.length > 0) {
          state.cities = parsedCities;
        }

        uiState.importErrors = null;
        uiState.importSuccessMsg = `Master workbook imported cleanly: ${parsedEmps.length} employee record(s) upserted.`;
        addAudit('Admin', 'Master Workbook Imported', file.name, `Upserted ${parsedEmps.length} employees atomically`);
        saveState();
        render();
        showToast('Master workbook imported successfully.', 'success');
      } catch (err) {
        uiState.importErrors = [{ sheet: 'Workbook', row: 1, column: 'File', error: 'Unable to parse .xlsx file. Please use the clean template.' }];
        uiState.importSuccessMsg = '';
        render();
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function renderAdminAudit(body) {
    const rows = state.auditLog.map((a) => `
      <tr>
        <td class="col-text font-semibold">${esc(a.id)}</td>
        <td class="col-text">${esc(a.timestamp)}</td>
        <td class="col-text">${esc(a.actor)}</td>
        <td class="col-text font-medium">${esc(a.action)}</td>
        <td class="col-text">${esc(a.entityId)}</td>
        <td class="col-text wrap-cell">${esc(a.details)}</td>
      </tr>
    `).join('');

    body.innerHTML = `
      <div class="bg-white border border-slate-300 rounded shadow-sm overflow-hidden">
        <div class="px-4 py-2.5 bg-slate-100 border-b border-slate-300 flex items-center justify-between">
          <h3 class="text-xs font-bold uppercase tracking-wide text-slate-700">Immutable Audit Trail (${state.auditLog.length} Entries)</h3>
          <span class="text-[11px] text-slate-500">Read-only chronological log</span>
        </div>
        <div class="excel-table-wrap border-0 rounded-none max-h-[540px] overflow-y-auto">
          <table class="excel-table">
            <thead>
              <tr>
                <th class="col-text">Log ID</th>
                <th class="col-text">Timestamp</th>
                <th class="col-text">Actor</th>
                <th class="col-text">Action</th>
                <th class="col-text">Entity ID</th>
                <th class="col-text">Details (Before / After)</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
          </table>
        </div>
      </div>
    `;
  }

  function getFilteredExportClaims() {
    return state.claims.filter((c) => {
      if (c.status !== 'Approved' && c.status !== 'Approved as per Rule') return false;
      if (uiState.exportDateFrom && c.date < uiState.exportDateFrom) return false;
      if (uiState.exportDateTo && c.date > uiState.exportDateTo) return false;
      const emp = getEmployee(c.submitterCode);
      if (uiState.exportBand !== 'ALL' && (!emp || emp.band !== uiState.exportBand)) return false;
      if (uiState.exportEmp !== 'ALL' && c.submitterCode !== uiState.exportEmp) return false;
      return true;
    });
  }

  function renderAdminExport(body) {
    const claims = getFilteredExportClaims();
    const totalClaimed = claims.reduce((s, c) => s + Number(c.claimedAmount || 0), 0);
    const totalPayable = claims.reduce((s, c) => s + Number(c.approvedAmount || 0), 0);

    const rows = claims.length === 0
      ? `<tr><td colspan="12" class="text-center py-6 text-slate-500">No finalized approved claims match the selected filters.</td></tr>`
      : claims.map((c) => {
          const emp = getEmployee(c.submitterCode);
          const trail = c.approvalChain.map((s) => `${s.level}:${s.empCode}(${s.status})`).join(' -> ');
          return `
            <tr>
              <td class="col-text font-semibold">${esc(c.id)}</td>
              <td class="col-text">${esc(c.submitterCode)}</td>
              <td class="col-text">${esc(emp ? emp.name : '')}</td>
              <td class="col-text">${esc(emp ? emp.band : '')}</td>
              <td class="col-text">${esc(c.date)}</td>
              <td class="col-text">${esc(c.city)} (${esc(c.cityGrade)})</td>
              <td class="col-text">${esc(c.category)}</td>
              <td class="col-text wrap-cell">${renderCoveredColumn(c)}</td>
              <td class="col-num">${formatINR(c.claimedAmount)}</td>
              <td class="col-num">${c.policyLimit !== null ? formatINR(c.policyLimit) : 'Uncapped'}</td>
              <td class="col-num font-bold text-green-800">${formatINR(c.approvedAmount)}</td>
              <td class="col-text">${renderStatusBadge(c)}<div class="text-[10px] text-slate-400">${esc(trail)}</div></td>
            </tr>
          `;
        }).join('');

    body.innerHTML = `
      <div class="bg-white border border-slate-300 rounded shadow-sm overflow-hidden">
        <div class="px-4 py-3 bg-slate-100 border-b border-slate-300 flex flex-wrap items-end justify-between gap-3">
          <div class="flex flex-wrap items-end gap-2.5">
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-0.5">Date From</label>
              <input type="text" id="exp-from" class="rw-inline-input w-28" value="${esc(uiState.exportDateFrom)}" placeholder="dd-mm-yyyy" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-0.5">Date To</label>
              <input type="text" id="exp-to" class="rw-inline-input w-28" value="${esc(uiState.exportDateTo)}" placeholder="dd-mm-yyyy" />
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-0.5">Band</label>
              <select id="exp-band" class="rw-inline-select">
                <option value="ALL">All Bands</option>
                ${BANDS.map((b) => `<option value="${b}" ${uiState.exportBand === b ? 'selected' : ''}>${b}</option>`).join('')}
              </select>
            </div>
            <div>
              <label class="block text-[11px] font-semibold text-slate-600 mb-0.5">Employee</label>
              <select id="exp-emp" class="rw-inline-select">
                <option value="ALL">All Employees</option>
                ${state.employees.map((e) => `<option value="${esc(e.empCode)}" ${uiState.exportEmp === e.empCode ? 'selected' : ''}>${esc(e.empCode)} ${esc(e.name)}</option>`).join('')}
              </select>
            </div>
          </div>
          <button type="button" id="btn-export-xlsx" class="btn btn-approve" ${claims.length === 0 ? 'disabled' : ''}>
            Export to Excel (.xlsx)
          </button>
        </div>
        <div class="excel-table-wrap border-0 rounded-none">
          <table class="excel-table">
            <thead>
              <tr>
                <th class="col-text">Claim ID</th>
                <th class="col-text">Emp Code</th>
                <th class="col-text">Employee Name</th>
                <th class="col-text">Band</th>
                <th class="col-text">Expense Date</th>
                <th class="col-text">City (Grade)</th>
                <th class="col-text">Category</th>
                <th class="col-text">Covered Staff / Guest &amp; Reason</th>
                <th class="col-num">Claimed (₹)</th>
                <th class="col-num">Policy Limit (₹)</th>
                <th class="col-num">Approved Payout (₹)</th>
                <th class="col-text">Final Status &amp; Trail</th>
              </tr>
            </thead>
            <tbody>${rows}</tbody>
            <tfoot>
              <tr>
                <td colspan="8" class="col-text">Payout Summary (${claims.length} finalized claims)</td>
                <td class="col-num">${formatINR(totalClaimed)}</td>
                <td></td>
                <td class="col-num text-green-900">${formatINR(totalPayable)}</td>
                <td></td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    `;

    initFlatpickr(document.getElementById('exp-from'), {
      defaultDate: uiState.exportDateFrom,
      onChange: (selectedDates, dateStr) => {
        uiState.exportDateFrom = dateStr;
        render();
      }
    });
    initFlatpickr(document.getElementById('exp-to'), {
      defaultDate: uiState.exportDateTo,
      onChange: (selectedDates, dateStr) => {
        uiState.exportDateTo = dateStr;
        render();
      }
    });
    document.getElementById('exp-band').addEventListener('change', (e) => { uiState.exportBand = e.target.value; render(); });
    document.getElementById('exp-emp').addEventListener('change', (e) => { uiState.exportEmp = e.target.value; render(); });
    document.getElementById('btn-export-xlsx').addEventListener('click', () => exportPayoutWorkbook(claims));

    initAllSelects(body);
  }

  function exportPayoutWorkbook(claims) {
    if (typeof XLSX === 'undefined') {
      showToast('Excel library is still loading. Please try again.', 'error');
      return;
    }
    const exportRows = claims.map((c) => {
      const emp = getEmployee(c.submitterCode);
      const covered = c.isGuest
        ? `Guest: ${c.guestName} — ${c.businessReason}`
        : (c.coEmployees.length > 0 ? `${c.submitterCode}, ${c.coEmployees.join(', ')}` : c.submitterCode);
      const trail = c.approvalChain.map((s) => `${s.level}:${s.empCode}(${s.status})`).join(' -> ');

      return {
        'Claim ID': c.id,
        'Emp Code': c.submitterCode,
        'Employee Name': emp ? emp.name : '',
        'Band': emp ? emp.band : '',
        'Expense Date': c.date,
        'City': c.city,
        'City Grade': c.cityGrade,
        'Category': c.category,
        'Covered Emp Codes / Guest & Reason': covered,
        'Claimed Amount (INR)': Number(c.claimedAmount),
        'Policy Limit (INR)': c.policyLimit !== null ? Number(c.policyLimit) : 'Uncapped',
        'Approved Amount (INR)': Number(c.approvedAmount),
        'Final Status': c.status,
        'Approver Trail': trail
      };
    });

    const ws = XLSX.utils.json_to_sheet(exportRows);
    ws['!cols'] = [
      { wch: 12 }, { wch: 10 }, { wch: 18 }, { wch: 8 }, { wch: 12 },
      { wch: 14 }, { wch: 10 }, { wch: 24 }, { wch: 32 },
      { wch: 18 }, { wch: 18 }, { wch: 18 }, { wch: 20 }, { wch: 36 }
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Accounts Payout');
    const fileName = `Raman_Weil_Accounts_Payout_${todayISO()}.xlsx`;
    XLSX.writeFile(wb, fileName);

    addAudit('Admin', 'Accounts Excel Export', fileName, `Exported ${claims.length} finalized claim(s)`);
    saveState();
    render();
    showToast(`Exported ${claims.length} claims to ${fileName}`, 'success');
  }

  // -------------------- Main Render & Event Wiring --------------------

  function syncRoleSwitcher() {
    const sel = document.getElementById('role-switcher');
    if (!sel) return;
    if (sel.tomselect) {
      sel.tomselect.destroy();
    }
    const activeEmps = state.employees.filter((e) => e.active);
    const empOpts = activeEmps.map((e) => {
      const prefix = e.level === 'L4' ? 'Employee (L4' : `${e.level} Manager (`;
      const label = e.level === 'L4'
        ? `${prefix} — ${e.empCode} ${e.name}, Band ${e.band})`
        : `${prefix}${e.empCode} ${e.name}, Band ${e.band})`;
      return `<option value="${esc(e.empCode)}">${esc(label)}</option>`;
    });
    empOpts.push('<option value="ADMIN">Admin (Finance &amp; Policy Admin)</option>');
    sel.innerHTML = empOpts.join('');
    sel.value = state.activeRole;
    initTomSelect(sel, { topbar: true });
  }

  function addMobileScrollHints(rootEl) {
    if (!rootEl) return;
    rootEl.querySelectorAll('.excel-table-wrap').forEach((wrap) => {
      if (wrap.previousElementSibling && wrap.previousElementSibling.classList.contains('mobile-scroll-hint')) {
        return;
      }
      const hint = document.createElement('div');
      hint.className = 'mobile-scroll-hint';
      hint.textContent = 'Swipe table left/right \u2192';
      wrap.parentNode.insertBefore(hint, wrap);
    });
  }

  function render() {
    const main = document.getElementById('app-main');
    if (!main) return;
    renderNotifications();

    const role = state.activeRole;
    if (role === 'ADMIN') {
      renderAdminView(main);
      addMobileScrollHints(main);
      return;
    }

    const emp = getEmployee(role);
    if (!emp) {
      state.activeRole = '5201';
      syncRoleSwitcher();
      renderEmployeeView(main, '5201', false);
      addMobileScrollHints(main);
      return;
    }

    if (emp.level === 'L4') {
      renderEmployeeView(main, emp.empCode, false);
    } else {
      renderManagerView(main, emp.empCode);
    }
    addMobileScrollHints(main);
  }

  function init() {
    syncRoleSwitcher();

    document.getElementById('role-switcher').addEventListener('change', (e) => {
      state.activeRole = e.target.value;
      uiState.selectedCoEmployees = [];
      uiState.pendingReceipt = null;
      uiState.coEmpMenuOpen = false;
      document.getElementById('notif-popover').classList.add('hidden');
      saveState();
      render();
    });

    document.getElementById('btn-reset-demo').addEventListener('click', resetDemoData);
    document.getElementById('btn-preview-login').addEventListener('click', openPreviewLoginModal);

    document.getElementById('btn-notif').addEventListener('click', (e) => {
      e.stopPropagation();
      const pop = document.getElementById('notif-popover');
      pop.classList.toggle('hidden');
      renderNotifications();
    });

    document.addEventListener('click', (e) => {
      const wrap = document.getElementById('notif-wrapper');
      const pop = document.getElementById('notif-popover');
      if (wrap && pop && !wrap.contains(e.target)) {
        pop.classList.add('hidden');
      }
    });

    // Global modal/action hooks
    window.__rwCloseModal = closeModal;
    window.__rwOpenReceipt = openReceiptModal;
    window.__rwOpenDup = openDuplicateModal;
    window.__rwDecide = openDecisionModal;

    render();
  }

  document.addEventListener('DOMContentLoaded', init);
})();
