// State Management
let allData = window.RAW_DATA || [];
let filterChartInstance = null;
let chartPrimaryDim = 'thang'; // 'thang', 'kho', 'chi_tiet_hd'
let chartSecondaryDim = 'none'; // 'none', 'kho', 'thang', 'chi_tiet_hd'
let currentChartType = 'bar'; // 'bar', 'stacked_bar', 'line', 'doughnut'
let filteredData = [...allData];

let currentFilters = {
  year: new Set(),
  category: new Set(),
  warehouse: new Set(),
  search: '',
  thang: new Set(),
  tieu_muc: new Set(),
  chi_tiet_hd: new Set(),
  auditStatus: 'all'
};

let tableState = {
  page: 1,
  pageSize: 12,
  sortCol: 'thang',
  sortDir: 'asc'
};


// Formatters
const formatVND = (amount) => {
  if (amount === undefined || amount === null || isNaN(amount)) return '0 ₫';
  return new Intl.NumberFormat('vi-VN', { style: 'currency', currency: 'VND' }).format(amount);
};

const formatShortVND = (amount) => {
  if (amount >= 1e9) return (amount / 1e9).toFixed(2) + ' Tỷ';
  if (amount >= 1e6) return (amount / 1e6).toFixed(1) + ' Tr';
  if (amount >= 1e3) return (amount / 1e3).toFixed(0) + ' K';
  return amount.toLocaleString('vi-VN') + ' ₫';
};

const formatSoHD = (val) => {
  if (val === undefined || val === null || val === '') return '-';
  let s = String(val).trim();
  if (s.endsWith('.0')) {
    s = s.slice(0, -2);
  } else if (/^\d+\.0+$/.test(s)) {
    s = s.replace(/\.0+$/, '');
  }
  return s || '-';
};

const formatDateDDMMYYYY = (val) => {
  if (!val || val === '-' || val === 'None') return '-';
  let s = String(val).trim();
  if (/^\d{2}-\d{2}-\d{4}$/.test(s)) return s;

  // Xử lý ngày định dạng số Serial của Excel (ví dụ: 45070, 46265)
  if (/^\d{5}$/.test(s)) {
    const serial = parseInt(s, 10);
    if (serial > 30000 && serial < 60000) {
      const utcDays = serial - 25569;
      const dObj = new Date(utcDays * 86400 * 1000);
      const dd = String(dObj.getUTCDate()).padStart(2, '0');
      const mm = String(dObj.getUTCMonth() + 1).padStart(2, '0');
      const yyyy = dObj.getUTCFullYear();
      return `${dd}-${mm}-${yyyy}`;
    }
  }

  const isoMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    const yyyy = isoMatch[1];
    const mm = isoMatch[2].padStart(2, '0');
    const dd = isoMatch[3].padStart(2, '0');
    return `${dd}-${mm}-${yyyy}`;
  }

  const mdyMatch = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (mdyMatch) {
    const p1 = parseInt(mdyMatch[1], 10);
    const p2 = parseInt(mdyMatch[2], 10);
    const yyyy = mdyMatch[3];
    let dd, mm;
    if (p1 > 12) {
      dd = String(p1).padStart(2, '0');
      mm = String(p2).padStart(2, '0');
    } else if (p2 > 12) {
      mm = String(p1).padStart(2, '0');
      dd = String(p2).padStart(2, '0');
    } else {
      mm = String(p1).padStart(2, '0');
      dd = String(p2).padStart(2, '0');
    }
    return `${dd}-${mm}-${yyyy}`;
  }

  return s;
};

// ============================================================
// AUTHENTICATION & ACCESS CONTROL CONFIGURATION
// ============================================================
const AUTH_CONFIG = {
  sessionDurationHours: 8,
  storageKey: 'theoDoiChiPhi_auth_session_v1',
  users: [
    { username: 'admin', pass: 'khontb', name: 'Quản Trị Viên (admin)' }
  ]
};

let isDashboardInitialized = false;

/**
 * Khởi tạo ứng dụng Dashboard (Chỉ chạy sau khi xác thực thành công)
 */
function initDashboard() {
  initTheme();
  initFilterDropdowns();
  setupEventListeners();
  updateSyncBadge();
  applyFilters();
}

/**
 * 1. Kiểm tra phiên đăng nhập lưu trong localStorage khi nạp trang
 */
function checkAuthSession() {
  updateAuthSyncStatus();
  const overlay = document.getElementById('auth-gateway-overlay');
  const userBadge = document.getElementById('current-user-badge');
  const sessionRaw = localStorage.getItem(AUTH_CONFIG.storageKey);

  if (sessionRaw) {
    try {
      const session = JSON.parse(sessionRaw);
      const now = Date.now();
      if (session && session.expiry && now < session.expiry) {
        // Phiên hợp lệ (< 8 tiếng) -> Ẩn Overlay Đăng Nhập & Mở Dashboard
        if (overlay) overlay.classList.add('auth-hidden');
        if (userBadge) userBadge.textContent = session.username || 'admin';
        if (!isDashboardInitialized) {
          isDashboardInitialized = true;
          initDashboard();
        }
        return true;
      }
    } catch (e) {
      console.warn('Lỗi kiểm tra session auth:', e);
    }
  }

  // Chưa đăng nhập hoặc hết hạn phiên -> Hiện Cổng Đăng Nhập
  if (overlay) {
    overlay.classList.remove('auth-hidden');
    const uInput = document.getElementById('auth-username');
    if (uInput) setTimeout(() => uInput.focus(), 300);
  }
  return false;
}

/**
 * 2. Xử lý sự kiện Submit Form Đăng Nhập
 */
function handleLoginSubmit(event) {
  if (event) event.preventDefault();

  const uInput = document.getElementById('auth-username');
  const pInput = document.getElementById('auth-password');
  const errorAlert = document.getElementById('auth-error-alert');
  const errorText = document.getElementById('auth-error-text');
  const overlay = document.getElementById('auth-gateway-overlay');
  const userBadge = document.getElementById('current-user-badge');

  if (!uInput || !pInput) return;

  const username = uInput.value.trim();
  const password = pInput.value;

  if (errorAlert) errorAlert.style.display = 'none';

  // So khớp thông tin đăng nhập trong AUTH_CONFIG.users
  const matchedUser = AUTH_CONFIG.users.find(
    u => u.username.toLowerCase() === username.toLowerCase() && u.pass === password
  );

  if (matchedUser) {
    // Đăng nhập thành công -> Lưu session 8 tiếng vào localStorage
    const expiryTime = Date.now() + (AUTH_CONFIG.sessionDurationHours * 60 * 60 * 1000);
    const sessionData = {
      username: matchedUser.username,
      name: matchedUser.name,
      loginAt: Date.now(),
      expiry: expiryTime
    };
    localStorage.setItem(AUTH_CONFIG.storageKey, JSON.stringify(sessionData));

    if (userBadge) userBadge.textContent = matchedUser.username;

    // Ẩn Overlay Đăng Nhập
    if (overlay) {
      overlay.classList.add('auth-hidden');
    }

    pInput.value = '';

    // Khởi tạo Dashboard nếu chưa chạy
    if (!isDashboardInitialized) {
      isDashboardInitialized = true;
      initDashboard();
    }
  } else {
    // Thất bại -> Hiển thị cảnh báo lỗi
    if (errorAlert && errorText) {
      errorText.textContent = 'Tên đăng nhập hoặc mật khẩu không chính xác!';
      errorAlert.style.display = 'flex';
      pInput.focus();
      pInput.select();
    }
  }
}

/**
 * 3. Bật / Tắt Ẩn Hiện Mật Khẩu
 */
function toggleAuthPasswordVisibility() {
  const pInput = document.getElementById('auth-password');
  const eyeIcon = document.getElementById('auth-pwd-eye');
  if (!pInput || !eyeIcon) return;

  if (pInput.type === 'password') {
    pInput.type = 'text';
    eyeIcon.innerHTML = '<i class="far fa-eye-slash"></i>';
  } else {
    pInput.type = 'password';
    eyeIcon.innerHTML = '<i class="far fa-eye"></i>';
  }
}

/**
 * 4. Xử lý Đăng Xuất (Logout)
 */
function handleLogout() {
  if (confirm('Bạn có chắc chắn muốn đăng xuất khỏi hệ thống?')) {
    localStorage.removeItem(AUTH_CONFIG.storageKey);
    window.location.reload();
  }
}

/**
 * 5. Cập nhật thông tin mốc ngày dữ liệu & thời gian đồng bộ trên Thẻ Đăng Nhập
 */
function updateAuthSyncStatus() {
  const syncTimeEl = document.getElementById('auth-sync-time');
  const cutoffEl = document.getElementById('auth-data-cutoff');
  const rowsBadgeEl = document.getElementById('auth-sync-rows');
  if (!syncTimeEl && !cutoffEl && !rowsBadgeEl) return;

  const syncInfo = window.SYNC_INFO || {};
  const data = Array.isArray(window.RAW_DATA) ? window.RAW_DATA : (allData || []);

  // 1. Tổng số dòng dữ liệu
  const totalRows = syncInfo.total_rows || data.length;
  if (rowsBadgeEl && totalRows > 0) {
    rowsBadgeEl.textContent = `${totalRows.toLocaleString('vi-VN')} mục chi`;
  }

  // 2. Thời điểm hệ thống đồng bộ file Excel
  let syncTimeText = 'Mới nhất';
  if (syncInfo.last_updated) {
    const rawTime = syncInfo.last_updated; // ví dụ: "2026-09-01 22:50:50"
    const m = rawTime.match(/^(\d{4})[-/](\d{2})[-/](\d{2})\s+(\d{2}):(\d{2})(:(\d{2}))?/);
    if (m) {
      const yyyy = m[1], mm = m[2], dd = m[3], hh = m[4], min = m[5], ss = m[7] || '00';
      syncTimeText = `${hh}:${min}:${ss} - ${dd}/${mm}/${yyyy}`;
    } else {
      syncTimeText = rawTime;
    }
  }
  if (syncTimeEl) syncTimeEl.textContent = syncTimeText;

  // 3. Mốc dữ liệu chi phí (ngày phát sinh / hóa đơn / thanh toán mới nhất)
  let cutoffText = '';
  if (syncInfo.latest_record_date) {
    cutoffText = `Ngày ${syncInfo.latest_record_date}`;
    if (syncInfo.latest_period) {
      cutoffText += ` (${syncInfo.latest_period})`;
    }
  } else {
    cutoffText = getLatestDataCutoff(data);
  }
  if (cutoffEl) cutoffEl.textContent = cutoffText;
}

/**
 * Tính toán mốc ngày chứng từ chi phí mới nhất từ danh sách dữ liệu
 */
function getLatestDataCutoff(data) {
  if (!data || data.length === 0) return 'Chưa có dữ liệu';

  let maxDateObj = null;
  let maxMonthScore = 0;
  let maxMonthPeriod = '';
  let maxYear = 0;

  for (let i = 0; i < data.length; i++) {
    const item = data[i];

    if (item.nam && !isNaN(item.nam) && Number(item.nam) > maxYear) {
      maxYear = Number(item.nam);
    }

    [item.ngay_hd, item.ngay_tt].forEach(val => {
      if (!val) return;
      let dObj = null;
      const s = String(val).trim();

      if (/^\d{5}$/.test(s)) {
        const serial = parseInt(s, 10);
        if (serial > 30000 && serial < 60000) {
          const utcDays = serial - 25569;
          dObj = new Date(utcDays * 86400 * 1000);
        }
      } else {
        const dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
        if (dmy) {
          dObj = new Date(Number(dmy[3]), Number(dmy[2]) - 1, Number(dmy[1]));
        } else {
          const ymd = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
          if (ymd) {
            dObj = new Date(Number(ymd[1]), Number(ymd[2]) - 1, Number(ymd[3]));
          }
        }
      }

      if (dObj && !isNaN(dObj.getTime())) {
        const yr = dObj.getFullYear();
        if (yr >= 2020 && yr <= 2035) {
          if (!maxDateObj || dObj > maxDateObj) {
            maxDateObj = dObj;
          }
        }
      }
    });

    const t = String(item.thang || '').trim();
    if (t.includes('/')) {
      const parts = t.split('/');
      if (parts.length === 2) {
        const m = parseInt(parts[0], 10);
        const y = parseInt(parts[1], 10);
        if (!isNaN(m) && !isNaN(y)) {
          const score = y * 100 + m;
          if (score > maxMonthScore) {
            maxMonthScore = score;
            maxMonthPeriod = `T${String(m).padStart(2, '0')}/${y}`;
          }
        }
      }
    }
  }

  if (maxDateObj) {
    const dd = String(maxDateObj.getDate()).padStart(2, '0');
    const mm = String(maxDateObj.getMonth() + 1).padStart(2, '0');
    const yyyy = maxDateObj.getFullYear();
    const dateStr = `Ngày ${dd}/${mm}/${yyyy}`;
    return maxMonthPeriod ? `${dateStr} (${maxMonthPeriod})` : dateStr;
  }

  if (maxMonthPeriod) {
    return `Đến ${maxMonthPeriod}`;
  }

  return maxYear > 0 ? `Đến năm ${maxYear}` : 'Đã sẵn sàng';
}

// Tự động kiểm tra phiên và nạp mốc dữ liệu khi tải trang xong
document.addEventListener('DOMContentLoaded', () => {
  checkAuthSession();
});

// Theme Switcher System
function initTheme() {
  const savedTheme = localStorage.getItem('theme') || 'light';
  applyTheme(savedTheme);

  const themeBtn = document.getElementById('btn-theme-toggle');
  if (themeBtn) {
    themeBtn.addEventListener('click', () => {
      const currentTheme = document.documentElement.getAttribute('data-theme') || 'light';
      const newTheme = currentTheme === 'light' ? 'dark' : 'light';
      applyTheme(newTheme);
      localStorage.setItem('theme', newTheme);
      // Re-render all charts with new theme colors
      if (typeof renderCharts === 'function') renderCharts();
      if (typeof renderFilterAnalyticsChart === 'function' && filterChartInstance) {
        renderFilterAnalyticsChart();
      }
    });
  }
}

function applyTheme(theme) {
  document.documentElement.setAttribute('data-theme', theme);
  const icon = document.getElementById('icon-theme');
  const text = document.getElementById('text-theme');
  if (theme === 'dark') {
    if (icon) icon.className = 'fas fa-sun';
    if (text) text.textContent = 'Giao Diện Sáng';
  } else {
    if (icon) icon.className = 'fas fa-moon';
    if (text) text.textContent = 'Giao Diện Tối';
  }
}

function showToast(message, type = 'success', duration = 4500) {
  const container = document.getElementById('toast-container');
  if (!container) return;

  const toast = document.createElement('div');
  toast.className = `toast-item toast-${type}`;

  const iconClass = type === 'error'
    ? 'fas fa-circle-exclamation'
    : (type === 'warning' ? 'fas fa-triangle-exclamation' : 'fas fa-circle-check');

  toast.innerHTML = `
    <i class="${iconClass} toast-icon"></i>
    <div style="flex:1;">${message}</div>
    <button type="button" class="toast-close" title="Đóng"><i class="fas fa-times"></i></button>
  `;

  const closeBtn = toast.querySelector('.toast-close');
  if (closeBtn) {
    closeBtn.addEventListener('click', () => toast.remove());
  }

  container.appendChild(toast);
  if (duration > 0) {
    setTimeout(() => {
      if (toast.parentNode) toast.remove();
    }, duration);
  }
}

function updateSyncBadge() {
  const badge = document.getElementById('sync-badge');
  const sheetEl = document.getElementById('header-sheet-name');
  if (sheetEl && window.SYNC_INFO && window.SYNC_INFO.sheet_name) {
    sheetEl.textContent = `Sheet ${window.SYNC_INFO.sheet_name}`;
  }
  if (badge) {
    if (window.SYNC_INFO && window.SYNC_INFO.last_updated) {
      badge.innerHTML = `<i class="fas fa-check-circle" style="color:#10b981; margin-right:4px;"></i> Đã đồng bộ lúc: ${window.SYNC_INFO.last_updated}`;
    } else {
      badge.innerHTML = `<i class="fas fa-check-circle" style="color:#10b981; margin-right:4px;"></i> Dữ liệu sẵn sàng`;
    }
  }

  // Hiển thị thông báo thành công nếu vừa bấm Làm Mới Dữ Liệu
  try {
    const rawToast = sessionStorage.getItem('dashboard_refresh_toast');
    if (rawToast) {
      sessionStorage.removeItem('dashboard_refresh_toast');
      const info = JSON.parse(rawToast);
      const total = (info.total_rows || allData.length || 0).toLocaleString('vi-VN');
      const sheetName = info.sheet_name || (window.SYNC_INFO && window.SYNC_INFO.sheet_name) || 'DATA CHI';
      showToast(`Đã đồng bộ thành công <strong>${total} mục</strong> chi phí mới nhất từ Sheet <strong>${sheetName}</strong>!`, 'success', 5000);
    }
  } catch (e) {}
}

// Populate Filter Options dynamically
function initFilterDropdowns() {
  updateDependentDropdowns();
}

function updateDependentDropdowns() {
  // 1. Populate Year MultiSelect (from allData)
  const validYears = Array.from(new Set(allData.map(i => String(i.nam)).filter(y => y && y !== 'N/A' && Number(y) > 1900)))
    .sort((a, b) => Number(b) - Number(a));
  window._validYears = validYears;
  renderMsOptions('year', validYears, '-- Tất Cả Các Năm --', 'năm');

  // 2. Data subset for Category dropdown (filtered by active Year and Search)
  let catData = allData;
  if (currentFilters.year.size > 0) {
    catData = catData.filter(item => currentFilters.year.has(String(item.nam)));
  }
  if (currentFilters.search) {
    const s = currentFilters.search;
    catData = catData.filter(item =>
      (item.loai_cp && item.loai_cp.toLowerCase().includes(s)) ||
      (item.tieu_muc && item.tieu_muc.toLowerCase().includes(s)) ||
      (item.so_hd && item.so_hd.toLowerCase().includes(s)) ||
      (item.ly_do && item.ly_do.toLowerCase().includes(s)) ||
      (item.chi_tiet && item.chi_tiet.toLowerCase().includes(s)) ||
      (item.kho && item.kho.toLowerCase().includes(s)) ||
      (item.nguoi_thu_huong && item.nguoi_thu_huong.toLowerCase().includes(s))
    );
  }

  const validCategories = Array.from(new Set(catData.map(i => i.loai_cp).filter(Boolean))).sort();
  window._validCategories = validCategories;
  renderMsOptions('category', validCategories, '-- Tất Cả Loại CP --', 'loại CP');

  // 3. Data subset for Warehouse dropdown (filtered by active Year, Category, and Search)
  let whData = catData;
  if (currentFilters.category.size > 0) {
    whData = whData.filter(item => currentFilters.category.has(item.loai_cp));
  }

  const validWarehouses = Array.from(new Set(whData.map(i => i.kho).filter(Boolean))).sort();
  window._validWarehouses = validWarehouses;
  renderMsOptions('warehouse', validWarehouses, '-- Tất Cả Kho --', 'kho');

  // 4. Populate Tháng MultiSelect
  let thangData = whData;
  if (currentFilters.warehouse.size > 0) {
    thangData = thangData.filter(i => currentFilters.warehouse.has(i.kho));
  }
  const validThangs = Array.from(new Set(thangData.map(i => i.thang).filter(Boolean)))
    .sort((a, b) => {
      const parse = s => { const p = s.split('/'); return p.length === 2 ? [+p[1], +p[0]] : [0,0]; };
      const [ya, ma] = parse(a); const [yb, mb] = parse(b);
      return ya !== yb ? yb - ya : mb - ma;
    });
  window._validThangs = validThangs;
  renderMsOptions('thang', validThangs, '-- Tất Cả Tháng --', 'tháng');

  // 5. Populate Tiểu mục CP MultiSelect
  let tieuMucData = thangData;
  if (currentFilters.thang.size > 0) tieuMucData = tieuMucData.filter(i => currentFilters.thang.has(i.thang));
  const validTieuMuc = Array.from(new Set(tieuMucData.map(i => i.tieu_muc).filter(Boolean))).sort();
  window._validTieuMuc = validTieuMuc;
  renderMsOptions('tieu_muc', validTieuMuc, '-- Tất Cả Tiểu Mục --', 'tiểu mục');

  // 6. Populate Chi tiết HĐ MultiSelect
  let chiTietData = tieuMucData;
  if (currentFilters.tieu_muc.size > 0) chiTietData = chiTietData.filter(i => currentFilters.tieu_muc.has(i.tieu_muc));
  const validChiTiet = Array.from(new Set(chiTietData.map(i => (i.chi_tiet_hd || i.chi_tiet || '')).filter(Boolean))).sort();
  window._validChiTiet = validChiTiet;
  renderMsOptions('chi_tiet_hd', validChiTiet, '-- Tất Cả Chi Tiết --', 'chi tiết');
}

// MultiSelect Helper Functions
function toggleMsDropdown(key) {
  const container = document.getElementById(`ms-container-${key}`);
  if (!container) return;
  const isActive = container.classList.contains('active');
  document.querySelectorAll('.ms-container').forEach(c => c.classList.remove('active'));
  if (!isActive) {
    container.classList.add('active');
    const searchInput = document.getElementById(`ms-search-${key}`);
    if (searchInput) {
      searchInput.value = '';
      filterMsOptions(key, '');
      searchInput.focus();
    }
  }
}

function filterMsOptions(key, query) {
  const container = document.getElementById(`ms-options-${key}`);
  if (!container) return;
  const q = query.toLowerCase().trim();
  container.querySelectorAll('.ms-option').forEach(opt => {
    const text = opt.textContent.toLowerCase();
    opt.style.display = text.includes(q) ? 'flex' : 'none';
  });
}

function renderMsOptions(key, validValues, defaultLabel, singularUnit) {
  const optionsDiv = document.getElementById(`ms-options-${key}`);
  if (!optionsDiv) return;

  const currentSet = currentFilters[key];

  // Remove invalid values from currentSet
  const validSet = new Set(validValues);
  for (let val of currentSet) {
    if (!validSet.has(val)) currentSet.delete(val);
  }

  if (validValues.length === 0) {
    optionsDiv.innerHTML = '<div style="font-size:0.8rem; color:var(--text-muted); padding:0.5rem; text-align:center;">Không có dữ liệu</div>';
  } else {
    optionsDiv.innerHTML = validValues.map(val => {
      const isChecked = currentSet.has(val);
      const displayVal = val.length > 60 ? val.substring(0, 60) + '...' : val;
      return `
        <label class="ms-option">
          <input type="checkbox" data-key="${key}" data-val="${encodeURIComponent(val)}" ${isChecked ? 'checked' : ''} onchange="onMsChange('${key}', this)">
          <span class="ms-option-text" title="${val}">${displayVal}</span>
        </label>
      `;
    }).join('');
  }

  updateMsLabel(key, validValues, defaultLabel, singularUnit);
}

function updateMsLabel(key, validValues, defaultLabel, singularUnit) {
  const labelSpan = document.getElementById(`ms-label-${key}`);
  if (!labelSpan) return;

  const currentSet = currentFilters[key];
  const count = currentSet.size;

  if (count === 0 || count === validValues.length) {
    labelSpan.textContent = defaultLabel;
    labelSpan.classList.remove('has-selection');
  } else if (count === 1) {
    labelSpan.textContent = Array.from(currentSet)[0];
    labelSpan.classList.add('has-selection');
  } else if (count === 2) {
    labelSpan.textContent = Array.from(currentSet).join(', ');
    labelSpan.classList.add('has-selection');
  } else {
    labelSpan.textContent = `Đã chọn (${count}) ${singularUnit}`;
    labelSpan.classList.add('has-selection');
  }
}

function onMsChange(key, checkbox) {
  const val = decodeURIComponent(checkbox.getAttribute('data-val'));
  if (checkbox.checked) {
    currentFilters[key].add(val);
  } else {
    currentFilters[key].delete(val);
  }
  applyFilters();
}

function selectAllMs(key, validValues) {
  validValues.forEach(val => currentFilters[key].add(val));
  applyFilters();
}

function clearMs(key) {
  currentFilters[key].clear();
  applyFilters();
}

function setOfValues(key) {
  const set = new Set();
  allData.forEach(item => {
    if (item[key] !== undefined && item[key] !== null && item[key] !== '') {
      set.add(item[key]);
    }
  });
  return Array.from(set);
}

// Event Listeners
function setupEventListeners() {
  document.getElementById('filter-search').addEventListener('input', (e) => {
    currentFilters.search = e.target.value.toLowerCase().trim();
    applyFilters();
  });

  document.getElementById('btn-reset').addEventListener('click', () => {
    document.getElementById('filter-search').value = '';
    currentFilters = {
      year: new Set(),
      category: new Set(),
      warehouse: new Set(),
      search: '',
      thang: new Set(),
      tieu_muc: new Set(),
      chi_tiet_hd: new Set(),
      auditStatus: 'all'
    };
    document.querySelectorAll('.audit-chip').forEach(c => {
      c.classList.toggle('active', c.getAttribute('data-audit') === 'all');
    });
    applyFilters();
  });

  document.querySelectorAll('.audit-chip').forEach(chip => {
    chip.addEventListener('click', () => {
      const targetAudit = chip.getAttribute('data-audit') || 'all';
      currentFilters.auditStatus = targetAudit;
      document.querySelectorAll('.audit-chip').forEach(c => {
        c.classList.toggle('active', c.getAttribute('data-audit') === targetAudit);
      });
      applyFilters();
    });
  });

  const btnRefresh = document.getElementById('btn-refresh');
  if (btnRefresh) {
    btnRefresh.addEventListener('click', async () => {
      const originalHtml = btnRefresh.innerHTML;
      btnRefresh.disabled = true;
      btnRefresh.innerHTML = '<i class="fas fa-sync-alt fa-spin" id="icon-refresh"></i> Đang đồng bộ Excel...';
      try {
        const resp = await fetch('/api/refresh?t=' + Date.now(), { cache: 'no-store' });
        const resData = await resp.json();
        if (resData && resData.success) {
          try {
            sessionStorage.setItem('dashboard_refresh_toast', JSON.stringify(resData.sync_info || {}));
          } catch (e) {}
          window.location.href = window.location.pathname + '?t=' + Date.now();
          return;
        }
        const errMsg = (resData && resData.error)
          ? resData.error
          : 'Không thể đọc dữ liệu từ file Excel. Vui lòng kiểm tra lại file nguồn OneDrive!';
        showToast(errMsg, 'error', 7000);
        const badge = document.getElementById('sync-badge');
        if (badge) {
          badge.innerHTML = `<i class="fas fa-exclamation-triangle" style="color:#ef4444; margin-right:4px;"></i> Đồng bộ thất bại`;
        }
      } catch (e) {
        showToast('Không kết nối được tới server đồng bộ tại localhost:8080!', 'error', 6000);
      } finally {
        btnRefresh.disabled = false;
        btnRefresh.innerHTML = originalHtml;
      }
    });
  }

  const btnExport = document.getElementById('btn-export');
  if (btnExport) btnExport.addEventListener('click', exportToCSV);
  
  const btnExportExcel = document.getElementById('btn-export-excel');
  if (btnExportExcel) btnExportExcel.addEventListener('click', exportToExcel);

  const btnExportExcelTable = document.getElementById('btn-export-excel-table');
  if (btnExportExcelTable) btnExportExcelTable.addEventListener('click', exportToExcel);

  // Nút mở Modal Biểu Đồ Phân Tích Dữ Liệu Đang Lọc
  const btnOpenFilterChart = document.getElementById('btn-open-filter-chart');
  if (btnOpenFilterChart) {
    btnOpenFilterChart.addEventListener('click', openFilterChartModal);
  }

  // Chuyển đổi Trục Chính (X) trong Modal
  document.querySelectorAll('#chart-primary-tabs .chart-tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('#chart-primary-tabs .chart-tab-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      chartPrimaryDim = btn.getAttribute('data-primary') || 'thang';

      // Nếu tiêu chí phân nhóm trùng với trục chính -> tự động đưa về 'none'
      if (chartSecondaryDim === chartPrimaryDim) {
        chartSecondaryDim = 'none';
        document.querySelectorAll('#chart-secondary-tabs .chart-tab-btn').forEach(b => {
          if (b.getAttribute('data-secondary') === 'none') b.classList.add('active');
          else b.classList.remove('active');
        });
      }
      renderFilterAnalyticsChart();
    });
  });

  // Chuyển đổi Phân Nhóm Màu trong Modal
  document.querySelectorAll('#chart-secondary-tabs .chart-tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const targetSec = btn.getAttribute('data-secondary') || 'none';
      if (targetSec !== 'none' && targetSec === chartPrimaryDim) {
        // Trùng với trục chính -> tự động chuyển trục chính sang tiêu chí khác
        chartPrimaryDim = chartPrimaryDim === 'thang' ? 'kho' : 'thang';
        document.querySelectorAll('#chart-primary-tabs .chart-tab-btn').forEach(b => {
          if (b.getAttribute('data-primary') === chartPrimaryDim) b.classList.add('active');
          else b.classList.remove('active');
        });
      }

      document.querySelectorAll('#chart-secondary-tabs .chart-tab-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      chartSecondaryDim = targetSec;
      renderFilterAnalyticsChart();
    });
  });

  // Chuyển đổi Dạng Biểu Đồ trong Modal
  document.querySelectorAll('#chart-type-tabs .chart-tab-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      document.querySelectorAll('#chart-type-tabs .chart-tab-btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      currentChartType = btn.getAttribute('data-charttype') || 'bar';
      renderFilterAnalyticsChart();
    });
  });

  // Đóng Modal khi nhấn phím ESC
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' || e.key === 'Esc') {
      closeFilterChartModal();
    }
  });

  // MultiSelect dropdown event listeners for ALL 6 dropdowns
  ['year', 'category', 'warehouse', 'thang', 'tieu_muc', 'chi_tiet_hd'].forEach(key => {
    const trigger = document.getElementById(`ms-trigger-${key}`);
    if (trigger) {
      trigger.addEventListener('click', (e) => {
        e.stopPropagation();
        toggleMsDropdown(key);
      });
    }

    const dropdown = document.getElementById(`ms-dropdown-${key}`);
    if (dropdown) {
      dropdown.addEventListener('click', (e) => e.stopPropagation());
    }

    const searchInput = document.getElementById(`ms-search-${key}`);
    if (searchInput) {
      searchInput.addEventListener('input', (e) => filterMsOptions(key, e.target.value));
    }

    const btnAll = document.getElementById(`ms-btn-all-${key}`);
    if (btnAll) {
      btnAll.addEventListener('click', () => {
        const validMap = {
          year: window._validYears,
          category: window._validCategories,
          warehouse: window._validWarehouses,
          thang: window._validThangs,
          tieu_muc: window._validTieuMuc,
          chi_tiet_hd: window._validChiTiet
        };
        selectAllMs(key, validMap[key] || []);
      });
    }

    const btnClear = document.getElementById(`ms-btn-clear-${key}`);
    if (btnClear) {
      btnClear.addEventListener('click', () => clearMs(key));
    }
  });

  // Close dropdowns on outside click
  document.addEventListener('click', () => {
    document.querySelectorAll('.ms-container').forEach(c => c.classList.remove('active'));
  });

  // Table header sorting
  document.querySelectorAll('#detail-table th[data-sort]').forEach(th => {
    th.addEventListener('click', () => {
      const col = th.getAttribute('data-sort');
      if (tableState.sortCol === col) {
        tableState.sortDir = tableState.sortDir === 'asc' ? 'desc' : 'asc';
      } else {
        tableState.sortCol = col;
        tableState.sortDir = 'asc';
      }
      renderDataTable();
    });
  });
}

function isMissingNgayTT(item) {
  const val = String(item.ngay_tt || '').trim();
  return !val || val === '-' || val.toLowerCase() === 'none';
}

function isMissingKho(item) {
  const val = String(item.kho || '').trim();
  return !val || val === 'Khác';
}

// Apply Filters
function applyFilters() {
  updateDependentDropdowns();

  const baseFiltered = allData.filter(item => {
    if (currentFilters.year.size > 0 && !currentFilters.year.has(String(item.nam))) return false;
    if (currentFilters.category.size > 0 && !currentFilters.category.has(item.loai_cp)) return false;
    if (currentFilters.warehouse.size > 0 && !currentFilters.warehouse.has(item.kho)) return false;
    if (currentFilters.thang.size > 0 && !currentFilters.thang.has(item.thang)) return false;
    if (currentFilters.tieu_muc.size > 0 && !currentFilters.tieu_muc.has(item.tieu_muc)) return false;
    if (currentFilters.chi_tiet_hd.size > 0) {
      const val = item.chi_tiet_hd || item.chi_tiet || '';
      if (!currentFilters.chi_tiet_hd.has(val)) return false;
    }

    if (currentFilters.search) {
      const s = currentFilters.search;
      const match = 
        (item.loai_cp && item.loai_cp.toLowerCase().includes(s)) ||
        (item.tieu_muc && item.tieu_muc.toLowerCase().includes(s)) ||
        (item.so_hd && item.so_hd.toLowerCase().includes(s)) ||
        (item.ly_do && item.ly_do.toLowerCase().includes(s)) ||
        (item.chi_tiet && item.chi_tiet.toLowerCase().includes(s)) ||
        (item.kho && item.kho.toLowerCase().includes(s)) ||
        (item.nguoi_thu_huong && item.nguoi_thu_huong.toLowerCase().includes(s));
      if (!match) return false;
    }
    return true;
  });

  // Cập nhật số lượng thống kê nhanh cho các chip lọc hồ sơ (Phương án 2)
  const countAllEl = document.getElementById('audit-count-all');
  const countMissingTtEl = document.getElementById('audit-count-missing-tt');
  const countHasTtEl = document.getElementById('audit-count-has-tt');
  const countMissingKhoEl = document.getElementById('audit-count-missing-kho');

  let missingTtCount = 0;
  let hasTtCount = 0;
  let missingKhoCount = 0;
  for (let i = 0; i < baseFiltered.length; i++) {
    const it = baseFiltered[i];
    if (isMissingNgayTT(it)) missingTtCount++;
    else hasTtCount++;
    if (isMissingKho(it)) missingKhoCount++;
  }

  if (countAllEl) countAllEl.textContent = baseFiltered.length.toLocaleString('vi-VN');
  if (countMissingTtEl) countMissingTtEl.textContent = missingTtCount.toLocaleString('vi-VN');
  if (countHasTtEl) countHasTtEl.textContent = hasTtCount.toLocaleString('vi-VN');
  if (countMissingKhoEl) countMissingKhoEl.textContent = missingKhoCount.toLocaleString('vi-VN');

  if (currentFilters.auditStatus === 'missing_tt') {
    filteredData = baseFiltered.filter(isMissingNgayTT);
  } else if (currentFilters.auditStatus === 'has_tt') {
    filteredData = baseFiltered.filter(item => !isMissingNgayTT(item));
  } else if (currentFilters.auditStatus === 'missing_kho') {
    filteredData = baseFiltered.filter(isMissingKho);
  } else {
    filteredData = baseFiltered;
  }

  tableState.page = 1;

  updateKPIs();
  renderMatrixPivot();
  renderDataTable();

  // Tự động cập nhật biểu đồ modal nếu đang mở
  const chartModal = document.getElementById('filter-chart-modal');
  if (chartModal && chartModal.style.display !== 'none') {
    openFilterChartModal();
  }
}

// Update KPI Metric Cards
function updateKPIs() {
  const totalAmount = filteredData.reduce((sum, item) => sum + (item.st_vat || 0), 0);
  const totalItems = filteredData.length;
  const avgAmount = totalItems > 0 ? totalAmount / totalItems : 0;

  // Category with highest spending in filtered data
  const catMap = {};
  filteredData.forEach(item => {
    catMap[item.loai_cp] = (catMap[item.loai_cp] || 0) + (item.st_vat || 0);
  });
  let topCat = 'N/A';
  let topCatAmt = 0;
  Object.entries(catMap).forEach(([cat, val]) => {
    if (val > topCatAmt) {
      topCatAmt = val;
      topCat = cat;
    }
  });

  document.getElementById('kpi-total-amount').textContent = formatVND(totalAmount);
  document.getElementById('kpi-total-items').textContent = totalItems.toLocaleString('vi-VN') + ' mục';
  document.getElementById('kpi-avg-amount').textContent = formatVND(avgAmount);
  document.getElementById('kpi-top-category').textContent = topCat;
  document.getElementById('kpi-top-category-sub').textContent = topCatAmt > 0 ? `Tổng: ${formatShortVND(topCatAmt)}` : '';
}

// Render Matrix Pivot Table (Kho / Địa Điểm x Năm)
function renderMatrixPivot() {
  const years = [2023, 2024, 2025, 2026].filter(y => {
    if (currentFilters.year.size > 0) return currentFilters.year.has(String(y));
    return true;
  });

  // Group filtered data by Warehouse (Kho) and Year
  const matrix = {};
  const khoTotals = {};
  const yearTotals = {};
  years.forEach(y => yearTotals[y] = 0);
  let grandTotal = 0;

  filteredData.forEach(item => {
    const kho = item.kho || 'Khác';
    const yr = item.nam;

    if (!matrix[kho]) {
      matrix[kho] = {};
      years.forEach(y => matrix[kho][y] = 0);
      khoTotals[kho] = 0;
    }

    if (matrix[kho][yr] !== undefined) {
      matrix[kho][yr] += (item.st_vat || 0);
      khoTotals[kho] += (item.st_vat || 0);
      yearTotals[yr] += (item.st_vat || 0);
      grandTotal += (item.st_vat || 0);
    }
  });

  // Build Table HTML
  const thead = document.getElementById('matrix-thead');
  const tbody = document.getElementById('matrix-tbody');

  let headHTML = `<tr><th>Kho / Địa Điểm</th>`;
  years.forEach(y => headHTML += `<th style="text-align:right">Năm ${y}</th>`);
  headHTML += `<th style="text-align:right">TỔNG CỘNG</th><th style="text-align:right">% TỶ TRỌNG</th></tr>`;
  thead.innerHTML = headHTML;

  let bodyHTML = '';
  const sortedKho = Object.keys(matrix).sort((a, b) => khoTotals[b] - khoTotals[a]);

  sortedKho.forEach(kho => {
    const tot = khoTotals[kho];
    const pct = grandTotal > 0 ? ((tot / grandTotal) * 100).toFixed(1) + '%' : '0%';

    bodyHTML += `<tr>`;
    bodyHTML += `<td><strong>${kho}</strong></td>`;
    years.forEach(y => {
      const val = matrix[kho][y];
      bodyHTML += `<td>${val > 0 ? formatShortVND(val) : '-'}</td>`;
    });
    bodyHTML += `<td class="highlight">${formatVND(tot)}</td>`;
    bodyHTML += `<td style="color:var(--text-muted); font-size:0.82rem">${pct}</td>`;
    bodyHTML += `</tr>`;
  });

  // Total Row
  bodyHTML += `<tr class="total-row"><td>TỔNG CỘNG BỘ PHẬN</td>`;
  years.forEach(y => {
    bodyHTML += `<td>${formatShortVND(yearTotals[y])}</td>`;
  });
  bodyHTML += `<td>${formatVND(grandTotal)}</td><td>100%</td></tr>`;

  tbody.innerHTML = bodyHTML;
}



// ============================================================
// FILTER ANALYTICS CHART MODAL FUNCTIONS
// ============================================================
function openFilterChartModal() {
  const modal = document.getElementById('filter-chart-modal');
  if (!modal) return;
  modal.style.display = 'flex';
  document.body.style.overflow = 'hidden';

  // Update description with active filters
  const descEl = document.getElementById('chart-modal-filter-desc');
  if (descEl) {
    const filterParts = [];
    if (currentFilters.year.size > 0) filterParts.push(`Năm: ${Array.from(currentFilters.year).join(', ')}`);
    if (currentFilters.category.size > 0) filterParts.push(`Loại CP: ${Array.from(currentFilters.category).join(', ')}`);
    if (currentFilters.warehouse.size > 0) filterParts.push(`Kho: ${Array.from(currentFilters.warehouse).join(', ')}`);
    if (currentFilters.thang.size > 0) filterParts.push(`Tháng: ${Array.from(currentFilters.thang).join(', ')}`);
    if (currentFilters.tieu_muc.size > 0) filterParts.push(`Tiểu mục: ${Array.from(currentFilters.tieu_muc).join(', ')}`);
    if (currentFilters.chi_tiet_hd.size > 0) filterParts.push(`Chi tiết: ${Array.from(currentFilters.chi_tiet_hd).join(', ')}`);
    if (currentFilters.auditStatus === 'missing_tt') filterParts.push('Hồ sơ: Chưa có ngày TT');
    else if (currentFilters.auditStatus === 'has_tt') filterParts.push('Hồ sơ: Đã có ngày TT');
    else if (currentFilters.auditStatus === 'missing_kho') filterParts.push('Hồ sơ: Thiếu thông tin Kho (Khác)');
    if (currentFilters.search) filterParts.push(`Từ khóa: "${currentFilters.search}"`);

    descEl.textContent = filterParts.length > 0 
      ? `Đang phân tích theo bộ lọc: ${filterParts.join(' • ')}` 
      : 'Tổng hợp từ toàn bộ dữ liệu (Chưa áp dụng bộ lọc)';
  }

  // Update quick stats chips
  const totalStNoVat = filteredData.reduce((sum, item) => sum + (item.st_no_vat || 0), 0);
  const totalStVat = filteredData.reduce((sum, item) => sum + (item.st_vat || 0), 0);

  const statVat = document.getElementById('modal-stat-total-vat');
  const statNoVat = document.getElementById('modal-stat-total-novat');
  const statRows = document.getElementById('modal-stat-total-rows');

  if (statVat) statVat.textContent = formatVND(totalStVat);
  if (statNoVat) statNoVat.textContent = formatVND(totalStNoVat);
  if (statRows) statRows.textContent = `${filteredData.length.toLocaleString('vi-VN')} mục chi`;

  renderFilterAnalyticsChart();
}

function closeFilterChartModal() {
  const modal = document.getElementById('filter-chart-modal');
  if (!modal) return;
  modal.style.display = 'none';
  document.body.style.overflow = '';
}

function renderFilterAnalyticsChart() {
  const canvas = document.getElementById('chartFilterAnalytics');
  if (!canvas) return;

  if (filterChartInstance) {
    filterChartInstance.destroy();
    filterChartInstance = null;
  }

  const ctx = canvas.getContext('2d');
  const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
  const textColor = isDark ? '#94a3b8' : '#475569';
  const gridColor = isDark ? 'rgba(255, 255, 255, 0.08)' : 'rgba(0, 0, 0, 0.06)';

  if (!filteredData || filteredData.length === 0) {
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.font = '600 14px "Plus Jakarta Sans"';
    ctx.fillStyle = isDark ? '#64748b' : '#94a3b8';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText('Không có dữ liệu phù hợp với bộ lọc hiện tại', canvas.width / 2, canvas.height / 2);
    return;
  }

  // Dimension key helper
  const getKey = (item, dim) => {
    if (dim === 'kho') return item.kho || 'Khác';
    if (dim === 'chi_tiet_hd') return item.chi_tiet_hd || item.chi_tiet || 'Chưa ghi chi tiết';
    return item.thang || 'Chưa rõ tháng';
  };

  const getDimName = (dim) => {
    if (dim === 'kho') return 'Kho / Địa Điểm';
    if (dim === 'chi_tiet_hd') return 'Chi Tiết HĐ';
    return 'Tháng Chi Trả';
  };

  const primaryName = getDimName(chartPrimaryDim);

  // Disable / Enable Donut button based on single vs multi-criteria
  const donutTabBtn = document.getElementById('tab-chart-doughnut');
  if (donutTabBtn) {
    if (chartSecondaryDim !== 'none') {
      donutTabBtn.style.display = 'none';
      if (currentChartType === 'doughnut') currentChartType = 'bar';
    } else {
      donutTabBtn.style.display = 'inline-flex';
    }
  }

  // ==========================================
  // CASE 1: ĐƠN TIÊU CHÍ (Single Criterion)
  // ==========================================
  if (chartSecondaryDim === 'none' || chartSecondaryDim === chartPrimaryDim) {
    const aggMap = {};
    filteredData.forEach(item => {
      const key = getKey(item, chartPrimaryDim);
      aggMap[key] = (aggMap[key] || 0) + (item.st_vat || 0);
    });

    let sortedEntries = [];
    if (chartPrimaryDim === 'thang') {
      sortedEntries = Object.entries(aggMap).sort((a, b) => {
        const parse = s => {
          const p = s.split('/');
          return p.length === 2 ? [+p[1], +p[0]] : [0, 0];
        };
        const [ya, ma] = parse(a[0]);
        const [yb, mb] = parse(b[0]);
        return ya !== yb ? ya - yb : ma - mb;
      });
    } else {
      sortedEntries = Object.entries(aggMap).sort((a, b) => b[1] - a[1]);
    }

    if (sortedEntries.length > 12 && chartPrimaryDim !== 'thang') {
      const topEntries = sortedEntries.slice(0, 10);
      const restSum = sortedEntries.slice(10).reduce((sum, e) => sum + e[1], 0);
      if (restSum > 0) {
        const restLabel = chartPrimaryDim === 'kho' ? 'Các kho còn lại' : 'Các chi tiết HĐ khác';
        topEntries.push([restLabel, restSum]);
      }
      sortedEntries = topEntries;
    }

    const fullLabels = sortedEntries.map(e => e[0]);
    const displayLabels = fullLabels.map(lbl => {
      if (chartPrimaryDim === 'chi_tiet_hd' && lbl.length > 32) {
        return lbl.slice(0, 30) + '...';
      }
      return lbl;
    });

    const values = sortedEntries.map(e => +(e[1] / 1e6).toFixed(2));
    const totalAmountMillions = values.reduce((s, v) => s + v, 0);
    const maxVal = Math.max(...values, 0);

    const bgColors = fullLabels.map((_, idx) => `hsla(${195 + (idx * 28) % 160}, 80%, 55%, 0.85)`);
    const borderColors = fullLabels.map((_, idx) => `hsla(${195 + (idx * 28) % 160}, 85%, 65%, 1)`);
    const isHorizontalBar = currentChartType === 'bar' && (chartPrimaryDim === 'kho' || chartPrimaryDim === 'chi_tiet_hd');

    const chartConfig = {
      type: currentChartType === 'stacked_bar' ? 'bar' : currentChartType,
      data: {
        labels: displayLabels,
        datasets: [{
          label: `Số tiền VAT theo ${primaryName} (Triệu VNĐ)`,
          data: values,
          backgroundColor: currentChartType === 'line' ? 'rgba(37, 99, 235, 0.18)' : (currentChartType === 'doughnut' ? bgColors : bgColors),
          borderColor: currentChartType === 'line' ? '#2563eb' : (currentChartType === 'doughnut' ? (isDark ? '#0f172a' : '#ffffff') : borderColors),
          borderWidth: currentChartType === 'line' ? 2.5 : (currentChartType === 'doughnut' ? 2 : 1.5),
          borderRadius: (currentChartType === 'bar' || currentChartType === 'stacked_bar') ? 6 : 0,
          fill: currentChartType === 'line',
          tension: currentChartType === 'line' ? 0.35 : 0,
          pointBackgroundColor: '#2563eb',
          pointBorderColor: '#ffffff',
          pointBorderWidth: 2,
          pointRadius: currentChartType === 'line' ? 6 : 0,
          pointHoverRadius: currentChartType === 'line' ? 9 : 0
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        indexAxis: isHorizontalBar ? 'y' : 'x',
        layout: {
          padding: {
            top: currentChartType !== 'line' && !isHorizontalBar ? 28 : 10,
            right: isHorizontalBar ? 65 : (currentChartType === 'line' ? 25 : 15),
            left: 10,
            bottom: 10
          }
        },
        animation: { duration: 650, easing: 'easeOutQuart' },
        plugins: {
          legend: {
            display: currentChartType === 'doughnut',
            position: window.innerWidth < 768 ? 'bottom' : 'right',
            labels: { color: textColor, font: { family: 'Plus Jakarta Sans', size: 11, weight: '500' }, padding: 12, boxWidth: 14 }
          },
          tooltip: {
            backgroundColor: isDark ? 'rgba(15, 23, 42, 0.95)' : '#ffffff',
            titleColor: isDark ? '#38bdf8' : '#0284c7',
            bodyColor: isDark ? '#f8fafc' : '#0f172a',
            borderColor: isDark ? 'rgba(56, 189, 248, 0.3)' : '#cbd5e1',
            borderWidth: 1,
            padding: 12,
            cornerRadius: 8,
            titleFont: { family: 'Plus Jakarta Sans', weight: '700', size: 12 },
            bodyFont: { family: 'Plus Jakarta Sans', size: 11 },
            displayColors: true,
            callbacks: {
              title: (items) => {
                const idx = items[0].dataIndex;
                const fullTitle = fullLabels[idx] || items[0].label;
                return `📌 ${fullTitle}`;
              },
              label: (item) => {
                const rawM = item.raw;
                if (rawM >= 1000) return ` Số tiền VAT: ${(rawM / 1000).toFixed(2)} Tỷ VNĐ`;
                return ` Số tiền VAT: ${rawM.toLocaleString('vi-VN')} Triệu VNĐ`;
              },
              afterLabel: (item) => {
                const pct = totalAmountMillions > 0 ? ((item.raw / totalAmountMillions) * 100).toFixed(1) : 0;
                return ` Tỷ trọng: ${pct}%`;
              }
            }
          }
        },
        cutout: currentChartType === 'doughnut' ? '65%' : undefined
      },
      plugins: [{
        id: 'filterChartValueLabelsSingle',
        afterDatasetsDraw(chart) {
          const { ctx: c, data } = chart;
          const meta = chart.getDatasetMeta(0);
          if (!meta || !meta.data) return;
          c.save();
          c.font = '700 11px "Plus Jakarta Sans", sans-serif';
          meta.data.forEach((element, i) => {
            const val = data.datasets[0].data[i];
            if (val === undefined || val === null || val <= 0) return;
            const labelText = val >= 1000 ? (val / 1000).toFixed(2) + ' Tỷ' : val.toLocaleString('vi-VN') + ' Tr';
            if (currentChartType === 'bar' || currentChartType === 'stacked_bar') {
              if (isHorizontalBar) {
                c.textAlign = 'left'; c.textBaseline = 'middle';
                c.fillStyle = isDark ? '#38bdf8' : '#0284c7';
                c.fillText(labelText, element.x + 8, element.y);
              } else {
                c.textAlign = 'center'; c.textBaseline = 'bottom';
                c.fillStyle = isDark ? '#38bdf8' : '#0f172a';
                c.fillText(labelText, element.x, element.y - 6);
              }
            } else if (currentChartType === 'line') {
              c.textAlign = 'center'; c.textBaseline = 'bottom';
              c.fillStyle = isDark ? '#38bdf8' : '#0284c7';
              c.fillText(labelText, element.x, element.y - 8);
            }
          });
          c.restore();
        }
      }]
    };

    if (currentChartType !== 'doughnut') {
      chartConfig.options.scales = {
        x: {
          beginAtZero: true,
          suggestedMax: isHorizontalBar ? maxVal * 1.18 : undefined,
          grid: { color: gridColor },
          ticks: {
            color: textColor,
            font: { family: 'Plus Jakarta Sans', size: 11, weight: '600' },
            callback: isHorizontalBar ? (val) => val >= 1000 ? (val / 1000).toFixed(1) + ' Tỷ' : val + ' Tr' : undefined
          },
          border: { color: gridColor }
        },
        y: {
          beginAtZero: true,
          suggestedMax: !isHorizontalBar ? maxVal * 1.18 : undefined,
          grid: { color: gridColor, display: !isHorizontalBar },
          ticks: {
            color: textColor,
            font: { family: 'Plus Jakarta Sans', size: 11, weight: isHorizontalBar ? '600' : '400' },
            callback: !isHorizontalBar ? (val) => val >= 1000 ? (val / 1000).toFixed(1) + ' Tỷ' : val + ' Tr' : undefined
          },
          border: { color: gridColor }
        }
      };
    }

    filterChartInstance = new Chart(ctx, chartConfig);
    return;
  }

  // ==========================================
  // CASE 2: KẾT HỢP 2 TIÊU CHÍ (Multi-Series)
  // ==========================================
  const matrix = {};
  const primTotals = {};
  const secTotals = {};

  filteredData.forEach(item => {
    const pKey = getKey(item, chartPrimaryDim);
    const sKey = getKey(item, chartSecondaryDim);
    const amount = item.st_vat || 0;

    if (!matrix[pKey]) matrix[pKey] = {};
    matrix[pKey][sKey] = (matrix[pKey][sKey] || 0) + amount;

    primTotals[pKey] = (primTotals[pKey] || 0) + amount;
    secTotals[sKey] = (secTotals[sKey] || 0) + amount;
  });

  // Sort primary keys
  let primaryKeys = Object.keys(matrix);
  if (chartPrimaryDim === 'thang') {
    primaryKeys.sort((a, b) => {
      const parse = s => {
        const p = s.split('/');
        return p.length === 2 ? [+p[1], +p[0]] : [0, 0];
      };
      const [ya, ma] = parse(a);
      const [yb, mb] = parse(b);
      return ya !== yb ? ya - yb : ma - mb;
    });
  } else {
    primaryKeys.sort((a, b) => primTotals[b] - primTotals[a]);
  }
  if (primaryKeys.length > 12 && chartPrimaryDim !== 'thang') {
    primaryKeys = primaryKeys.slice(0, 10);
  }

  // Sort secondary keys (series)
  let secondaryKeys = Object.keys(secTotals);
  if (chartSecondaryDim === 'thang') {
    secondaryKeys.sort((a, b) => {
      const parse = s => {
        const p = s.split('/');
        return p.length === 2 ? [+p[1], +p[0]] : [0, 0];
      };
      const [ya, ma] = parse(a);
      const [yb, mb] = parse(b);
      return ya !== yb ? ya - yb : ma - mb;
    });
  } else {
    secondaryKeys.sort((a, b) => secTotals[b] - secTotals[a]);
  }
  if (secondaryKeys.length > 8 && chartSecondaryDim !== 'thang') {
    secondaryKeys = secondaryKeys.slice(0, 7);
  }

  const seriesPalette = [
    '#0284c7', '#10b981', '#f59e0b', '#8b5cf6', '#ec4899', 
    '#3b82f6', '#14b8a6', '#f43f5e', '#64748b', '#06b6d4'
  ];

  const isStacked = currentChartType === 'stacked_bar';
  const displayPrimaryLabels = primaryKeys.map(k => (chartPrimaryDim === 'chi_tiet_hd' && k.length > 28 ? k.slice(0, 26) + '...' : k));

  const datasets = secondaryKeys.map((secKey, sIdx) => {
    const color = seriesPalette[sIdx % seriesPalette.length];
    const dataVals = primaryKeys.map(pKey => +((matrix[pKey]?.[secKey] || 0) / 1e6).toFixed(2));

    return {
      label: secKey.length > 28 ? secKey.slice(0, 26) + '...' : secKey,
      fullLabel: secKey,
      data: dataVals,
      backgroundColor: currentChartType === 'line' ? 'transparent' : color,
      borderColor: color,
      borderWidth: currentChartType === 'line' ? 2.5 : 1,
      borderRadius: (currentChartType === 'bar' || isStacked) ? 4 : 0,
      stack: isStacked ? 'totalStack' : undefined,
      fill: false,
      tension: currentChartType === 'line' ? 0.35 : 0,
      pointBackgroundColor: color,
      pointBorderColor: '#ffffff',
      pointBorderWidth: 2,
      pointRadius: currentChartType === 'line' ? 5 : 0,
      pointHoverRadius: currentChartType === 'line' ? 8 : 0
    };
  });

  const isHorizontalMultiBar = currentChartType === 'bar' && chartPrimaryDim === 'chi_tiet_hd';

  const chartConfig = {
    type: currentChartType === 'stacked_bar' ? 'bar' : currentChartType,
    data: {
      labels: displayPrimaryLabels,
      datasets: datasets
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      indexAxis: isHorizontalMultiBar ? 'y' : 'x',
      layout: {
        padding: {
          top: 25,
          right: isHorizontalMultiBar ? 60 : 20,
          left: 10,
          bottom: 10
        }
      },
      animation: { duration: 650, easing: 'easeOutQuart' },
      plugins: {
        legend: {
          display: true,
          position: 'top',
          labels: {
            color: textColor,
            font: { family: 'Plus Jakarta Sans', size: 11, weight: '600' },
            padding: 14,
            boxWidth: 14,
            usePointStyle: currentChartType === 'line'
          }
        },
        tooltip: {
          backgroundColor: isDark ? 'rgba(15, 23, 42, 0.95)' : '#ffffff',
          titleColor: isDark ? '#38bdf8' : '#0284c7',
          bodyColor: isDark ? '#f8fafc' : '#0f172a',
          borderColor: isDark ? 'rgba(56, 189, 248, 0.3)' : '#cbd5e1',
          borderWidth: 1,
          padding: 12,
          cornerRadius: 8,
          titleFont: { family: 'Plus Jakarta Sans', weight: '700', size: 12 },
          bodyFont: { family: 'Plus Jakarta Sans', size: 11 },
          callbacks: {
            title: (items) => {
              const pIdx = items[0].dataIndex;
              const fullP = primaryKeys[pIdx] || items[0].label;
              return `📌 ${primaryName}: ${fullP}`;
            },
            label: (item) => {
              const ds = datasets[item.datasetIndex];
              const fullSec = ds.fullLabel || ds.label;
              const val = item.raw;
              const valText = val >= 1000 ? `${(val / 1000).toFixed(2)} Tỷ` : `${val.toLocaleString('vi-VN')} Tr`;
              return ` ${fullSec}: ${valText} VNĐ`;
            },
            footer: (items) => {
              const pIdx = items[0].dataIndex;
              const pKey = primaryKeys[pIdx];
              const totalP = primTotals[pKey] || 0;
              const totalP_M = +(totalP / 1e6).toFixed(2);
              const totalText = totalP_M >= 1000 ? `${(totalP_M / 1000).toFixed(2)} Tỷ` : `${totalP_M.toLocaleString('vi-VN')} Tr`;
              return `∑ TỔNG MỤC: ${totalText} VNĐ`;
            }
          }
        }
      },
      scales: {
        x: {
          stacked: isStacked,
          grid: { color: gridColor },
          ticks: {
            color: textColor,
            font: { family: 'Plus Jakarta Sans', size: 11, weight: '600' }
          },
          border: { color: gridColor }
        },
        y: {
          stacked: isStacked,
          beginAtZero: true,
          grid: { color: gridColor },
          ticks: {
            color: textColor,
            font: { family: 'Plus Jakarta Sans', size: 11 },
            callback: (val) => val >= 1000 ? (val / 1000).toFixed(1) + ' Tỷ' : val + ' Tr'
          },
          border: { color: gridColor }
        }
      }
    },
    plugins: [{
      id: 'filterChartValueLabelsMulti',
      afterDatasetsDraw(chart) {
        if (isStacked) return; // Do not clutter individual stacked segments
        const { ctx: c, data } = chart;
        c.save();
        c.font = '700 10px "Plus Jakarta Sans", sans-serif';

        chart.data.datasets.forEach((dataset, dIdx) => {
          const meta = chart.getDatasetMeta(dIdx);
          if (!meta || !meta.data || meta.hidden) return;

          meta.data.forEach((element, i) => {
            const val = dataset.data[i];
            if (val === undefined || val === null || val <= 0) return;
            const labelText = val >= 1000 ? (val / 1000).toFixed(1) + ' Tỷ' : val.toLocaleString('vi-VN') + ' Tr';

            if (currentChartType === 'bar') {
              if (isHorizontalMultiBar) {
                c.textAlign = 'left'; c.textBaseline = 'middle';
                c.fillStyle = dataset.borderColor;
                c.fillText(labelText, element.x + 6, element.y);
              } else {
                c.textAlign = 'center'; c.textBaseline = 'bottom';
                c.fillStyle = isDark ? '#f8fafc' : '#0f172a';
                c.fillText(labelText, element.x, element.y - 4);
              }
            } else if (currentChartType === 'line') {
              c.textAlign = 'center'; c.textBaseline = 'bottom';
              c.fillStyle = dataset.borderColor;
              c.fillText(labelText, element.x, element.y - 6);
            }
          });
        });
        c.restore();
      }
    }]
  };

  filterChartInstance = new Chart(ctx, chartConfig);
}

// Render Chart.js Visualizations
function renderCharts() {
  const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
  const textColor = isDark ? '#94a3b8' : '#475569';
  const gridColor = isDark ? 'rgba(255, 255, 255, 0.07)' : 'rgba(0, 0, 0, 0.06)';

  // Chart 1: Category Expenditure across Years (Bar Chart)
  const categories = setOfValues('loai_cp').sort();
  const years = [2023, 2024, 2025, 2026];
  const yearColors = ['#06b6d4', '#3b82f6', '#8b5cf6', '#10b981'];

  const datasets = years.map((yr, idx) => {
    const data = categories.map(cat => {
      return filteredData
        .filter(item => item.loai_cp === cat && item.nam === yr)
        .reduce((sum, item) => sum + (item.st_vat || 0), 0) / 1e6; // In Millions
    });
    return {
      label: `Năm ${yr}`,
      data: data,
      backgroundColor: yearColors[idx % yearColors.length],
      borderRadius: 6,
      borderWidth: 0
    };
  });

  const ctxBar = document.getElementById('chartCategoryYear').getContext('2d');
  if (chartCategoryYear) chartCategoryYear.destroy();

  chartCategoryYear = new Chart(ctxBar, {
    type: 'bar',
    data: { labels: categories, datasets: datasets },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { labels: { color: textColor, font: { family: 'Plus Jakarta Sans', weight: '600' } } },
        tooltip: {
          backgroundColor: isDark ? 'rgba(15, 23, 42, 0.95)' : '#ffffff',
          titleColor: isDark ? '#06b6d4' : '#0284c7',
          borderColor: isDark ? 'rgba(255, 255, 255, 0.15)' : '#e2e8f0',
          borderWidth: 1,
          padding: 12,
          callbacks: {
            label: (ctx) => `${ctx.dataset.label}: ${ctx.raw.toLocaleString('vi-VN')} Triệu VNĐ`
          }
        }
      },
      scales: {
        x: { ticks: { color: textColor, font: { size: 10 } }, grid: { color: gridColor } },
        y: { 
          ticks: { 
            color: textColor,
            callback: (val) => val >= 1000 ? (val/1000).toFixed(1) + ' Tỷ' : val + ' Tr'
          }, 
          grid: { color: gridColor } 
        }
      }
    }
  });

  // Chart 2: Category % Share (Donut Chart)
  const catMap = {};
  filteredData.forEach(item => {
    catMap[item.loai_cp] = (catMap[item.loai_cp] || 0) + (item.st_vat || 0);
  });
  const donutLabels = Object.keys(catMap);
  const donutValues = Object.values(catMap).map(v => (v / 1e6).toFixed(1));

  const ctxDonut = document.getElementById('chartDonutCategory').getContext('2d');
  if (chartDonutCategory) chartDonutCategory.destroy();

  chartDonutCategory = new Chart(ctxDonut, {
    type: 'doughnut',
    data: {
      labels: donutLabels,
      datasets: [{
        data: donutValues,
        backgroundColor: [
          '#06b6d4', '#3b82f6', '#8b5cf6', '#10b981', '#f59e0b', 
          '#ec4899', '#f43f5e', '#a855f7', '#64748b', '#14b8a6'
        ],
        borderWidth: 2,
        borderColor: isDark ? '#0f172a' : '#ffffff'
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { position: 'right', labels: { color: textColor, font: { size: 11, family: 'Plus Jakarta Sans' } } },
        tooltip: {
          backgroundColor: isDark ? 'rgba(15, 23, 42, 0.95)' : '#ffffff',
          titleColor: isDark ? '#06b6d4' : '#0284c7',
          bodyColor: isDark ? '#f8fafc' : '#0f172a',
          borderColor: isDark ? 'rgba(255, 255, 255, 0.15)' : '#e2e8f0',
          borderWidth: 1,
          padding: 12,
          callbacks: {
            label: (ctx) => ` ${ctx.label}: ${parseFloat(ctx.raw).toLocaleString('vi-VN')} Triệu VNĐ`
          }
        }
      },
      cutout: '68%'
    }
  });

  // Chart 3: Top Warehouses (Horizontal Bar)
  const whMap = {};
  filteredData.forEach(item => {
    const k = item.kho || 'Khác';
    whMap[k] = (whMap[k] || 0) + (item.st_vat || 0);
  });
  const sortedWh = Object.entries(whMap).sort((a, b) => b[1] - a[1]).slice(0, 8);

  const ctxWh = document.getElementById('chartTopWarehouse').getContext('2d');
  if (chartTopWarehouse) chartTopWarehouse.destroy();

  chartTopWarehouse = new Chart(ctxWh, {
    type: 'bar',
    data: {
      labels: sortedWh.map(x => x[0]),
      datasets: [{
        label: 'Tổng Chi Phí',
        data: sortedWh.map(x => (x[1] / 1e6).toFixed(1)),
        backgroundColor: 'rgba(6, 182, 212, 0.85)',
        borderColor: '#06b6d4',
        borderWidth: 1,
        borderRadius: 6
      }]
    },
    options: {
      indexAxis: 'y',
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { display: false },
        tooltip: {
          backgroundColor: isDark ? 'rgba(15, 23, 42, 0.95)' : '#ffffff',
          titleColor: isDark ? '#06b6d4' : '#0284c7',
          bodyColor: isDark ? '#f8fafc' : '#0f172a',
          borderColor: isDark ? 'rgba(255, 255, 255, 0.15)' : '#e2e8f0',
          borderWidth: 1,
          padding: 12,
          callbacks: {
            label: (ctx) => ` Chi phí: ${parseFloat(ctx.raw).toLocaleString('vi-VN')} Triệu VNĐ`
          }
        }
      },
      scales: {
        x: { ticks: { color: textColor }, grid: { color: gridColor } },
        y: { ticks: { color: textColor }, grid: { display: false } }
      }
    }
  });

  // Chart 4: Monthly Trend Line Chart
  const monthMap = {};
  filteredData.forEach(item => {
    if (item.thang) {
      monthMap[item.thang] = (monthMap[item.thang] || 0) + (item.st_vat || 0);
    }
  });
  const sortedMonths = Object.keys(monthMap).sort();

  const ctxTrend = document.getElementById('chartMonthlyTrend').getContext('2d');
  if (chartMonthlyTrend) chartMonthlyTrend.destroy();

  chartMonthlyTrend = new Chart(ctxTrend, {
    type: 'line',
    data: {
      labels: sortedMonths,
      datasets: [{
        label: 'Chi phí theo Tháng',
        data: sortedMonths.map(m => (monthMap[m] / 1e6).toFixed(1)),
        borderColor: '#10b981',
        backgroundColor: 'rgba(16, 185, 129, 0.18)',
        fill: true,
        tension: 0.4,
        pointRadius: 5,
        pointBackgroundColor: '#10b981',
        pointBorderColor: '#ffffff',
        pointBorderWidth: 2,
        pointHoverRadius: 8
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      plugins: {
        legend: { labels: { color: textColor, font: { family: 'Plus Jakarta Sans' } } },
        tooltip: {
          backgroundColor: isDark ? 'rgba(15, 23, 42, 0.95)' : '#ffffff',
          titleColor: isDark ? '#06b6d4' : '#0284c7',
          bodyColor: isDark ? '#f8fafc' : '#0f172a',
          borderColor: isDark ? 'rgba(16, 185, 129, 0.4)' : '#e2e8f0',
          borderWidth: 1,
          padding: 12,
          callbacks: {
            label: (ctx) => ` ${ctx.raw} Triệu VNĐ`
          }
        }
      },
      scales: {
        x: { ticks: { color: textColor }, grid: { color: gridColor } },
        y: { ticks: { color: textColor }, grid: { color: gridColor } }
      }
    }
  });
}

// Render Data Table with Pagination & Sorting
function renderDataTable() {
  const sorted = [...filteredData].sort((a, b) => {
    let valA = a[tableState.sortCol];
    let valB = b[tableState.sortCol];
    if (typeof valA === 'string') valA = valA.toLowerCase();
    if (typeof valB === 'string') valB = valB.toLowerCase();

    if (valA < valB) return tableState.sortDir === 'asc' ? -1 : 1;
    if (valA > valB) return tableState.sortDir === 'asc' ? 1 : -1;
    return 0;
  });

  const totalPages = Math.ceil(sorted.length / tableState.pageSize) || 1;
  if (tableState.page > totalPages) tableState.page = totalPages;

  const startIdx = (tableState.page - 1) * tableState.pageSize;
  const pageItems = sorted.slice(startIdx, startIdx + tableState.pageSize);

  const tbody = document.getElementById('detail-tbody');
  if (pageItems.length === 0) {
    tbody.innerHTML = `<tr><td colspan="9" style="text-align:center; padding: 2rem; color: var(--text-muted)">Không tìm thấy dữ liệu phù hợp</td></tr>`;
  } else {
    tbody.innerHTML = pageItems.map(item => {
      const chiTietHD = item.chi_tiet_hd || item.chi_tiet || '-';
      const lyDo = item.ly_do || '-';
      return `
        <tr>
          <td><span class="badge badge-emerald">${item.thang || '-'}</span></td>
          <td>${item.tieu_muc || '-'}</td>
          <td><strong>${formatSoHD(item.so_hd)}</strong></td>
          <td>${formatDateDDMMYYYY(item.ngay_hd)}</td>
          <td title="${lyDo}">${lyDo.length > 30 ? lyDo.substring(0, 30) + '...' : lyDo}</td>
          <td title="${chiTietHD}">${chiTietHD.length > 30 ? chiTietHD.substring(0, 30) + '...' : chiTietHD}</td>
          <td style="font-weight:600; text-align:right; color:#38bdf8">${formatVND(item.st_no_vat)}</td>
          <td style="font-weight:600; text-align:right; color:#f59e0b">${formatVND(item.vat)}</td>
          <td style="font-weight:700; text-align:right; color:#34d399">${formatVND(item.st_vat)}</td>
        </tr>
      `;
    }).join('');
  }

  // Calculate Grand Totals for Footer Row across all filtered items
  const totalStNoVat = filteredData.reduce((sum, item) => sum + (item.st_no_vat || 0), 0);
  const totalVat = filteredData.reduce((sum, item) => sum + (item.vat || 0), 0);
  const totalStVat = filteredData.reduce((sum, item) => sum + (item.st_vat || 0), 0);

  const tfoot = document.getElementById('detail-tfoot');
  if (tfoot) {
    tfoot.innerHTML = `
      <tr class="table-total-row">
        <td colspan="6" style="text-align:right; font-weight:800; color:var(--accent-cyan);">TỔNG CỘNG (${filteredData.length.toLocaleString('vi-VN')} MỤC):</td>
        <td style="text-align:right; font-weight:800; color:#38bdf8;">${formatVND(totalStNoVat)}</td>
        <td style="text-align:right; font-weight:800; color:#f59e0b;">${formatVND(totalVat)}</td>
        <td style="text-align:right; font-weight:800; color:#34d399;">${formatVND(totalStVat)}</td>
      </tr>
    `;
  }

  // Update Pagination Info
  document.getElementById('table-info').textContent = 
    `Hiển thị ${sorted.length > 0 ? startIdx + 1 : 0} - ${Math.min(startIdx + tableState.pageSize, sorted.length)} trên tổng số ${sorted.length} mục`;

  renderPaginationControls(totalPages);
}

function renderPaginationControls(totalPages) {
  const container = document.getElementById('pagination-btns');
  let html = '';

  html += `<button class="page-btn" ${tableState.page === 1 ? 'disabled' : ''} onclick="changePage(${tableState.page - 1})"><i class="fas fa-chevron-left"></i></button>`;

  for (let p = 1; p <= totalPages; p++) {
    if (p === 1 || p === totalPages || (p >= tableState.page - 1 && p <= tableState.page + 1)) {
      html += `<button class="page-btn ${p === tableState.page ? 'active' : ''}" onclick="changePage(${p})">${p}</button>`;
    } else if (p === tableState.page - 2 || p === tableState.page + 2) {
      html += `<span style="color:var(--text-muted)">...</span>`;
    }
  }

  html += `<button class="page-btn" ${tableState.page === totalPages ? 'disabled' : ''} onclick="changePage(${tableState.page + 1})"><i class="fas fa-chevron-right"></i></button>`;

  container.innerHTML = html;
}

function changePage(page) {
  tableState.page = page;
  renderDataTable();
}

// Export Filtered Data to CSV
function exportToCSV() {
  if (filteredData.length === 0) {
    alert('Không có dữ liệu để xuất!');
    return;
  }

  const headers = ['STT', 'Loại CP', 'Tiểu Mục', 'Số HĐ', 'Ngày HĐ', 'Tháng', 'Lý do TT', 'Chi Tiết', 'Kho', 'Số tiền (chưa VAT)', 'VAT', 'Số tiền (VAT)', 'Ngày đề nghị TT', 'Người thụ hưởng', 'Ngân hàng', 'Năm'];
  
  const csvRows = [headers.join(',')];

  filteredData.forEach(item => {
    const row = [
      item.id,
      `"${item.loai_cp.replace(/"/g, '""')}"`,
      `"${item.tieu_muc.replace(/"/g, '""')}"`,
      `"${formatSoHD(item.so_hd).replace(/"/g, '""')}"`,
      `"${formatDateDDMMYYYY(item.ngay_hd)}"`,
      `"${item.thang}"`,
      `"${item.ly_do.replace(/"/g, '""')}"`,
      `"${item.chi_tiet.replace(/"/g, '""')}"`,
      `"${item.kho.replace(/"/g, '""')}"`,
      item.st_no_vat,
      item.vat,
      item.st_vat,
      `"${item.ngay_tt}"`,
      `"${item.nguoi_thu_huong.replace(/"/g, '""')}"`,
      `"${item.ngan_hang.replace(/"/g, '""')}"`,
      item.nam
    ];
    csvRows.push(row.join(','));
  });

  const blob = new Blob(['\ufeff' + csvRows.join('\n')], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.setAttribute('href', url);
  link.setAttribute('download', `Bao_Cao_Chi_Phi_${currentFilters.year}_${new Date().toISOString().slice(0,10)}.csv`);
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

// Export Filtered Data to Excel (.xlsx)
function exportToExcel() {
  if (!filteredData || filteredData.length === 0) {
    alert('Không có dữ liệu phù hợp để xuất!');
    return;
  }

  // 1. Map data rows with formatted titles and numeric values for amounts
  const exportRows = filteredData.map((item, index) => ({
    'STT': index + 1,
    'Loại Chi Phí': item.loai_cp || '',
    'Tiểu Mục CP': item.tieu_muc || '',
    'Số HĐ': formatSoHD(item.so_hd),
    'Ngày HĐ': formatDateDDMMYYYY(item.ngay_hd),
    'Tháng': item.thang || '',
    'Lý Do Thanh Toán': item.ly_do || '',
    'Chi Tiết HĐ': item.chi_tiet_hd || item.chi_tiet || '',
    'Kho / Địa Điểm': item.kho || '',
    'Số Tiền Chưa VAT (VNĐ)': item.st_no_vat !== undefined && item.st_no_vat !== null ? Number(item.st_no_vat) : 0,
    'VAT (VNĐ)': item.vat !== undefined && item.vat !== null ? Number(item.vat) : 0,
    'Số Tiền VAT (VNĐ)': item.st_vat !== undefined && item.st_vat !== null ? Number(item.st_vat) : 0,
    'Ngày Đề Nghị TT': item.ngay_tt || '',
    'Người Thụ Hưởng': item.nguoi_thu_huong || '',
    'Ngân Hàng': item.ngan_hang || '',
    'Năm': item.nam && item.nam !== 'N/A' ? Number(item.nam) : (item.nam || '')
  }));

  // 2. Append Total Summary row
  const totalStNoVat = filteredData.reduce((sum, item) => sum + (Number(item.st_no_vat) || 0), 0);
  const totalVat = filteredData.reduce((sum, item) => sum + (Number(item.vat) || 0), 0);
  const totalStVat = filteredData.reduce((sum, item) => sum + (Number(item.st_vat) || 0), 0);

  exportRows.push({
    'STT': 'TỔNG CỘNG',
    'Loại Chi Phí': `Tổng số ${filteredData.length.toLocaleString('vi-VN')} mục`,
    'Tiểu Mục CP': '',
    'Số HĐ': '',
    'Ngày HĐ': '',
    'Tháng': '',
    'Lý Do Thanh Toán': '',
    'Chi Tiết HĐ': '',
    'Kho / Địa Điểm': '',
    'Số Tiền Chưa VAT (VNĐ)': totalStNoVat,
    'VAT (VNĐ)': totalVat,
    'Số Tiền VAT (VNĐ)': totalStVat,
    'Ngày Đề Nghị TT': '',
    'Người Thụ Hưởng': '',
    'Ngân Hàng': '',
    'Năm': ''
  });

  if (typeof XLSX !== 'undefined') {
    try {
      const worksheet = XLSX.utils.json_to_sheet(exportRows);

      // Auto-fit column widths
      worksheet['!cols'] = [
        { wch: 12 }, // STT / TỔNG CỘNG
        { wch: 28 }, // Loại Chi Phí
        { wch: 22 }, // Tiểu Mục CP
        { wch: 16 }, // Số HĐ
        { wch: 14 }, // Ngày HĐ
        { wch: 10 }, // Tháng
        { wch: 45 }, // Lý Do Thanh Toán
        { wch: 38 }, // Chi Tiết HĐ
        { wch: 25 }, // Kho / Địa Điểm
        { wch: 24 }, // Số Tiền Chưa VAT
        { wch: 18 }, // VAT
        { wch: 24 }, // Số Tiền VAT
        { wch: 18 }, // Ngày Đề Nghị TT
        { wch: 32 }, // Người Thụ Hưởng
        { wch: 25 }, // Ngân Hàng
        { wch: 10 }  // Năm
      ];

      // Format financial columns J, K, L with number format #,##0
      const range = XLSX.utils.decode_range(worksheet['!ref']);
      for (let R = range.s.r + 1; R <= range.e.r; ++R) {
        ['J', 'K', 'L'].forEach(col => {
          const cell = worksheet[col + (R + 1)];
          if (cell && typeof cell.v === 'number') {
            cell.z = '#,##0';
          }
        });
      }

      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, 'Chi Tiết Chi Phí');

      const now = new Date();
      const timestamp = now.getFullYear() +
        String(now.getMonth() + 1).padStart(2, '0') +
        String(now.getDate()).padStart(2, '0') + '_' +
        String(now.getHours()).padStart(2, '0') +
        String(now.getMinutes()).padStart(2, '0');

      const fileName = `Bao_Cao_Chi_Phi_Loc_${timestamp}.xlsx`;
      XLSX.writeFile(workbook, fileName);
      return;
    } catch (err) {
      console.error('SheetJS Export Error:', err);
    }
  }

  // Fallback to XML Spreadsheet (.xls) if SheetJS is unavailable
  exportToExcelXML(exportRows);
}

// Fallback XML Spreadsheet generator for Excel compatibility
function exportToExcelXML(dataRows) {
  if (!dataRows || dataRows.length === 0) return;
  const keys = Object.keys(dataRows[0]);

  let xml = '<?xml version="1.0" encoding="UTF-8"?>\n';
  xml += '<?mso-application progid="Excel.Sheet"?>\n';
  xml += '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"\n';
  xml += ' xmlns:o="urn:schemas-microsoft-com:office:office"\n';
  xml += ' xmlns:x="urn:schemas-microsoft-com:office:excel"\n';
  xml += ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n';
  xml += '<Styles>\n';
  xml += ' <Style ss:ID="Header"><Font ss:Bold="1" ss:Color="#FFFFFF"/><Interior ss:Color="#059669" ss:Pattern="Solid"/></Style>\n';
  xml += ' <Style ss:ID="Number"><NumberFormat ss:Format="#,##0"/></Style>\n';
  xml += ' <Style ss:ID="Total"><Font ss:Bold="1"/><Interior ss:Color="#D1FAE5" ss:Pattern="Solid"/><NumberFormat ss:Format="#,##0"/></Style>\n';
  xml += '</Styles>\n';
  xml += '<Worksheet ss:Name="Bao Cao Chi Phi">\n';
  xml += '<Table>\n';

  // Header Row
  xml += '<Row>\n';
  keys.forEach(k => {
    xml += ` <Cell ss:StyleID="Header"><Data ss:Type="String">${escapeXml(k)}</Data></Cell>\n`;
  });
  xml += '</Row>\n';

  // Data Rows
  dataRows.forEach(row => {
    const isTotal = row['STT'] === 'TỔNG CỘNG';
    xml += '<Row>\n';
    keys.forEach(k => {
      const val = row[k];
      const isNum = typeof val === 'number';
      const style = isTotal ? 'ss:StyleID="Total"' : (isNum ? 'ss:StyleID="Number"' : '');
      const type = isNum ? 'Number' : 'String';
      xml += ` <Cell ${style}><Data ss:Type="${type}">${escapeXml(String(val !== undefined && val !== null ? val : ''))}</Data></Cell>\n`;
    });
    xml += '</Row>\n';
  });

  xml += '</Table>\n</Worksheet>\n</Workbook>';

  const blob = new Blob(['\ufeff' + xml], { type: 'application/vnd.ms-excel;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `Bao_Cao_Chi_Phi_Loc_${new Date().toISOString().slice(0, 10)}.xls`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
}

function escapeXml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}
