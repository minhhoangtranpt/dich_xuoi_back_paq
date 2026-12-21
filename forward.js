// ============================================================================
// Trang Dịch xuôi độc lập — Chuyển ngữ Back-PAQ-10 (forward.js)
// Tích hợp đầy đủ lõi xác thực (Google & Microsoft), đồng bộ Firestore,
// tự động lưu dạng bảng Excel và xuất Excel bản đã gửi (không cần common.js)
// ============================================================================

import { initializeApp } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-app.js";
import {
  getAuth,
  GoogleAuthProvider,
  OAuthProvider,
  signInWithPopup,
  signInWithRedirect,
  getRedirectResult,
  signOut,
  onAuthStateChanged
} from "https://www.gstatic.com/firebasejs/11.6.1/firebase-auth.js";
import {
  getFirestore,
  doc,
  setDoc,
  onSnapshot,
  collection,
  getDocs,
  serverTimestamp
} from "https://www.gstatic.com/firebasejs/11.6.1/firebase-firestore.js";

// ============================================================================
// 1. CẤU HÌNH FIREBASE & HẰNG SỐ HỆ THỐNG
// ============================================================================
const MANUAL_FIREBASE_CONFIG = {
  apiKey: "AIzaSyDTcb9gUB0bNRe9EKXhk0pTdc_gLlJe4l8",
  authDomain: "chuyen-ngu-back-paq.firebaseapp.com",
  projectId: "chuyen-ngu-back-paq",
  storageBucket: "chuyen-ngu-back-paq.firebasestorage.app",
  messagingSenderId: "265825247311",
  appId: "1:265825247311:web:a4c1c38e2bec1ba82e0a3a",
  measurementId: "G-FYMM0VVRYS"
};

const appId = typeof __app_id !== 'undefined' ? __app_id : 'chuyen-ngu-back-paq';
const firebaseConfig =
  typeof __firebase_config !== 'undefined'
    ? JSON.parse(__firebase_config)
    : MANUAL_FIREBASE_CONFIG;

// Danh sách Email duy nhất được phép giữ quyền Điều phối viên
const ALLOWED_COORDINATOR_EMAILS = [
  'hoangtran1483@gmail.com',
  'nghiencuukhoahoc.ltv@gmail.com'
];

function isAllowedCoordinatorEmail(email) {
  return ALLOWED_COORDINATOR_EMAILS.includes(String(email || '').trim().toLowerCase());
}

// Lấy email an toàn cho cả tài khoản Google và Microsoft (dự phòng từ providerData nếu user.email trống)
function getUserEmail(user) {
  if (!user) return '';
  if (user.email) return String(user.email).trim().toLowerCase();
  if (Array.isArray(user.providerData)) {
    const found = user.providerData.find(p => p && p.email);
    if (found && found.email) return String(found.email).trim().toLowerCase();
  }
  return '';
}

const DEFAULT_SOURCE_ITEMS = [
  { id: 'TITLE', group: 'A', groupLabel: 'Tiêu đề & Hướng dẫn', source: 'Back pain attitudes questionnaire - 10 item' },
  { id: 'INST_1', group: 'A', groupLabel: 'Tiêu đề & Hướng dẫn', source: 'Please answer all questions' },
  { id: 'INST_2', group: 'A', groupLabel: 'Tiêu đề & Hướng dẫn', source: 'Mark your answers like this ☑' },
  { id: 'INST_3', group: 'A', groupLabel: 'Tiêu đề & Hướng dẫn', source: 'If you make a mistake, do this ☒ then tick the correct response ☑' },
  { id: 'SCALE_PROMPT', group: 'A', groupLabel: 'Tiêu đề & Hướng dẫn', source: 'Please rate each statement as:' },
  { id: 'SCALE_1', group: 'B', groupLabel: 'Thang đo 5 mức độ', source: 'False' },
  { id: 'SCALE_2', group: 'B', groupLabel: 'Thang đo 5 mức độ', source: 'Possibly false' },
  { id: 'SCALE_3', group: 'B', groupLabel: 'Thang đo 5 mức độ', source: 'Unsure' },
  { id: 'SCALE_4', group: 'B', groupLabel: 'Thang đo 5 mức độ', source: 'Possibly true' },
  { id: 'SCALE_5', group: 'B', groupLabel: 'Thang đo 5 mức độ', source: 'True' },
  { id: 'SEC_1', group: 'C', groupLabel: 'Các phần & 10 mục', source: 'These questions are about your own back' },
  { id: 'ITEM_1', group: 'C', groupLabel: 'Các phần & 10 mục', source: '1. It is easy to injure your back' },
  { id: 'ITEM_2', group: 'C', groupLabel: 'Các phần & 10 mục', source: '2. You could injure your back if you are not careful' },
  { id: 'SEC_2', group: 'C', groupLabel: 'Các phần & 10 mục', source: 'These questions are about back pain in general' },
  { id: 'ITEM_3', group: 'C', groupLabel: 'Các phần & 10 mục', source: '3. Back pain means that you have injured your back' },
  { id: 'ITEM_4', group: 'C', groupLabel: 'Các phần & 10 mục', source: '4. A twinge in your back can be the first sign of a serious injury' },
  { id: 'SEC_3', group: 'C', groupLabel: 'Các phần & 10 mục', source: 'These questions are about what you should do if you have back pain' },
  { id: 'ITEM_5', group: 'C', groupLabel: 'Các phần & 10 mục', source: '5. If you have back pain you should avoid exercise' },
  { id: 'ITEM_6', group: 'C', groupLabel: 'Các phần & 10 mục', source: '6. If you have back pain you should try to stay active' },
  { id: 'SEC_4', group: 'C', groupLabel: 'Các phần & 10 mục', source: 'These questions are about recovering from back pain' },
  { id: 'ITEM_7', group: 'C', groupLabel: 'Các phần & 10 mục', source: '7. Focussing on things other than your back helps you to recover from back pain' },
  { id: 'ITEM_8', group: 'C', groupLabel: 'Các phần & 10 mục', source: '8. Expecting your back pain to get better helps you to recover from back pain' },
  { id: 'ITEM_9', group: 'C', groupLabel: 'Các phần & 10 mục', source: '9. Once you have had back pain there is always a weakness' },
  { id: 'ITEM_10', group: 'C', groupLabel: 'Các phần & 10 mục', source: '10. There is a high chance that an episode of back pain will not resolve' }
];

// ============================================================================
// 2. BIẾN KẾT NỐI, THAM CHIẾU FIRESTORE & TRẠNG THÁI ỨNG DỤNG
// ============================================================================
let app = null;
let auth = null;
let db = null;
let fbUser = null;
let isCloudConnected = false;
let activeUnsubscribers = [];
let pendingProfileUser = null;
let autoSaveTimer = null;
let isAutoSaving = false;
let hasQueuedAutoSave = false;
let sheetJsPromise = null;

function isCloudReady() {
  return Boolean(isCloudConnected && db && fbUser);
}

function getAccountsCol() {
  return collection(db, 'artifacts', appId, 'public', 'data', 'beaton_accounts');
}
function getAccountDoc(id) {
  return doc(db, 'artifacts', appId, 'public', 'data', 'beaton_accounts', id);
}
function getItemsCol() {
  return collection(db, 'artifacts', appId, 'public', 'data', 'beaton_items');
}
function getForwardDraftDoc(translatorKey) {
  return doc(db, 'artifacts', appId, 'public', 'data', 'beaton_forward_drafts', translatorKey);
}
function getSubmissionHistoryCol() {
  return collection(db, 'artifacts', appId, 'public', 'data', 'beaton_submission_history');
}
function getSubmissionHistoryDoc(versionId) {
  return doc(db, 'artifacts', appId, 'public', 'data', 'beaton_submission_history', versionId);
}

function createEmptyItemsMap() {
  const map = {};
  DEFAULT_SOURCE_ITEMS.forEach((item, idx) => {
    map[item.id] = {
      id: item.id,
      order: idx,
      group: item.group,
      groupLabel: item.groupLabel,
      source: item.source
    };
  });
  return map;
}

const state = {
  currentUser: null,
  filterGroup: 'ALL',
  items: createEmptyItemsMap(),
  myDraftItems: {},
  mySubmissions: [],
  itemDrafts: {}
};

function getMyTranslatorKey() {
  if (state.currentUser && state.currentUser.id) return state.currentUser.id;
  if (fbUser && fbUser.uid) return fbUser.uid;
  return '';
}

// ============================================================================
// 3. TIỆN ÍCH ĐỊNH DẠNG TÊN, HỌC HÀM/HỌC VỊ, VĂN BẢN & THỜI GIAN
// ============================================================================
function getDegreeAbbreviation(degree) {
  const raw = String(degree || '').trim();
  if (!raw) return '';
  const match = raw.match(/\(([^)]+)\)/);
  const abbr = (match ? match[1] : raw).trim();
  if (!abbr) return '';
  return abbr.endsWith('.') ? abbr : `${abbr}.`;
}

function formatFullNameWithDegree(name, degree = '') {
  const cleanName = String(name || '').trim();
  if (!cleanName) return '';
  const abbr = getDegreeAbbreviation(degree);
  if (!abbr) return cleanName;
  if (cleanName.toLowerCase().startsWith(abbr.toLowerCase())) {
    return cleanName;
  }
  return `${abbr} ${cleanName}`;
}

function getOrderedItemIds() {
  return Object.values(state.items)
    .filter(i => i.id !== 'ATTRIBUTION')
    .sort((a, b) => (a.order ?? 9999) - (b.order ?? 9999))
    .map(i => i.id);
}

function stripLeadingNumber(text) {
  return String(text || '').replace(/^\s*\d+\.\s*/, '');
}

// Định dạng kiểu viết hoa chữ cái đầu câu (Sentence case)
function toSentenceCase(text) {
  const clean = String(text || '').trim();
  if (!clean) return '';
  const lower = clean.toLowerCase();
  return lower.replace(/\p{L}/u, (ch) => ch.toUpperCase());
}

function getTimestampMs(val) {
  if (!val) return 0;
  try {
    if (typeof val.toDate === 'function') return val.toDate().getTime();
    if (typeof val === 'object' && typeof val.seconds === 'number') return val.seconds * 1000;
    const d = new Date(val);
    return isNaN(d.getTime()) ? 0 : d.getTime();
  } catch (_) {
    return 0;
  }
}

function formatSavedTime(val) {
  const ms = getTimestampMs(val);
  if (!ms) return '';
  try {
    return new Date(ms).toLocaleString('vi-VN', {
      hour: '2-digit',
      minute: '2-digit',
      day: '2-digit',
      month: '2-digit',
      year: 'numeric'
    });
  } catch (_) {
    return '';
  }
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

function escapeAttr(str) {
  return String(str || '').replace(/'/g, "\\'").replace(/"/g, '&quot;');
}

function showToast(message, type = 'info') {
  const container = document.getElementById('toast-container');
  if (!container) return;
  const colors = {
    success: 'bg-emerald-600 text-white',
    error: 'bg-rose-600 text-white',
    info: 'bg-sky-700 text-white'
  };
  const toast = document.createElement('div');
  toast.className = `pointer-events-auto px-4 py-2.5 rounded-xl shadow-lg text-sm font-medium transition-all duration-300 ${colors[type] || colors.info}`;
  toast.textContent = message;
  container.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = '0';
    setTimeout(() => toast.remove(), 300);
  }, 4500);
}

// ============================================================================
// 4. QUẢN LÝ MÀN HÌNH, ĐĂNG NHẬP GOOGLE/MICROSOFT & THIẾT LẬP HỒ SƠ
// ============================================================================
function hideLoadingScreen() {
  const loader = document.getElementById('loading-screen');
  if (loader) loader.classList.add('hidden');
}

function showLoginScreen(errorMessage = '') {
  hideLoadingScreen();
  pendingProfileUser = null;
  const setupEl = document.getElementById('profile-setup-screen');
  if (setupEl) setupEl.classList.add('hidden');
  const workEl = document.getElementById('workspace-wrapper');
  if (workEl) workEl.classList.add('hidden');
  const loginEl = document.getElementById('login-screen');
  if (loginEl) loginEl.classList.remove('hidden');

  const btn = document.getElementById('google-login-btn');
  const btnText = document.getElementById('google-login-btn-text');
  if (btn) btn.disabled = false;
  if (btnText) btnText.textContent = 'Đăng nhập bằng Google';

  const msBtn = document.getElementById('microsoft-login-btn');
  const msBtnText = document.getElementById('microsoft-login-btn-text');
  if (msBtn) msBtn.disabled = false;
  if (msBtnText) msBtnText.textContent = 'Đăng nhập bằng Microsoft';

  const errBox = document.getElementById('login-error');
  if (errBox) {
    if (errorMessage) {
      errBox.textContent = errorMessage;
      errBox.classList.remove('hidden');
    } else {
      errBox.classList.add('hidden');
    }
  }
}

function showProfileSetupScreen(profileDraft) {
  hideLoadingScreen();
  pendingProfileUser = profileDraft;
  const loginEl = document.getElementById('login-screen');
  if (loginEl) loginEl.classList.add('hidden');
  const workEl = document.getElementById('workspace-wrapper');
  if (workEl) workEl.classList.add('hidden');
  const setupEl = document.getElementById('profile-setup-screen');
  if (setupEl) setupEl.classList.remove('hidden');

  const nameEl = document.getElementById('setup-name');
  if (nameEl) {
    nameEl.value = (profileDraft && profileDraft.name) || '';
    setTimeout(() => nameEl.focus(), 50);
  }
  const degreeEl = document.getElementById('setup-degree');
  if (degreeEl) degreeEl.value = (profileDraft && profileDraft.degree) || '';
  const specEl = document.getElementById('setup-specialty');
  if (specEl) specEl.value = (profileDraft && profileDraft.specialty) || '';
  const orgEl = document.getElementById('setup-org');
  if (orgEl) orgEl.value = (profileDraft && profileDraft.org) || '';
  const emailEl = document.getElementById('setup-email');
  if (emailEl) emailEl.value = (profileDraft && profileDraft.email) || '';

  const errEl = document.getElementById('setup-error');
  if (errEl) errEl.classList.add('hidden');

  const btnEl = document.getElementById('setup-submit-btn');
  if (btnEl) {
    btnEl.disabled = false;
    btnEl.textContent = 'Xác nhận & Bắt đầu dịch';
  }
}

function showWorkspace() {
  hideLoadingScreen();
  const loginEl = document.getElementById('login-screen');
  if (loginEl) loginEl.classList.add('hidden');
  const setupEl = document.getElementById('profile-setup-screen');
  if (setupEl) setupEl.classList.add('hidden');
  const workEl = document.getElementById('workspace-wrapper');
  if (workEl) workEl.classList.remove('hidden');
  updateHeaderUserBar();
  renderForwardPage();
}

function updateHeaderUserBar() {
  const nameEl = document.getElementById('user-display-name');
  if (!nameEl || !state.currentUser) return;
  const email = getUserEmail(fbUser) || state.currentUser.email || '';
  const displayName = formatFullNameWithDegree(state.currentUser.name, state.currentUser.degree) || email || '—';
  nameEl.innerHTML = `
    <div class="text-xs font-bold text-sky-950 leading-tight">${escapeHtml(displayName)}</div>
    ${email ? `<div class="text-[11px] font-mono text-sky-700 leading-tight">${escapeHtml(email)}</div>` : ''}
  `;
}

function stopRealtimeListeners() {
  activeUnsubscribers.forEach(fn => {
    try { fn(); } catch (_) {}
  });
  activeUnsubscribers = [];
}

function formatAuthError(err, providerLabel = 'tài khoản') {
  if (!err || !err.code) return `Đăng nhập bằng ${providerLabel} thất bại. Vui lòng thử lại.`;
  switch (err.code) {
    case 'auth/popup-closed-by-user':
    case 'auth/cancelled-popup-request':
      return `Bạn đã đóng cửa sổ đăng nhập ${providerLabel} trước khi hoàn tất.`;
    case 'auth/operation-not-allowed':
      return `Phương thức đăng nhập bằng ${providerLabel} chưa được kích hoạt trên hệ thống.`;
    case 'auth/unauthorized-domain':
      return 'Tên miền hiện tại chưa được cấp phép đăng nhập.';
    case 'auth/account-exists-with-different-credential':
      return 'Địa chỉ email này đã được đăng nhập bằng phương thức khác (ví dụ Google hoặc Microsoft). Vui lòng dùng lại đúng phương thức trước đó.';
    case 'auth/network-request-failed':
      return 'Lỗi kết nối mạng. Vui lòng kiểm tra Internet và thử lại.';
    default:
      return `Đăng nhập bằng ${providerLabel} thất bại (${err.code}).`;
  }
}

function setLoginButtonsConnecting(activeProvider) {
  const gBtn = document.getElementById('google-login-btn');
  const gText = document.getElementById('google-login-btn-text');
  const msBtn = document.getElementById('microsoft-login-btn');
  const msText = document.getElementById('microsoft-login-btn-text');

  if (gBtn) gBtn.disabled = true;
  if (msBtn) msBtn.disabled = true;

  if (activeProvider === 'google' && gText) {
    gText.textContent = 'Đang kết nối Google...';
  }
  if (activeProvider === 'microsoft' && msText) {
    msText.textContent = 'Đang kết nối Microsoft...';
  }
}

async function signInWithOAuthProvider(provider, providerKey, providerLabel) {
  const errBox = document.getElementById('login-error');

  if (!auth) {
    showLoginScreen('Chưa kết nối được hệ thống xác thực.');
    return;
  }

  if (errBox) errBox.classList.add('hidden');
  setLoginButtonsConnecting(providerKey);

  try {
    await signInWithPopup(auth, provider);
  } catch (err) {
    console.error(`${providerLabel} login error:`, err);
    if (err.code === 'auth/popup-blocked') {
      try {
        await signInWithRedirect(auth, provider);
        return;
      } catch (redirErr) {
        console.error(`${providerLabel} redirect login error:`, redirErr);
        showLoginScreen(formatAuthError(redirErr, providerLabel));
      }
    } else {
      showLoginScreen(formatAuthError(err, providerLabel));
    }
  }
}

async function handleGoogleLogin() {
  const provider = new GoogleAuthProvider();
  provider.setCustomParameters({ prompt: 'select_account' });
  await signInWithOAuthProvider(provider, 'google', 'Google');
}

async function handleMicrosoftLogin() {
  const provider = new OAuthProvider('microsoft.com');
  provider.setCustomParameters({ prompt: 'select_account' });
  await signInWithOAuthProvider(provider, 'microsoft', 'Microsoft');
}

function initForwardAuth() {
  if (!firebaseConfig || !firebaseConfig.apiKey) {
    isCloudConnected = false;
    const notice = document.getElementById('firebase-config-notice');
    if (notice) notice.classList.remove('hidden');
    showLoginScreen();
    return;
  }

  try {
    app = initializeApp(firebaseConfig);
    auth = getAuth(app);
    db = getFirestore(app);
    isCloudConnected = true;

    getRedirectResult(auth).catch((err) => {
      console.error('OAuth redirect result error:', err);
      showLoginScreen(formatAuthError(err, 'tài khoản'));
    });

    let resolvedFirstAuth = false;
    const fallbackTimer = setTimeout(() => {
      if (!resolvedFirstAuth) showLoginScreen();
    }, 6000);

    onAuthStateChanged(auth, async (user) => {
      resolvedFirstAuth = true;
      clearTimeout(fallbackTimer);

      if (!user || user.isAnonymous) {
        if (user && user.isAnonymous) {
          try { await signOut(auth); } catch (_) {}
        }
        fbUser = null;
        state.currentUser = null;
        stopRealtimeListeners();
        showLoginScreen();
        return;
      }

      fbUser = user;
      try {
        await resolveForwardUserProfile(user);
      } catch (err) {
        console.error('Lỗi tải hồ sơ người dịch:', err);
        showLoginScreen('Không thể đọc dữ liệu tài khoản từ hệ thống. Vui lòng kiểm tra kết nối và thử lại.');
      }
    });
  } catch (err) {
    console.error('Lỗi khởi tạo Firebase:', err);
    isCloudConnected = false;
    showLoginScreen();
  }
}

async function resolveForwardUserProfile(user) {
  const emailLower = getUserEmail(user);
  const isAllowedCoordinator = isAllowedCoordinatorEmail(emailLower);
  const snap = await getDocs(getAccountsCol());
  const allAccounts = [];
  snap.forEach(d => allAccounts.push({ id: d.id, ...d.data() }));

  let matched = allAccounts.find(
    a => a.id === user.uid || a.authUid === user.uid || (a.email && a.email.trim().toLowerCase() === emailLower)
  );

  // Chưa có hồ sơ -> mở biểu mẫu nhập thông tin lần đầu
  if (!matched) {
    showProfileSetupScreen({
      id: user.uid,
      authUid: user.uid,
      email: emailLower,
      role: isAllowedCoordinator ? 'coordinator' : 'forward',
      name: user.displayName || '',
      degree: '',
      specialty: '',
      org: '',
      profileCompleted: false
    });
    return;
  }

  // Bảo vệ khóa phân quyền: tài khoản ngoài 2 email điều phối luôn giữ vai trò forward
  if (!isAllowedCoordinator && (matched.role === 'coordinator' || matched.role === 't12')) {
    matched.role = 'forward';
    try {
      await setDoc(getAccountDoc(matched.id), { role: 'forward' }, { merge: true });
    } catch (_) {}
  }

  // Nếu chưa hoàn tất hồ sơ lần đầu -> yêu cầu nhập họ tên
  if (matched.profileCompleted === false || !String(matched.name || '').trim()) {
    showProfileSetupScreen({
      ...matched,
      role: isAllowedCoordinator ? 'coordinator' : 'forward',
      authUid: user.uid,
      email: emailLower
    });
    return;
  }

  if (matched.authUid !== user.uid) {
    matched.authUid = user.uid;
    try {
      await setDoc(getAccountDoc(matched.id), { authUid: user.uid }, { merge: true });
    } catch (_) {}
  }

  state.currentUser = matched;
  state.filterGroup = 'ALL';
  startRealtimeListeners();
  showWorkspace();
}

async function handleProfileSetupSubmit(e) {
  if (e && typeof e.preventDefault === 'function') e.preventDefault();
  if (!fbUser || !pendingProfileUser) {
    showLoginScreen('Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');
    return;
  }

  const nameEl = document.getElementById('setup-name');
  const degreeEl = document.getElementById('setup-degree');
  const specEl = document.getElementById('setup-specialty');
  const orgEl = document.getElementById('setup-org');
  const errEl = document.getElementById('setup-error');
  const btnEl = document.getElementById('setup-submit-btn');

  const fullName = (nameEl ? nameEl.value : '').trim();
  const degreeVal = (degreeEl ? degreeEl.value : '').trim();
  const specialtyVal = (specEl ? specEl.value : '').trim();
  const orgVal = (orgEl ? orgEl.value : '').trim();

  if (!fullName) {
    if (errEl) {
      errEl.textContent = 'Vui lòng nhập đầy đủ họ và tên của bạn.';
      errEl.classList.remove('hidden');
    }
    if (nameEl) nameEl.focus();
    return;
  }

  if (errEl) errEl.classList.add('hidden');
  if (btnEl) {
    btnEl.disabled = true;
    btnEl.textContent = 'Đang lưu thông tin...';
  }

  const lockedEmail = getUserEmail(fbUser) || (pendingProfileUser.email || '').trim().toLowerCase();
  const completedProfile = {
    ...pendingProfileUser,
    id: pendingProfileUser.id || fbUser.uid,
    authUid: fbUser.uid,
    email: lockedEmail,
    role: isAllowedCoordinatorEmail(lockedEmail) ? 'coordinator' : 'forward',
    name: fullName,
    degree: degreeVal,
    specialty: specialtyVal,
    org: orgVal,
    profileCompleted: true
  };

  try {
    if (db) {
      await setDoc(getAccountDoc(completedProfile.id), completedProfile, { merge: true });
    }
    state.currentUser = completedProfile;
    state.filterGroup = 'ALL';
    pendingProfileUser = null;
    startRealtimeListeners();
    showWorkspace();
    showToast(`Chào mừng ${formatFullNameWithDegree(fullName, degreeVal)}!`, 'success');
  } catch (err) {
    console.error('Lỗi lưu thông tin lần đầu:', err);
    if (errEl) {
      errEl.textContent = 'Không thể lưu thông tin lên hệ thống. Vui lòng thử lại.';
      errEl.classList.remove('hidden');
    }
    if (btnEl) {
      btnEl.disabled = false;
      btnEl.textContent = 'Xác nhận & Bắt đầu dịch';
    }
  }
}

// ============================================================================
// 4B. CHỈNH SỬA THÔNG TIN CÁ NHÂN NGƯỜI DỊCH
// ============================================================================
function openProfileEditModal() {
  if (!state.currentUser) return;
  const nameEl = document.getElementById('edit-profile-name');
  const degreeEl = document.getElementById('edit-profile-degree');
  const specEl = document.getElementById('edit-profile-specialty');
  const orgEl = document.getElementById('edit-profile-org');
  const emailEl = document.getElementById('edit-profile-email');
  const errEl = document.getElementById('edit-profile-error');
  const btnEl = document.getElementById('edit-profile-submit-btn');

  if (nameEl) nameEl.value = state.currentUser.name || '';
  if (degreeEl) degreeEl.value = state.currentUser.degree || '';
  if (specEl) specEl.value = state.currentUser.specialty || '';
  if (orgEl) orgEl.value = state.currentUser.org || '';
  if (emailEl) emailEl.value = getUserEmail(fbUser) || state.currentUser.email || '';
  if (errEl) errEl.classList.add('hidden');
  if (btnEl) {
    btnEl.disabled = false;
    btnEl.textContent = 'Lưu thông tin';
  }
  openModal('profile-edit-modal');
  if (nameEl) setTimeout(() => nameEl.focus(), 50);
}

async function handleProfileEditSubmit(e) {
  if (e && typeof e.preventDefault === 'function') e.preventDefault();
  if (!state.currentUser || !isCloudReady()) {
    showToast('Chưa kết nối máy chủ dữ liệu.', 'error');
    return;
  }

  const nameEl = document.getElementById('edit-profile-name');
  const degreeEl = document.getElementById('edit-profile-degree');
  const specEl = document.getElementById('edit-profile-specialty');
  const orgEl = document.getElementById('edit-profile-org');
  const errEl = document.getElementById('edit-profile-error');
  const btnEl = document.getElementById('edit-profile-submit-btn');

  const fullName = (nameEl ? nameEl.value : '').trim();
  const degreeVal = (degreeEl ? degreeEl.value : '').trim();
  const specialtyVal = (specEl ? specEl.value : '').trim();
  const orgVal = (orgEl ? orgEl.value : '').trim();

  if (!fullName) {
    if (errEl) {
      errEl.textContent = 'Vui lòng nhập đầy đủ họ và tên của bạn.';
      errEl.classList.remove('hidden');
    }
    if (nameEl) nameEl.focus();
    return;
  }

  if (errEl) errEl.classList.add('hidden');
  if (btnEl) {
    btnEl.disabled = true;
    btnEl.textContent = 'Đang lưu...';
  }

  const accountId = state.currentUser.id || fbUser.uid;
  const lockedEmail = getUserEmail(fbUser) || (state.currentUser.email || '').trim().toLowerCase();
  const patch = {
    name: fullName,
    degree: degreeVal,
    specialty: specialtyVal,
    org: orgVal,
    email: lockedEmail,
    authUid: fbUser.uid,
    profileCompleted: true
  };

  try {
    await setDoc(getAccountDoc(accountId), patch, { merge: true });
    state.currentUser = { ...state.currentUser, ...patch };

    // Đồng bộ tên hiển thị sang bản nháp dịch xuôi để Điều phối viên thấy ngay
    const myKey = getMyTranslatorKey();
    const displayName = formatFullNameWithDegree(fullName, degreeVal) || lockedEmail;
    try {
      await setDoc(getForwardDraftDoc(myKey), {
        translatorId: myKey,
        translatorName: displayName,
        translatorEmail: lockedEmail
      }, { merge: true });
    } catch (_) {}

    updateHeaderUserBar();
    closeModal('profile-edit-modal');
    showToast('Đã cập nhật thông tin cá nhân thành công.', 'success');
  } catch (err) {
    console.error('Lỗi cập nhật thông tin cá nhân:', err);
    if (errEl) {
      errEl.textContent = 'Không thể lưu thông tin. Vui lòng thử lại.';
      errEl.classList.remove('hidden');
    }
    if (btnEl) {
      btnEl.disabled = false;
      btnEl.textContent = 'Lưu thông tin';
    }
  }
}

async function handleLogout() {
  clearTimeout(autoSaveTimer);
  stopRealtimeListeners();
  pendingProfileUser = null;
  state.currentUser = null;
  state.myDraftItems = {};
  state.mySubmissions = [];
  state.itemDrafts = {};
  try {
    if (auth) await signOut(auth);
  } catch (err) {
    console.error('Sign out error:', err);
  }
  showLoginScreen();
  showToast('Đã đăng xuất khỏi tài khoản.', 'info');
}

// ============================================================================
// 5. ĐỒNG BỘ THỜI GIAN THỰC FIRESTORE (CHỈ DỮ LIỆU CỦA CHÍNH NGƯỜI DỊCH)
// ============================================================================
function startRealtimeListeners() {
  stopRealtimeListeners();
  if (!db || !fbUser) return;

  const myKey = getMyTranslatorKey();
  const myEmail = getUserEmail(fbUser) || ((state.currentUser && state.currentUser.email) || '').trim().toLowerCase();

  // 1. Lắng nghe hồ sơ tài khoản để đồng bộ tên/học vị
  const unsubMe = onSnapshot(
    getAccountDoc(myKey),
    (snap) => {
      if (snap.exists()) {
        state.currentUser = { id: snap.id, ...snap.data() };
        updateHeaderUserBar();
      }
    },
    (err) => console.error('Account snapshot error:', err)
  );

  // 2. Lắng nghe danh sách mục gốc
  const unsubItems = onSnapshot(
    getItemsCol(),
    (snap) => {
      snap.forEach(d => {
        const id = d.id;
        const incoming = d.data();
        if (state.items[id]) {
          state.items[id] = { ...state.items[id], ...incoming };
        } else {
          state.items[id] = {
            id,
            order: incoming.order ?? Object.keys(state.items).length,
            group: incoming.group || 'CUSTOM',
            groupLabel: incoming.groupLabel || 'Mục bổ sung',
            source: incoming.source || '',
            ...incoming
          };
        }
      });
      if (state.currentUser) smartRefreshUI();
    },
    (err) => console.error('Items snapshot error:', err)
  );

  // 3. Lắng nghe bản nháp của chính người dịch (làm mù tuyệt đối)
  const unsubDraft = onSnapshot(
    getForwardDraftDoc(myKey),
    (snap) => {
      state.myDraftItems = (snap.exists() && snap.data().items) ? { ...snap.data().items } : {};
      if (state.currentUser) smartRefreshUI();
    },
    (err) => console.error('My forward draft snapshot error:', err)
  );

  // 4. Lắng nghe lịch sử bản dịch đã gửi của chính người dịch
  const unsubHistory = onSnapshot(
    getSubmissionHistoryCol(),
    (snap) => {
      const list = [];
      snap.forEach(d => {
        const rec = { id: d.id, ...d.data() };
        const rk = String(rec.roleKey || '').trim().toLowerCase();
        const isForwardRec = !rk || rk === 'forward' || rk === 't1' || rk === 't2';
        if (!isForwardRec) return;

        const recEmail = String(rec.submittedByEmail || '').trim().toLowerCase();
        const isMine =
          (rec.translatorKey && (rec.translatorKey === myKey || rec.translatorKey === fbUser.uid)) ||
          (rec.submittedByUid && rec.submittedByUid === fbUser.uid) ||
          (recEmail && myEmail && recEmail === myEmail);

        if (isMine) list.push(rec);
      });
      list.sort((a, b) => getTimestampMs(b.serverTimestamp || b.submittedAt) - getTimestampMs(a.serverTimestamp || a.submittedAt));
      state.mySubmissions = list;

      if (state.currentUser) {
        smartRefreshUI();
        const modal = document.getElementById('submitted-preview-modal');
        if (modal && !modal.classList.contains('hidden')) {
          renderSubmittedModalContent();
        }
      }
    },
    (err) => console.error('Submission history snapshot error:', err)
  );

  activeUnsubscribers = [unsubMe, unsubItems, unsubDraft, unsubHistory];
}

function smartRefreshUI() {
  const activeEl = document.activeElement;
  const isTyping = activeEl && (activeEl.tagName === 'TEXTAREA' || activeEl.tagName === 'INPUT');
  if (!isTyping) {
    renderForwardPage();
    return;
  }
  document.querySelectorAll('[data-bind-forward]').forEach(el => {
    if (el === activeEl) return;
    const [itemId, prop] = el.getAttribute('data-bind-forward').split(':');
    if (!(state.itemDrafts[itemId] && prop in state.itemDrafts[itemId])) {
      const savedVal = getSavedForwardEntry(itemId)[prop] || '';
      if (el.value !== savedVal) {
        el.value = savedVal;
        autoResizeTextarea(el);
      }
    }
  });
  updateForwardLiveProgressUI();
}

// ============================================================================
// 6. TỰ ĐỘNG LƯU BẢN NHÁP & GỬI BẢN DỊCH XUÔI
// ============================================================================
function getSavedForwardEntry(itemId) {
  return state.myDraftItems[itemId] || { text: '', note: '', updatedAt: '' };
}

function getForwardFieldValue(itemId, prop) {
  if (state.itemDrafts[itemId] && prop in state.itemDrafts[itemId]) {
    return state.itemDrafts[itemId][prop];
  }
  return getSavedForwardEntry(itemId)[prop] || '';
}

function hasItemDraft(id) {
  return Boolean(state.itemDrafts[id] && Object.keys(state.itemDrafts[id]).length > 0);
}

function getDirtyItemIds() {
  return Object.keys(state.itemDrafts).filter(id => hasItemDraft(id));
}

function setAutoSaveStatusUI(status, detail = '') {
  const el = document.getElementById('auto-save-status');
  if (!el) return;
  if (status === 'saving') {
    el.className = 'inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-xl bg-amber-50 text-amber-800 border border-amber-200';
    el.innerHTML = `<span class="w-2 h-2 rounded-full bg-amber-500 animate-pulse"></span><span>Đang tự động lưu...</span>`;
  } else if (status === 'error') {
    el.className = 'inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-xl bg-rose-50 text-rose-700 border border-rose-200';
    el.innerHTML = `<span class="w-2 h-2 rounded-full bg-rose-500"></span><span>${escapeHtml(detail || 'Lỗi tự động lưu')}</span>`;
  } else {
    el.className = 'inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-xl bg-emerald-50 text-emerald-700 border border-emerald-200';
    el.innerHTML = `<span class="w-2 h-2 rounded-full bg-emerald-500"></span><span>${escapeHtml(detail || 'Đã tự động lưu')}</span>`;
  }
}

function updateForwardLiveProgressUI() {
  const orderedIds = getOrderedItemIds();
  const total = orderedIds.length;
  const completed = orderedIds.filter(id => (getForwardFieldValue(id, 'text') || '').trim().length > 0).length;
  const percent = total > 0 ? Math.round((completed / total) * 100) : 0;
  const isAllDone = total > 0 && completed >= total;

  const badge = document.getElementById('forward-progress-badge');
  if (badge) badge.textContent = `${completed}/${total} (${percent}%)`;

  const submitBtn = document.getElementById('btn-submit-forward');
  if (submitBtn) {
    submitBtn.className = `px-4 py-2 text-sm font-bold rounded-xl shadow-sm transition ${
      isAllDone ? 'bg-emerald-600 hover:bg-emerald-700 text-white' : 'bg-slate-200 hover:bg-slate-300 text-slate-600'
    }`;
    submitBtn.title = isAllDone
      ? 'Gửi toàn bộ bản dịch cho Điều phối viên'
      : 'Cần hoàn thành tất cả các mục trước khi gửi';
  }

  orderedIds.forEach(id => {
    const numEl = document.getElementById(`row-num-${id}`);
    if (numEl) {
      const done = (getForwardFieldValue(id, 'text') || '').trim().length > 0;
      numEl.className = `text-xs font-bold ${done ? 'text-emerald-700' : 'text-slate-500'}`;
    }
  });
}

function updateForwardField(id, prop, value) {
  if (!state.items[id]) return;
  const savedVal = getSavedForwardEntry(id)[prop] || '';

  if (!state.itemDrafts[id]) state.itemDrafts[id] = {};
  if (savedVal === value) {
    delete state.itemDrafts[id][prop];
    if (Object.keys(state.itemDrafts[id]).length === 0) delete state.itemDrafts[id];
  } else {
    state.itemDrafts[id][prop] = value;
  }

  updateForwardLiveProgressUI();

  if (getDirtyItemIds().length > 0) {
    setAutoSaveStatusUI('saving');
    clearTimeout(autoSaveTimer);
    autoSaveTimer = setTimeout(() => {
      flushAutoSaveForwardDrafts();
    }, 650);
  } else {
    clearTimeout(autoSaveTimer);
    setAutoSaveStatusUI('saved');
  }
}

async function flushAutoSaveForwardDrafts() {
  clearTimeout(autoSaveTimer);
  const dirtyIds = getDirtyItemIds();
  if (dirtyIds.length === 0) {
    setAutoSaveStatusUI('saved');
    return;
  }
  if (!isCloudReady()) {
    setAutoSaveStatusUI('error', 'Chưa kết nối máy chủ');
    return;
  }
  if (isAutoSaving) {
    hasQueuedAutoSave = true;
    return;
  }

  isAutoSaving = true;
  setAutoSaveStatusUI('saving');

  const myKey = getMyTranslatorKey();
  const nowIso = new Date().toISOString();
  const itemsPatch = {};
  const snapshotToClear = {};

  dirtyIds.forEach(id => {
    const prevEntry = getSavedForwardEntry(id);
    const draft = state.itemDrafts[id] || {};
    itemsPatch[id] = {
      text: 'text' in draft ? draft.text : (prevEntry.text || ''),
      note: 'note' in draft ? draft.note : (prevEntry.note || ''),
      updatedAt: nowIso
    };
    snapshotToClear[id] = { ...draft };
  });

  const payload = {
    translatorId: myKey,
    translatorName: formatFullNameWithDegree(state.currentUser && state.currentUser.name, state.currentUser && state.currentUser.degree) || (state.currentUser && state.currentUser.email) || '',
    translatorEmail: getUserEmail(fbUser) || (state.currentUser && state.currentUser.email) || '',
    updatedAt: nowIso,
    items: itemsPatch
  };

  try {
    await setDoc(getForwardDraftDoc(myKey), payload, { merge: true });
    Object.assign(state.myDraftItems, itemsPatch);

    Object.entries(snapshotToClear).forEach(([id, sentDraft]) => {
      if (!state.itemDrafts[id]) return;
      Object.entries(sentDraft).forEach(([prop, sentVal]) => {
        if (state.itemDrafts[id][prop] === sentVal) {
          delete state.itemDrafts[id][prop];
        }
      });
      if (Object.keys(state.itemDrafts[id]).length === 0) {
        delete state.itemDrafts[id];
      }
    });

    updateForwardLiveProgressUI();
    const savedTime = new Date(nowIso).toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
    setAutoSaveStatusUI('saved', `Đã tự động lưu lúc ${savedTime}`);
  } catch (err) {
    console.error('Error auto-saving forward drafts:', err);
    setAutoSaveStatusUI('error', 'Lỗi tự động lưu');
  } finally {
    isAutoSaving = false;
    if (hasQueuedAutoSave || getDirtyItemIds().length > 0) {
      hasQueuedAutoSave = false;
      clearTimeout(autoSaveTimer);
      autoSaveTimer = setTimeout(() => {
        flushAutoSaveForwardDrafts();
      }, 400);
    }
  }
}

function autoResizeTextarea(el) {
  if (!el) return;
  el.style.height = 'auto';
  el.style.height = `${el.scrollHeight}px`;
}

function focusCellTextarea(tdEl) {
  if (!tdEl) return;
  const ta = tdEl.querySelector('textarea');
  if (ta && document.activeElement !== ta) {
    ta.focus();
  }
}

function confirmSubmitForwardTranslation() {
  if (!isCloudReady()) {
    showToast('Chưa kết nối máy chủ dữ liệu.', 'error');
    return;
  }

  const orderedIds = getOrderedItemIds();
  const totalCount = orderedIds.length;
  let completedCount = 0;

  orderedIds.forEach(id => {
    const val = (getForwardFieldValue(id, 'text') || '').trim();
    if (val.length > 0) completedCount += 1;
  });

  if (completedCount < totalCount) {
    const missingCount = totalCount - completedCount;
    showToast(
      `Bạn phải hoàn thành tất cả ${totalCount} mục mới có thể gửi cho Điều phối viên (còn ${missingCount} mục chưa hoàn thành).`,
      'error'
    );
    return;
  }

  openConfirmDialog(
    'Xác nhận gửi bản dịch xuôi',
    `Sau khi hoàn tất, bạn sẽ nhận được một bản sao của bản dịch qua địa chỉ email đã cung cấp, kèm theo đường liên kết xác nhận. Kính mong bạn kiểm tra nội dung và nhấn vào đường liên kết nếu đây đúng là bản dịch do bạn trực tiếp thực hiện.\n\nViệc xác nhận nhằm lưu lại minh chứng cho sự tham gia của bạn trong quá trình dịch thuật. Nếu nội dung đã chính xác về mặt thông tin người thực hiện, bạn chỉ cần nhấn vào đường liên kết, không cần thực hiện thêm bất kỳ thao tác nào. Trường hợp có sai sót hoặc đề xuất chỉnh sửa, bạn có thể phản hồi trực tiếp qua email.\n\nXin trân trọng cảm ơn sự hợp tác của bạn!`,
    async () => {
      try {
        clearTimeout(autoSaveTimer);
        const myKey = getMyTranslatorKey();
        const nowIso = new Date().toISOString();
        const snapshot = {};
        const draftItemsPatch = {};

        for (const id of orderedIds) {
          const textVal = getForwardFieldValue(id, 'text') || '';
          const noteVal = getForwardFieldValue(id, 'note') || '';

          if (state.itemDrafts[id]) {
            draftItemsPatch[id] = { text: textVal, note: noteVal, updatedAt: nowIso };
            delete state.itemDrafts[id];
          }
          snapshot[id] = { text: textVal, note: noteVal };
        }

        if (Object.keys(draftItemsPatch).length > 0) {
          await setDoc(getForwardDraftDoc(myKey), {
            translatorId: myKey,
            translatorName: formatFullNameWithDegree(state.currentUser && state.currentUser.name, state.currentUser && state.currentUser.degree) || (state.currentUser && state.currentUser.email) || '',
            translatorEmail: getUserEmail(fbUser) || (state.currentUser && state.currentUser.email) || '',
            updatedAt: nowIso,
            items: draftItemsPatch
          }, { merge: true });
          Object.assign(state.myDraftItems, draftItemsPatch);
        }

        const versionId = `forward_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
        const fullDisplayName = formatFullNameWithDegree(
          state.currentUser && state.currentUser.name,
          state.currentUser && state.currentUser.degree
        ) || (state.currentUser && state.currentUser.email) || 'Người dịch xuôi';

        const baseRecord = {
          id: versionId,
          roleKey: 'forward',
          translatorKey: myKey,
          submitted: true,
          submittedAt: nowIso,
          submittedBy: fullDisplayName,
          submittedByDegree: (state.currentUser && state.currentUser.degree) || '',
          submittedByEmail: getUserEmail(fbUser) || (state.currentUser && state.currentUser.email) || '',
          submittedByUid: (fbUser && fbUser.uid) || '',
          completedCount,
          totalCount,
          snapshot
        };

        await setDoc(getSubmissionHistoryDoc(versionId), {
          ...baseRecord,
          serverTimestamp: serverTimestamp()
        });

        state.mySubmissions = [
          baseRecord,
          ...state.mySubmissions.filter(x => x.id !== versionId)
        ];

        renderForwardPage();
        showToast('Đã gửi toàn bộ bản dịch xuôi cho Điều phối viên thành công!', 'success');
      } catch (err) {
        console.error('Submit forward translation error:', err);
        showToast('Lỗi khi gửi bản dịch lên hệ thống.', 'error');
      }
    }
  );
}

// ============================================================================
// 7. RENDER GIAO DIỆN BẢNG EXCEL DỊCH XUÔI
// ============================================================================
function setFilter(f) {
  state.filterGroup = f;
  renderForwardPage();
}

function getFilteredForwardItemIds() {
  return getOrderedItemIds().filter(id => {
    const val = (getForwardFieldValue(id, 'text') || '').trim();
    if (state.filterGroup === 'UNFINISHED' && val) return false;
    return true;
  });
}

function renderSubmissionBadge() {
  if (state.mySubmissions.length > 0) {
    const latestTime = formatSavedTime(state.mySubmissions[0].serverTimestamp || state.mySubmissions[0].submittedAt);
    return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200">✓ Đã gửi ${state.mySubmissions.length} bản (mới nhất: ${latestTime})</span>`;
  }
  return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-full bg-amber-50 text-amber-800 border border-amber-200">Chưa gửi cho Điều phối viên</span>`;
}

function renderForwardPage() {
  const main = document.getElementById('app-content');
  if (!main || !state.currentUser) return;

  const orderedIds = getOrderedItemIds();
  const total = orderedIds.length;
  const completed = orderedIds.filter(id => (getForwardFieldValue(id, 'text') || '').trim().length > 0).length;
  const percent = total > 0 ? Math.round((completed / total) * 100) : 0;
  const unfinishedCount = total - completed;
  const filteredIds = getFilteredForwardItemIds();
  const submitted = state.mySubmissions.length > 0;
  const isAllDone = total > 0 && completed >= total;

  const rowsHtml = filteredIds.map(id => {
    const item = state.items[id];
    const stt = orderedIds.indexOf(id) + 1;
    const viVal = getForwardFieldValue(id, 'text');
    const noteVal = getForwardFieldValue(id, 'note');
    const isDone = (viVal || '').trim().length > 0;

    return `
      <tr class="border-b border-sky-200 hover:bg-sky-50/30 transition">
        <td class="border-r border-sky-200 px-2 py-2.5 text-center align-middle w-14 bg-sky-50/40 select-none">
          <span id="row-num-${item.id}" class="text-xs font-bold ${isDone ? 'text-emerald-700' : 'text-slate-500'}">${stt}</span>
        </td>
        <td class="border-r border-sky-200 px-3.5 py-2.5 text-left align-middle w-[35%] bg-sky-50/20 text-sm sm:text-base leading-relaxed text-sky-950 whitespace-pre-wrap">${escapeHtml(toSentenceCase(stripLeadingNumber(item.source)))}</td>
        <td onclick="focusCellTextarea(this)" class="border-r border-sky-200 px-3 py-2 text-left align-middle w-[40%] bg-white cursor-text focus-within:ring-2 focus-within:ring-inset focus-within:ring-sky-400">
          <textarea
            rows="1"
            aria-label="Tiếng Việt mục ${stt}"
            data-bind-forward="${item.id}:text"
            oninput="updateForwardField('${item.id}', 'text', this.value); autoResizeTextarea(this)"
            onblur="flushAutoSaveForwardDrafts()"
            class="block w-full bg-transparent text-left text-sm sm:text-base leading-relaxed text-sky-950 outline-none resize-none overflow-hidden"
          >${escapeHtml(viVal)}</textarea>
        </td>
        <td onclick="focusCellTextarea(this)" class="px-3 py-2 text-left align-middle bg-white cursor-text focus-within:ring-2 focus-within:ring-inset focus-within:ring-sky-400">
          <textarea
            rows="1"
            aria-label="Ghi chú mục ${stt}"
            data-bind-forward="${item.id}:note"
            oninput="updateForwardField('${item.id}', 'note', this.value); autoResizeTextarea(this)"
            onblur="flushAutoSaveForwardDrafts()"
            class="block w-full bg-transparent text-left text-sm sm:text-base leading-relaxed text-slate-700 outline-none resize-none overflow-hidden"
          >${escapeHtml(noteVal)}</textarea>
        </td>
      </tr>
    `;
  }).join('');

  main.innerHTML = `
    <div class="space-y-4">
      <div class="bg-white rounded-2xl px-5 py-3.5 border border-sky-100 shadow-sm flex flex-wrap items-center justify-between gap-3">
        <div class="flex items-center gap-2.5 flex-wrap">
          <h2 class="text-lg font-bold text-sky-950">Dịch xuôi</h2>
          <span id="forward-progress-badge" class="px-2.5 py-0.5 text-sm font-bold rounded-full bg-sky-100 text-sky-800 border border-sky-200">
            ${completed}/${total} (${percent}%)
          </span>
          <span id="auto-save-status" class="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-xl bg-emerald-50 text-emerald-700 border border-emerald-200">
            <span class="w-2 h-2 rounded-full bg-emerald-500"></span>
            <span>Đã tự động lưu</span>
          </span>
          ${renderSubmissionBadge()}
        </div>

        <div class="flex items-center gap-2 flex-wrap">
          <button type="button" onclick="openOriginalPreviewModal()" class="px-3.5 py-2 text-sm font-semibold rounded-xl border border-sky-200 bg-sky-50 hover:bg-sky-100 text-sky-900 shadow-sm transition">
            Xem bản gốc
          </button>
          <button type="button" onclick="openSubmittedModal()" class="px-3.5 py-2 text-sm font-semibold rounded-xl border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 shadow-sm transition">
            Xem bản đã gửi
          </button>
          <button id="btn-submit-forward" type="button" onclick="confirmSubmitForwardTranslation()" title="${isAllDone ? 'Gửi toàn bộ bản dịch cho Điều phối viên' : 'Cần hoàn thành tất cả các mục trước khi gửi'}" class="px-4 py-2 text-sm font-bold rounded-xl shadow-sm transition ${isAllDone ? 'bg-emerald-600 hover:bg-emerald-700 text-white' : 'bg-slate-200 hover:bg-slate-300 text-slate-600'}">
            ${submitted ? 'Gửi bản dịch mới' : 'Gửi bản dịch'}
          </button>
        </div>
      </div>

      <div class="flex flex-wrap items-center gap-2">
        <button type="button" onclick="setFilter('ALL')" class="px-3.5 py-1.5 text-sm font-medium rounded-lg transition ${
          state.filterGroup === 'ALL'
            ? 'bg-sky-500 text-white shadow-sm'
            : 'bg-white border border-sky-200 text-sky-800 hover:bg-sky-50'
        }">
          Tất cả (${total})
        </button>
        <button type="button" onclick="setFilter('UNFINISHED')" class="px-3.5 py-1.5 text-sm font-medium rounded-lg transition ${
          state.filterGroup === 'UNFINISHED'
            ? 'bg-sky-500 text-white shadow-sm'
            : 'bg-white border border-sky-200 text-sky-800 hover:bg-sky-50'
        }">
          Chưa hoàn thành (${unfinishedCount})
        </button>
      </div>

      ${filteredIds.length === 0 ? `
        <div class="bg-white rounded-2xl p-8 text-center text-base text-slate-500 border border-sky-100">
          Không có mục nào khớp với bộ lọc hiện tại.
        </div>
      ` : `
        <div class="bg-white rounded-2xl border border-sky-200 shadow-sm overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full border-collapse table-fixed min-w-[780px]">
              <thead>
                <tr class="bg-sky-100/80 text-sky-950 border-b border-sky-200 text-xs sm:text-sm uppercase tracking-wider font-bold">
                  <th class="border-r border-sky-200 px-2 py-3 text-center align-middle w-14">STT</th>
                  <th class="border-r border-sky-200 px-3.5 py-3 text-left align-middle w-[35%]">TIẾNG ANH</th>
                  <th class="border-r border-sky-200 px-3.5 py-3 text-left align-middle w-[40%]">TIẾNG VIỆT</th>
                  <th class="px-3.5 py-3 text-left align-middle">GHI CHÚ</th>
                </tr>
              </thead>
              <tbody>
                ${rowsHtml}
              </tbody>
            </table>
          </div>
        </div>
      `}
    </div>
  `;

  // Tự động co chiều cao tất cả các ô textarea vừa khít nội dung để căn giữa chiều dọc chuẩn
  requestAnimationFrame(() => {
    document.querySelectorAll('#app-content textarea[data-bind-forward]').forEach(autoResizeTextarea);
  });
}

// ============================================================================
// 8. HỘP THOẠI XEM BẢN GỐC, XEM BẢN ĐÃ GỬI & XUẤT EXCEL
// ============================================================================
function openModal(id) {
  const el = document.getElementById(id);
  if (!el) return;
  el.classList.remove('hidden');
  el.classList.add('flex');
}

function closeModal(id) {
  const el = document.getElementById(id);
  if (!el) return;
  el.classList.add('hidden');
  el.classList.remove('flex');
}

function openConfirmDialog(title, message, onConfirm) {
  const titleEl = document.getElementById('confirm-title');
  const msgEl = document.getElementById('confirm-message');
  const okBtn = document.getElementById('confirm-ok-btn');
  if (!titleEl || !msgEl || !okBtn) return;
  titleEl.textContent = title;
  msgEl.textContent = message;
  okBtn.onclick = async () => {
    closeModal('confirm-modal');
    if (typeof onConfirm === 'function') await onConfirm();
  };
  openModal('confirm-modal');
}

function buildOriginalSourceHTML() {
  const getSrc = (id) => {
    const it = state.items[id];
    if (!it) return '';
    return escapeHtml(toSentenceCase(stripLeadingNumber(it.source || '')));
  };
  const sections = [
    { secId: 'SEC_1', items: [{ id: 'ITEM_1', num: 1 }, { id: 'ITEM_2', num: 2 }] },
    { secId: 'SEC_2', items: [{ id: 'ITEM_3', num: 3 }, { id: 'ITEM_4', num: 4 }] },
    { secId: 'SEC_3', items: [{ id: 'ITEM_5', num: 5 }, { id: 'ITEM_6', num: 6 }] },
    { secId: 'SEC_4', items: [{ id: 'ITEM_7', num: 7 }, { id: 'ITEM_8', num: 8 }, { id: 'ITEM_9', num: 9 }, { id: 'ITEM_10', num: 10 }] }
  ];

  return `
    <div class="bg-white p-6 sm:p-8 rounded-xl border border-sky-200 shadow-sm max-w-3xl mx-auto text-slate-900 space-y-5">
      <div class="border-b-2 border-sky-800 pb-3">
        <h2 class="text-xl font-bold text-sky-950">${getSrc('TITLE')}</h2>
        <p class="text-xs text-slate-600 mt-1">${getSrc('INST_1')} • ${getSrc('INST_2')} • ${getSrc('INST_3')}</p>
      </div>
      ${sections.map(sec => `
        <div class="space-y-2">
          <div class="bg-sky-50 px-3 py-1.5 font-bold text-xs tracking-wide text-sky-950 rounded">${getSrc(sec.secId)}</div>
          <table class="w-full border-collapse text-xs">
            <thead>
              <tr class="border-b border-slate-300 text-slate-600">
                <th class="text-left py-2 pr-2 font-medium w-1/2">${getSrc('SCALE_PROMPT')}</th>
                <th class="text-center py-2 px-1 w-[10%]">${getSrc('SCALE_1')}</th>
                <th class="text-center py-2 px-1 w-[10%]">${getSrc('SCALE_2')}</th>
                <th class="text-center py-2 px-1 w-[10%]">${getSrc('SCALE_3')}</th>
                <th class="text-center py-2 px-1 w-[10%]">${getSrc('SCALE_4')}</th>
                <th class="text-center py-2 px-1 w-[10%]">${getSrc('SCALE_5')}</th>
              </tr>
            </thead>
            <tbody>
              ${sec.items.map(itObj => `
                <tr class="border-b border-slate-200">
                  <td class="py-2.5 pr-2 font-medium text-slate-800">${itObj.num}. ${stripLeadingNumber(getSrc(itObj.id))}</td>
                  <td class="text-center py-2.5"><span class="inline-block w-4 h-4 border border-slate-500 rounded-sm"></span></td>
                  <td class="text-center py-2.5"><span class="inline-block w-4 h-4 border border-slate-500 rounded-sm"></span></td>
                  <td class="text-center py-2.5"><span class="inline-block w-4 h-4 border border-slate-500 rounded-sm"></span></td>
                  <td class="text-center py-2.5"><span class="inline-block w-4 h-4 border border-slate-500 rounded-sm"></span></td>
                  <td class="text-center py-2.5"><span class="inline-block w-4 h-4 border border-slate-500 rounded-sm"></span></td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      `).join('')}
    </div>
  `;
}

function openOriginalPreviewModal() {
  const body = document.getElementById('original-preview-modal-body');
  if (body) body.innerHTML = buildOriginalSourceHTML();
  openModal('original-preview-modal');
}

function getSubmissionDisplayName(sub) {
  if (!sub) return 'Người dịch xuôi';
  const degree = sub.submittedByDegree || (state.currentUser && state.currentUser.degree) || '';
  return formatFullNameWithDegree(sub.submittedBy || '', degree) || sub.submittedByEmail || 'Người dịch xuôi';
}

function renderSubmittedModalContent() {
  const titleEl = document.getElementById('submitted-preview-modal-title');
  const bodyEl = document.getElementById('submitted-preview-modal-body');
  if (!bodyEl) return;
  if (titleEl) titleEl.textContent = 'Lịch sử bản dịch xuôi đã gửi của tôi';

  const list = state.mySubmissions;
  if (!list || list.length === 0) {
    bodyEl.innerHTML = `
      <div class="bg-white p-8 rounded-xl border border-sky-200 text-center space-y-2 max-w-2xl mx-auto">
        <div class="text-base font-bold text-sky-950">Bản dịch xuôi đã gửi</div>
        <p class="text-sm text-amber-700">Bạn chưa gửi bản dịch nào cho Điều phối viên.</p>
      </div>
    `;
    return;
  }

  const orderedIds = getOrderedItemIds();
  const totalVersions = list.length;

  bodyEl.innerHTML = `
    <div class="space-y-4">
      <div class="text-xs font-semibold text-sky-800">
        Tổng cộng ${totalVersions} bản đã gửi (sắp xếp từ mới tới cũ)
      </div>
      ${list.map((sub, vIdx) => {
        const versionNum = totalVersions - vIdx;
        const isLatest = vIdx === 0;
        const displayTime = formatSavedTime(sub.serverTimestamp || sub.submittedAt) || '—';
        const totalCnt = sub.totalCount ?? orderedIds.length;
        const compCnt = sub.completedCount ?? orderedIds.filter(id => ((sub.snapshot && sub.snapshot[id] && sub.snapshot[id].text) || '').trim().length > 0).length;
        const isComplete = compCnt >= totalCnt && totalCnt > 0;

        const rowsHtml = orderedIds.map((id, idx) => {
          const item = state.items[id];
          const snapItem = (sub.snapshot && sub.snapshot[id]) || { text: '', note: '' };
          const referenceText = item && item.source
            ? escapeHtml(toSentenceCase(stripLeadingNumber(item.source)))
            : '<em class="text-slate-400">Trống</em>';
          const translatedText = snapItem.text
            ? escapeHtml(stripLeadingNumber(snapItem.text))
            : '<em class="text-slate-400">Trống</em>';
          const noteText = snapItem.note
            ? escapeHtml(snapItem.note)
            : '<span class="text-slate-400">—</span>';

          return `
            <tr class="border-b border-sky-100 hover:bg-sky-50/40">
              <td class="py-2.5 px-3 font-bold text-sky-900 align-middle w-14 text-center">${idx + 1}</td>
              <td class="py-2.5 px-3 text-slate-700 text-left align-middle w-[35%] whitespace-pre-wrap">${referenceText}</td>
              <td class="py-2.5 px-3 text-sky-950 font-medium text-left align-middle w-[38%] whitespace-pre-wrap">${translatedText}</td>
              <td class="py-2.5 px-3 text-slate-700 text-left align-middle whitespace-pre-wrap">${noteText}</td>
            </tr>
          `;
        }).join('');

        return `
          <details ${isLatest ? 'open' : ''} class="bg-white rounded-xl border ${isLatest ? 'border-sky-300' : 'border-sky-200'} shadow-sm overflow-hidden">
            <summary class="cursor-pointer list-none px-5 py-3.5 bg-sky-50/70 hover:bg-sky-100/70 flex flex-wrap items-center justify-between gap-2 transition">
              <div class="flex flex-wrap items-center gap-2">
                <span class="px-2.5 py-0.5 rounded-lg text-xs font-bold ${isLatest ? 'bg-sky-500 text-white' : 'bg-sky-100 text-sky-900'}">
                  Bản #${versionNum}${isLatest ? ' • Mới nhất' : ''}
                </span>
                <span class="text-sm font-bold text-sky-950">${escapeHtml(getSubmissionDisplayName(sub))}</span>
                ${sub.submittedByEmail ? `<span class="text-xs font-mono text-sky-700">(${escapeHtml(sub.submittedByEmail)})</span>` : ''}
                <span class="text-xs text-slate-600">• Lúc: <strong class="text-sky-900">${displayTime}</strong></span>
              </div>
              <div class="flex items-center gap-2 flex-wrap">
                ${isComplete ? `
                  <button type="button" onclick="event.preventDefault(); event.stopPropagation(); downloadSubmittedTranslationExcel('${escapeAttr(sub.id)}')" class="px-2.5 py-1 text-xs font-semibold rounded-lg border border-sky-300 bg-white hover:bg-sky-50 text-sky-900 transition">
                    Tải Excel
                  </button>
                ` : ''}
                <span class="px-2.5 py-0.5 text-xs font-bold rounded-full ${isComplete ? 'bg-emerald-50 text-emerald-700 border border-emerald-200' : 'bg-amber-50 text-amber-800 border border-amber-200'}">
                  ${compCnt}/${totalCnt} mục
                </span>
              </div>
            </summary>
            <div class="overflow-x-auto border-t border-sky-100">
              <table class="w-full border-collapse text-sm">
                <thead>
                  <tr class="bg-sky-50/50 text-sky-900 border-b border-sky-200 text-xs uppercase tracking-wider">
                    <th class="py-2.5 px-3 text-center align-middle w-14">STT</th>
                    <th class="py-2.5 px-3 text-left align-middle">TIẾNG ANH</th>
                    <th class="py-2.5 px-3 text-left align-middle">TIẾNG VIỆT</th>
                    <th class="py-2.5 px-3 text-left align-middle">GHI CHÚ</th>
                  </tr>
                </thead>
                <tbody>${rowsHtml}</tbody>
              </table>
            </div>
          </details>
        `;
      }).join('')}
    </div>
  `;
}

function openSubmittedModal() {
  renderSubmittedModalContent();
  openModal('submitted-preview-modal');
}

function loadSheetJS() {
  if (window.XLSX) return Promise.resolve(window.XLSX);
  if (sheetJsPromise) return sheetJsPromise;

  sheetJsPromise = new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
    script.async = true;
    script.onload = () => {
      if (window.XLSX) resolve(window.XLSX);
      else reject(new Error('Không khởi tạo được thư viện Excel.'));
    };
    script.onerror = () => reject(new Error('Không thể tải thư viện Excel.'));
    document.head.appendChild(script);
  });

  return sheetJsPromise;
}

async function downloadSubmittedTranslationExcel(versionId) {
  const sub = state.mySubmissions.find(x => x.id === versionId);
  if (!sub) {
    showToast('Không tìm thấy bản dịch đã gửi để tải xuống.', 'error');
    return;
  }

  const orderedIds = getOrderedItemIds();
  const totalCount = sub.totalCount ?? orderedIds.length;
  const completedCount = sub.completedCount ?? orderedIds.filter(id => ((sub.snapshot && sub.snapshot[id] && sub.snapshot[id].text) || '').trim().length > 0).length;
  if (completedCount < totalCount) {
    showToast('Chỉ được tải Excel đối với bản dịch đã hoàn thành đầy đủ tất cả các mục.', 'error');
    return;
  }

  const sentTime = formatSavedTime(sub.serverTimestamp || sub.submittedAt) || '—';
  const senderDisplayName = getSubmissionDisplayName(sub);
  const metaRows = [
    ['BẢN DỊCH XUÔI ĐÃ GỬI BACK-PAQ-10', ''],
    ['Người dịch', `${senderDisplayName}${sub.submittedByEmail ? ` (${sub.submittedByEmail})` : ''}`],
    ['Thời gian gửi', sentTime],
    ['Tiến độ hoàn thành', `${completedCount}/${totalCount} mục`]
  ];

  const headerRow = ['STT', 'TIẾNG ANH', 'TIẾNG VIỆT', 'GHI CHÚ'];
  const dataRows = orderedIds.map((id, idx) => {
    const item = state.items[id] || {};
    const snapItem = (sub.snapshot && sub.snapshot[id]) || { text: '', note: '' };
    return [
      idx + 1,
      toSentenceCase(stripLeadingNumber(item.source || '')),
      stripLeadingNumber(snapItem.text || ''),
      snapItem.note || ''
    ];
  });

  const allRows = [...metaRows, [], headerRow, ...dataRows];
  const safeName = String(senderDisplayName || 'DichXuoi').replace(/[^\p{L}\p{N}_-]+/gu, '_').slice(0, 28);
  const dateStamp = (sub.submittedAt || new Date().toISOString()).slice(0, 10);
  const filenameBase = `BanDichXuoi_${safeName}_${dateStamp}`;

  try {
    const XLSX = await loadSheetJS();
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(allRows);
    ws['!cols'] = [{ wch: 8 }, { wch: 48 }, { wch: 48 }, { wch: 32 }];
    XLSX.utils.book_append_sheet(wb, ws, 'BanDichXuoi');
    XLSX.writeFile(wb, `${filenameBase}.xlsx`);
    showToast(`Đã tải xuống tệp Excel (${filenameBase}.xlsx).`, 'success');
  } catch (err) {
    console.warn('Chuyển sang xuất CSV UTF-8 BOM:', err);
    const esc = (v) => `"${String(v ?? '').replace(/"/g, '""')}"`;
    const csvLines = allRows.map(row => row.map(esc).join(',')).join('\n');
    const blob = new Blob(['\uFEFF' + csvLines], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${filenameBase}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast(`Đã tải xuống tệp bảng tính (${filenameBase}.csv).`, 'success');
  }
}

// ============================================================================
// 9. ĐĂNG KÝ SỰ KIỆN TOÀN CỤC & KHỞI CHẠY
// ============================================================================
Object.assign(window, {
  handleGoogleLogin,
  handleMicrosoftLogin,
  handleProfileSetupSubmit,
  openProfileEditModal,
  handleProfileEditSubmit,
  handleLogout,
  openModal,
  closeModal,
  setFilter,
  updateForwardField,
  flushAutoSaveForwardDrafts,
  autoResizeTextarea,
  focusCellTextarea,
  confirmSubmitForwardTranslation,
  downloadSubmittedTranslationExcel,
  openOriginalPreviewModal,
  openSubmittedModal
});

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', initForwardAuth);
} else {
  initForwardAuth();
}
