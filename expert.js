// ============================================================================
// Trang Hội đồng chuyên gia độc lập — Đánh giá Bản dịch xuôi tổng hợp Back-PAQ-10 (expert.js)
// - Đánh giá thang 1–4 điểm cho Bản dịch xuôi tổng hợp do Điều phối viên đưa sang
// - 5 cột chuẩn: STT | TIẾNG ANH | TIẾNG VIỆT | MỨC ĐỘ PHÙ HỢP | GÓP Ý CHỈNH SỬA
// - Điểm 1–3 bắt buộc điền góp ý chỉnh sửa; điểm 4 không cần góp ý
// - Tự động lưu bản nháp lên Firestore, xem lịch sử đánh giá đã gửi & xuất Excel
// - Hoạt động hoàn toàn độc lập (không cần dùng chung common.js)
// ============================================================================

import { initializeApp } from "https://www.gstatic.com/firebasejs/11.6.1/firebase-app.js";
import {
  getAuth,
  GoogleAuthProvider,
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
// 1. CẤU HÌNH FIREBASE, DANH SÁCH MỤC BACK-PAQ-10 & THANG ĐIỂM ĐÁNH GIÁ 1–4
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

const ALLOWED_COORDINATOR_EMAILS = [
  'hoangtran1483@gmail.com',
  'nghiencuukhoahoc.ltv@gmail.com'
];

// Bảng hướng dẫn chấm điểm 1–4 theo 2 tiêu chí: Tính liên quan & Tính rõ ràng
const SCORE_RUBRIC = [
  {
    score: 1,
    relevance: 'Không liên quan',
    clarity: 'Không rõ ràng',
    requiresComment: true,
    activeClass: 'bg-rose-600 text-white border-rose-700 ring-2 ring-rose-200 shadow-sm',
    idleClass: 'bg-white text-rose-700 border-rose-200 hover:bg-rose-50',
    badgeClass: 'bg-rose-50 text-rose-700 border-rose-200'
  },
  {
    score: 2,
    relevance: 'Cần chỉnh sửa nhiều',
    clarity: 'Cần chỉnh sửa nhiều',
    requiresComment: true,
    activeClass: 'bg-amber-500 text-white border-amber-600 ring-2 ring-amber-200 shadow-sm',
    idleClass: 'bg-white text-amber-800 border-amber-200 hover:bg-amber-50',
    badgeClass: 'bg-amber-50 text-amber-800 border-amber-200'
  },
  {
    score: 3,
    relevance: 'Có liên quan nhưng cần chỉnh sửa ít',
    clarity: 'Rõ ràng nhưng cần chỉnh sửa ít',
    requiresComment: true,
    activeClass: 'bg-sky-600 text-white border-sky-700 ring-2 ring-sky-200 shadow-sm',
    idleClass: 'bg-white text-sky-800 border-sky-200 hover:bg-sky-50',
    badgeClass: 'bg-sky-50 text-sky-800 border-sky-200'
  },
  {
    score: 4,
    relevance: 'Rất liên quan',
    clarity: 'Rất rõ ràng',
    requiresComment: false,
    activeClass: 'bg-emerald-600 text-white border-emerald-700 ring-2 ring-emerald-200 shadow-sm',
    idleClass: 'bg-white text-emerald-800 border-emerald-200 hover:bg-emerald-50',
    badgeClass: 'bg-emerald-50 text-emerald-700 border-emerald-200'
  }
];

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
// 2. BIẾN KẾT NỐI FIRESTORE & TRẠNG THÁI ỨNG DỤNG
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
  activeSection: 'backpaq', // 'backpaq' | 'custom'
  filterMode: 'ALL',        // 'ALL' | 'UNFINISHED' | 'NEEDS_COMMENT'
  guideOpen: true,
  items: createEmptyItemsMap(),
  forwardSynthesis: null,   // Bản dịch xuôi tổng hợp từ beaton_meta/forward_synthesis
  customEvaluation: null,   // Bảng đánh giá tùy chọn từ beaton_meta/custom_evaluation
  forwardSubmissions: [],   // Danh sách bản dịch xuôi đã gửi (để hiển thị Bản dịch xuôi 1, 2)
  backSubmissions: [],      // Danh sách bản dịch ngược đã gửi (để hiển thị Bản dịch ngược 1, 2)
  expertDraftDocData: null, // Toàn bộ tài liệu nháp của chuyên gia (tách theo từng phiên bản)
  activeDraftVersionId: '', // Mã phiên bản tổng hợp Back-PAQ đang đánh giá hiện tại
  activeCustomVersionId: '', // Mã phiên bản bảng đánh giá tùy chọn hiện tại
  localEvalDrafts: {},      // { [itemId]: { clarityScore?, relevanceScore?, comment? } }
  localCustomEvalDrafts: {}, // { [rowId]: { clarityScore?, relevanceScore?, comment? } }
  mySubmittedEvaluations: [], // Lịch sử các lần gửi đánh giá Back-PAQ của chính chuyên gia
  myCustomEvaluations: [],    // Lịch sử các lần gửi đánh giá tùy chọn của chính chuyên gia
  submittedModalSection: 'backpaq' // Tab đang xem trong hộp thoại Lịch sử đã gửi
};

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
function getForwardSynthesisDoc() {
  return doc(db, 'artifacts', appId, 'public', 'data', 'beaton_meta', 'forward_synthesis');
}
function getCustomEvaluationDoc() {
  return doc(db, 'artifacts', appId, 'public', 'data', 'beaton_meta', 'custom_evaluation');
}
function getExpertDraftDoc(expertKey) {
  return doc(db, 'artifacts', appId, 'public', 'data', 'beaton_expert_drafts', expertKey);
}
function getSubmissionHistoryCol() {
  return collection(db, 'artifacts', appId, 'public', 'data', 'beaton_submission_history');
}
function getSubmissionHistoryDoc(versionId) {
  return doc(db, 'artifacts', appId, 'public', 'data', 'beaton_submission_history', versionId);
}

// ============================================================================
// 3. TIỆN ÍCH CHUNG
// ============================================================================
function isAllowedCoordinatorEmail(email) {
  return ALLOWED_COORDINATOR_EMAILS.includes(String(email || '').trim().toLowerCase());
}

function getUserEmail(user) {
  if (!user) return '';
  if (user.email) return String(user.email).trim().toLowerCase();
  if (Array.isArray(user.providerData)) {
    const withEmail = user.providerData.find(p => p && p.email);
    if (withEmail) return String(withEmail.email).trim().toLowerCase();
  }
  return '';
}

function getMyExpertKey() {
  if (state.currentUser && state.currentUser.id) return state.currentUser.id;
  if (fbUser && fbUser.uid) return fbUser.uid;
  return '';
}

function getOrderedItemIds() {
  return Object.values(state.items)
    .filter(i => i.id !== 'ATTRIBUTION')
    .sort((a, b) => (a.order ?? 9999) - (b.order ?? 9999))
    .map(i => i.id);
}

function getRubricItem(score) {
  return SCORE_RUBRIC.find(r => r.score === Number(score)) || null;
}

function stripLeadingNumber(text) {
  return String(text || '').replace(/^\s*\d+\.\s*/, '');
}

function toSentenceCase(text) {
  const clean = String(text || '').trim();
  if (!clean) return '';
  const lower = clean.toLowerCase();
  return lower.replace(/\p{L}/u, (ch) => ch.toUpperCase());
}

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
  if (cleanName.toLowerCase().startsWith(abbr.toLowerCase())) return cleanName;
  return `${abbr} ${cleanName}`;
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
  toast.className = `pointer-events-auto px-4 py-2.5 rounded-xl shadow-lg text-sm font-medium transition-all duration-300 max-w-md ${colors[type] || colors.info}`;
  toast.textContent = message;
  container.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = '0';
    setTimeout(() => toast.remove(), 300);
  }, 4800);
}

// ============================================================================
// 4. QUẢN LÝ MÀN HÌNH, ĐĂNG NHẬP GOOGLE & HỒ SƠ CHUYÊN GIA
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
    btnEl.textContent = 'Xác nhận & Bắt đầu đánh giá';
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
  renderExpertPage();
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

function formatGoogleAuthError(err) {
  if (!err || !err.code) return 'Đăng nhập bằng Google thất bại. Vui lòng thử lại.';
  switch (err.code) {
    case 'auth/popup-closed-by-user':
    case 'auth/cancelled-popup-request':
      return 'Bạn đã đóng cửa sổ đăng nhập Google trước khi hoàn tất.';
    case 'auth/operation-not-allowed':
      return 'Phương thức đăng nhập bằng Google chưa được kích hoạt trên hệ thống.';
    case 'auth/unauthorized-domain':
      return 'Tên miền hiện tại chưa được cấp phép đăng nhập.';
    case 'auth/network-request-failed':
      return 'Lỗi kết nối mạng. Vui lòng kiểm tra Internet và thử lại.';
    default:
      return `Đăng nhập bằng Google thất bại (${err.code}).`;
  }
}

async function handleGoogleLogin() {
  const errBox = document.getElementById('login-error');
  const btn = document.getElementById('google-login-btn');
  const btnText = document.getElementById('google-login-btn-text');

  if (!auth) {
    showLoginScreen('Chưa kết nối được hệ thống xác thực.');
    return;
  }

  if (errBox) errBox.classList.add('hidden');
  if (btn) btn.disabled = true;
  if (btnText) btnText.textContent = 'Đang kết nối Google...';

  const provider = new GoogleAuthProvider();
  provider.setCustomParameters({ prompt: 'select_account' });

  try {
    await signInWithPopup(auth, provider);
  } catch (err) {
    console.error('Google login error:', err);
    if (err.code === 'auth/popup-blocked') {
      try {
        await signInWithRedirect(auth, provider);
        return;
      } catch (redirErr) {
        console.error('Google redirect login error:', redirErr);
        showLoginScreen(formatGoogleAuthError(redirErr));
      }
    } else {
      showLoginScreen(formatGoogleAuthError(err));
    }
  }
}

function initExpertAuth() {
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
      console.error('Google redirect result error:', err);
      showLoginScreen(formatGoogleAuthError(err));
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
        await resolveExpertUserProfile(user);
      } catch (err) {
        console.error('Lỗi tải hồ sơ chuyên gia:', err);
        showLoginScreen('Không thể đọc dữ liệu tài khoản từ hệ thống. Vui lòng kiểm tra kết nối và thử lại.');
      }
    });
  } catch (err) {
    console.error('Lỗi khởi tạo Firebase:', err);
    isCloudConnected = false;
    showLoginScreen();
  }
}

async function resolveExpertUserProfile(user) {
  const emailLower = getUserEmail(user);
  const isAllowedCoordinator = isAllowedCoordinatorEmail(emailLower);
  const snap = await getDocs(getAccountsCol());
  const allAccounts = [];
  snap.forEach(d => allAccounts.push({ id: d.id, ...d.data() }));

  let matched = allAccounts.find(
    a => a.id === user.uid || a.authUid === user.uid || (a.email && a.email.trim().toLowerCase() === emailLower)
  );

  if (!matched) {
    showProfileSetupScreen({
      id: user.uid,
      authUid: user.uid,
      email: emailLower,
      role: isAllowedCoordinator ? 'coordinator' : 'expert',
      name: user.displayName || '',
      degree: '',
      specialty: '',
      org: '',
      profileCompleted: false
    });
    return;
  }

  if (!isAllowedCoordinator && (matched.role === 'coordinator' || matched.role === 't12')) {
    matched.role = 'expert';
    try {
      await setDoc(getAccountDoc(matched.id), { role: 'expert' }, { merge: true });
    } catch (_) {}
  }

  if (matched.profileCompleted === false || !String(matched.name || '').trim()) {
    showProfileSetupScreen({
      ...matched,
      role: isAllowedCoordinator ? 'coordinator' : (matched.role || 'expert'),
      authUid: user.uid,
      email: emailLower
    });
    return;
  }

  const nowIso = new Date().toISOString();
  matched.authUid = user.uid;
  matched.lastAccessAt = nowIso;
  try {
    await setDoc(getAccountDoc(matched.id), { authUid: user.uid, lastAccessAt: nowIso }, { merge: true });
  } catch (_) {}

  state.currentUser = matched;
  state.filterMode = 'ALL';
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
    role: isAllowedCoordinatorEmail(lockedEmail) ? 'coordinator' : 'expert',
    name: fullName,
    degree: degreeVal,
    specialty: specialtyVal,
    org: orgVal,
    profileCompleted: true,
    lastAccessAt: new Date().toISOString()
  };

  try {
    if (db) {
      await setDoc(getAccountDoc(completedProfile.id), completedProfile, { merge: true });
    }
    state.currentUser = completedProfile;
    state.filterMode = 'ALL';
    pendingProfileUser = null;
    startRealtimeListeners();
    showWorkspace();
    showToast(`Chào mừng ${formatFullNameWithDegree(fullName, degreeVal)}!`, 'success');
  } catch (err) {
    console.error('Lỗi lưu thông tin chuyên gia lần đầu:', err);
    if (errEl) {
      errEl.textContent = 'Không thể lưu thông tin lên hệ thống. Vui lòng thử lại.';
      errEl.classList.remove('hidden');
    }
    if (btnEl) {
      btnEl.disabled = false;
      btnEl.textContent = 'Xác nhận & Bắt đầu đánh giá';
    }
  }
}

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

    const myKey = getMyExpertKey();
    const displayName = formatFullNameWithDegree(fullName, degreeVal) || lockedEmail;
    try {
      await setDoc(getExpertDraftDoc(myKey), {
        expertId: myKey,
        expertName: displayName,
        expertEmail: lockedEmail
      }, { merge: true });
    } catch (_) {}

    updateHeaderUserBar();
    closeModal('profile-edit-modal');
    showToast('Đã cập nhật thông tin cá nhân thành công.', 'success');
  } catch (err) {
    console.error('Lỗi cập nhật thông tin chuyên gia:', err);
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
  state.activeSection = 'backpaq';
  state.forwardSynthesis = null;
  state.customEvaluation = null;
  state.forwardSubmissions = [];
  state.backSubmissions = [];
  state.expertDraftDocData = null;
  state.activeDraftVersionId = '';
  state.activeCustomVersionId = '';
  state.localEvalDrafts = {};
  state.localCustomEvalDrafts = {};
  state.mySubmittedEvaluations = [];
  state.myCustomEvaluations = [];
  try {
    if (auth) await signOut(auth);
  } catch (err) {
    console.error('Sign out error:', err);
  }
  showLoginScreen();
  showToast('Đã đăng xuất khỏi tài khoản.', 'info');
}

// ============================================================================
// 5. ĐỒNG BỘ THỜI GIAN THỰC FIRESTORE (BẢN TỔNG HỢP, TÙY CHỌN & PHIẾU CÁ NHÂN)
// ============================================================================
function startRealtimeListeners() {
  stopRealtimeListeners();
  if (!db || !fbUser) return;

  const myKey = getMyExpertKey();
  const myEmail = getUserEmail(fbUser) || ((state.currentUser && state.currentUser.email) || '').trim().toLowerCase();

  // 1. Lắng nghe hồ sơ cá nhân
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

  // 2. Lắng nghe danh sách mục gốc Back-PAQ-10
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

  // 3. Lắng nghe Bản dịch xuôi tổng hợp do Điều phối viên đồng bộ sang
  const unsubSynthesis = onSnapshot(
    getForwardSynthesisDoc(),
    (snap) => {
      state.forwardSynthesis = snap.exists() ? (snap.data() || null) : null;
      const meta = getCurrentSynthesisVersionMeta();
      const nextVerId = meta ? meta.versionId : '';
      if (state.activeDraftVersionId && nextVerId && state.activeDraftVersionId !== nextVerId) {
        clearTimeout(autoSaveTimer);
        state.localEvalDrafts = {};
      }
      state.activeDraftVersionId = nextVerId;
      if (state.currentUser) smartRefreshUI();
    },
    (err) => console.error('Forward synthesis snapshot error:', err)
  );

  // 3B. Lắng nghe Bảng đánh giá tùy chọn do Điều phối viên đồng bộ sang
  const unsubCustomEval = onSnapshot(
    getCustomEvaluationDoc(),
    (snap) => {
      state.customEvaluation = snap.exists() ? (snap.data() || null) : null;
      const meta = getCurrentCustomVersionMeta();
      const nextVerId = meta ? meta.versionId : '';
      if (state.activeCustomVersionId && nextVerId && state.activeCustomVersionId !== nextVerId) {
        clearTimeout(autoSaveTimer);
        state.localCustomEvalDrafts = {};
      }
      state.activeCustomVersionId = nextVerId;
      if (state.currentUser) smartRefreshUI();
    },
    (err) => console.error('Custom evaluation snapshot error:', err)
  );

  // 4. Lắng nghe bản nháp đánh giá cá nhân của chuyên gia (tách theo từng phiên bản)
  const unsubDraft = onSnapshot(
    getExpertDraftDoc(myKey),
    (snap) => {
      state.expertDraftDocData = snap.exists() ? (snap.data() || null) : null;
      if (state.currentUser) smartRefreshUI();
    },
    (err) => console.error('My expert draft snapshot error:', err)
  );

  // 5. Lắng nghe lịch sử nộp (phiếu Back-PAQ, phiếu tùy chọn + bản dịch xuôi & dịch ngược tham chiếu)
  const unsubHistory = onSnapshot(
    getSubmissionHistoryCol(),
    (snap) => {
      const myEvalList = [];
      const myCustomList = [];
      const fwdList = [];
      const bckList = [];

      snap.forEach(d => {
        const rec = { id: d.id, ...d.data() };
        const rk = String(rec.roleKey || '').trim().toLowerCase();
        const recEmail = String(rec.submittedByEmail || '').trim().toLowerCase();

        if (rk === 'expert_forward' || rk === 'expert') {
          const isMine =
            (rec.expertKey && (rec.expertKey === myKey || rec.expertKey === fbUser.uid)) ||
            (rec.submittedByUid && rec.submittedByUid === fbUser.uid) ||
            (recEmail && myEmail && recEmail === myEmail);
          if (isMine) myEvalList.push(rec);
        } else if (rk === 'expert_custom') {
          const isMine =
            (rec.expertKey && (rec.expertKey === myKey || rec.expertKey === fbUser.uid)) ||
            (rec.submittedByUid && rec.submittedByUid === fbUser.uid) ||
            (recEmail && myEmail && recEmail === myEmail);
          if (isMine) myCustomList.push(rec);
        } else if (rk === 'back' || rk === 'bt1' || rk === 'bt2') {
          if (!isAllowedCoordinatorEmail(recEmail)) bckList.push(rec);
        } else {
          if (!isAllowedCoordinatorEmail(recEmail)) fwdList.push(rec);
        }
      });

      const sortDesc = (a, b) => getTimestampMs(b.serverTimestamp || b.submittedAt) - getTimestampMs(a.serverTimestamp || a.submittedAt);
      myEvalList.sort(sortDesc);
      myCustomList.sort(sortDesc);
      fwdList.sort(sortDesc);
      bckList.sort(sortDesc);

      state.mySubmittedEvaluations = myEvalList;
      state.myCustomEvaluations = myCustomList;
      state.forwardSubmissions = fwdList;
      state.backSubmissions = bckList;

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

  activeUnsubscribers = [unsubMe, unsubItems, unsubSynthesis, unsubCustomEval, unsubDraft, unsubHistory];
}

function smartRefreshUI() {
  const activeEl = document.activeElement;
  const isTyping = activeEl && (activeEl.tagName === 'TEXTAREA' || activeEl.tagName === 'INPUT');
  if (!isTyping) {
    renderExpertPage();
    return;
  }
  const isCustom = state.activeSection === 'custom';
  const localMap = isCustom ? state.localCustomEvalDrafts : state.localEvalDrafts;
  document.querySelectorAll('[data-bind-eval]').forEach(el => {
    if (el === activeEl) return;
    const itemId = el.getAttribute('data-bind-eval');
    if (!(localMap[itemId] && 'comment' in localMap[itemId])) {
      const savedComment = (isCustom ? getSavedCustomEvalEntry(itemId) : getSavedEvalEntry(itemId)).comment || '';
      if (el.value !== savedComment) {
        el.value = savedComment;
        autoResizeTextarea(el);
      }
    }
  });
  updateLiveEvaluationSummaryUI();
}

// ============================================================================
// 6. NGUỒN BẢN GỐC, DỊCH XUÔI 1–2, DỊCH NGƯỢC 1–2 & BẢN TỔNG HỢP TỪ ĐIỀU PHỐI VIÊN
// ============================================================================
function hasPublishedForwardSynthesis() {
  const syn = state.forwardSynthesis;
  if (!syn || !syn.publishedToExpert || !syn.publishedItems) {
    return false;
  }
  return getOrderedItemIds().some(
    id => String((syn.publishedItems[id] && syn.publishedItems[id].text) || '').trim().length > 0
  );
}

// Lấy bản mới nhất của từng dịch giả (giữ cố định thứ tự 1, 2... theo thời điểm gửi đầu tiên)
function getLatestSubmissionsByTranslator(list) {
  const byTranslator = new Map();
  (list || []).forEach(sub => {
    const key = String(sub.submittedByEmail || '').trim().toLowerCase()
      || String(sub.translatorKey || '').trim()
      || String(sub.submittedByUid || '').trim()
      || sub.id;
    const ms = getTimestampMs(sub.serverTimestamp || sub.submittedAt);
    if (!byTranslator.has(key)) {
      byTranslator.set(key, { firstMs: ms, latestMs: ms, latestSub: sub });
    } else {
      const entry = byTranslator.get(key);
      if (ms > 0 && (entry.firstMs === 0 || ms < entry.firstMs)) entry.firstMs = ms;
      if (ms >= entry.latestMs) {
        entry.latestMs = ms;
        entry.latestSub = sub;
      }
    }
  });
  return Array.from(byTranslator.values())
    .sort((a, b) => a.firstMs - b.firstMs)
    .map(x => x.latestSub);
}

function getCurrentSynthesisVersionMeta() {
  if (!hasPublishedForwardSynthesis()) return null;
  const syn = state.forwardSynthesis;
  const versionId = String(
    syn.latestVersionId ||
    (syn.publishedAt ? `pub_${syn.publishedAt}` : 'v1')
  ).trim();
  const versionNumber = syn.latestVersionNumber ? Number(syn.latestVersionNumber) : null;
  const publishedAt = syn.publishedAt || '';
  return {
    versionId,
    versionNumber,
    publishedAt,
    publishedItems: syn.publishedItems || {}
  };
}

function doesMySubmissionMatchCurrentVersion(sub) {
  const meta = getCurrentSynthesisVersionMeta();
  if (!sub || !meta) return false;
  if (sub.synthesisVersionId) {
    return String(sub.synthesisVersionId).trim() === meta.versionId;
  }
  if (sub.synthesisVersionNumber && meta.versionNumber) {
    return Number(sub.synthesisVersionNumber) === Number(meta.versionNumber);
  }
  const orderedIds = getOrderedItemIds();
  if (!sub.snapshot || orderedIds.length === 0) return false;
  return orderedIds.every(id => {
    const pubTxt = stripLeadingNumber((meta.publishedItems[id] && meta.publishedItems[id].text) || '').trim();
    const snapTxt = stripLeadingNumber((sub.snapshot[id] && sub.snapshot[id].vietnamese) || '').trim();
    return pubTxt === snapTxt;
  });
}

// ============================================================================
// 6B. NGUỒN BẢNG ĐÁNH GIÁ TÙY CHỌN DO ĐIỀU PHỐI VIÊN NHẬP & ĐỒNG BỘ
// ============================================================================
function hasPublishedCustomEvaluation() {
  const ce = state.customEvaluation;
  return Boolean(
    ce &&
    ce.published &&
    Array.isArray(ce.publishedColumns) &&
    ce.publishedColumns.length > 0 &&
    Array.isArray(ce.publishedRows) &&
    ce.publishedRows.length > 0
  );
}

function getCurrentCustomVersionMeta() {
  if (!hasPublishedCustomEvaluation()) return null;
  const ce = state.customEvaluation;
  const versionId = String(
    ce.publishedVersionId ||
    (ce.publishedAt ? `custom_${ce.publishedAt}` : 'custom_v1')
  ).trim();
  const versionNumber = ce.publishedVersionNumber ? Number(ce.publishedVersionNumber) : 1;
  return {
    versionId,
    versionNumber,
    publishedAt: ce.publishedAt || '',
    title: String(ce.publishedTitle || ce.title || 'Đánh giá tùy chọn').trim() || 'Đánh giá tùy chọn',
    columns: ce.publishedColumns || [],
    rows: ce.publishedRows || []
  };
}

function doesMyCustomSubmissionMatchCurrentVersion(sub) {
  const meta = getCurrentCustomVersionMeta();
  if (!sub || !meta) return false;
  if (sub.customVersionId) {
    return String(sub.customVersionId).trim() === meta.versionId;
  }
  if (sub.customVersionNumber && meta.versionNumber) {
    return Number(sub.customVersionNumber) === Number(meta.versionNumber);
  }
  return false;
}

function getCurrentSavedCustomEvalMap() {
  const docData = state.expertDraftDocData;
  const meta = getCurrentCustomVersionMeta();
  if (!docData || !meta) return {};
  if (docData.customByVersion && docData.customByVersion[meta.versionId]) {
    return docData.customByVersion[meta.versionId];
  }
  return {};
}

function getSavedCustomEvalEntry(rowId) {
  const map = getCurrentSavedCustomEvalMap();
  const raw = map[rowId] || {};
  return {
    clarityScore: raw.clarityScore ?? null,
    relevanceScore: raw.relevanceScore ?? null,
    comment: raw.comment || '',
    updatedAt: raw.updatedAt || ''
  };
}

function getCustomEvalEntry(rowId) {
  const saved = getSavedCustomEvalEntry(rowId);
  const local = state.localCustomEvalDrafts[rowId] || {};
  return {
    clarityScore: 'clarityScore' in local ? local.clarityScore : (saved.clarityScore ?? null),
    relevanceScore: 'relevanceScore' in local ? local.relevanceScore : (saved.relevanceScore ?? null),
    comment: 'comment' in local ? local.comment : (saved.comment || '')
  };
}

function getCustomRowEvalStatus(rowId) {
  const entry = getCustomEvalEntry(rowId);
  const cl = Number(entry.clarityScore);
  const rel = Number(entry.relevanceScore);
  if (!(cl >= 1 && cl <= 4) || !(rel >= 1 && rel <= 4)) return 'unscored';
  if ((cl <= 3 || rel <= 3) && !String(entry.comment || '').trim()) return 'needs_comment';
  return 'complete';
}

function calcCustomProgress() {
  const meta = getCurrentCustomVersionMeta();
  const rows = meta ? meta.rows : [];
  const total = rows.length;
  let completed = 0;
  let needsComment = 0;
  let unscored = 0;

  rows.forEach(r => {
    const entry = getCustomEvalEntry(r.id);
    const st = getCustomRowEvalStatus(r.id);
    if (st === 'complete') completed += 1;
    else if (st === 'unscored') unscored += 1;
    if (entryNeedsComment(entry)) needsComment += 1;
  });

  const percent = total > 0 ? Math.round((completed / total) * 100) : 0;
  return { total, completed, needsComment, unscored, unfinished: total - completed, percent };
}

// Lấy đầy đủ nội dung các cột cho 1 mục (Bản gốc, Dịch xuôi 1-2, Dịch ngược 1-2, Dịch xuôi tổng hợp)
function getRowTexts(itemId, cachedForwardSubs = null, cachedBackSubs = null) {
  const item = state.items[itemId] || {};
  const syn = state.forwardSynthesis;
  const fwdSubs = cachedForwardSubs || getLatestSubmissionsByTranslator(state.forwardSubmissions);
  const bckSubs = cachedBackSubs || getLatestSubmissionsByTranslator(state.backSubmissions);

  let vietnameseText = '';
  if (syn && syn.publishedToExpert && syn.publishedItems && syn.publishedItems[itemId]) {
    vietnameseText = stripLeadingNumber(syn.publishedItems[itemId].text || '');
  }

  const fwdCount = Math.max(2, fwdSubs.length);
  const forwardList = [];
  for (let i = 0; i < fwdCount; i += 1) {
    const sub = fwdSubs[i];
    const txt = sub && sub.snapshot && sub.snapshot[itemId] ? stripLeadingNumber(sub.snapshot[itemId].text || '') : '';
    forwardList.push(txt);
  }

  const bckCount = Math.max(2, bckSubs.length);
  const backList = [];
  for (let i = 0; i < bckCount; i += 1) {
    const sub = bckSubs[i];
    const txt = sub && sub.snapshot && sub.snapshot[itemId] ? stripLeadingNumber(sub.snapshot[itemId].text || '') : '';
    backList.push(txt);
  }

  return {
    english: toSentenceCase(stripLeadingNumber(item.source || '')),
    forwardList,
    backList,
    vietnamese: vietnameseText
  };
}

// ============================================================================
// 7. QUẢN LÝ ĐIỂM RÕ RÀNG & LIÊN QUAN (1–3 BẮT BUỘC GÓP Ý, 4 KHÔNG CẦN) & TỰ ĐỘNG LƯU
// ============================================================================
function getCurrentSavedEvalMap() {
  const docData = state.expertDraftDocData;
  const meta = getCurrentSynthesisVersionMeta();
  if (!docData || !meta) return {};
  if (docData.forwardByVersion && docData.forwardByVersion[meta.versionId]) {
    return docData.forwardByVersion[meta.versionId];
  }
  if (docData.forward) {
    if (docData.synthesisVersionId && String(docData.synthesisVersionId).trim() === meta.versionId) {
      return docData.forward;
    }
    if (!docData.synthesisVersionId && (!meta.versionNumber || meta.versionNumber <= 1)) {
      return docData.forward;
    }
  }
  return {};
}

function getSavedEvalEntry(itemId) {
  const map = getCurrentSavedEvalMap();
  const raw = map[itemId] || {};
  return {
    clarityScore: raw.clarityScore ?? null,
    relevanceScore: raw.relevanceScore ?? null,
    comment: raw.comment || '',
    updatedAt: raw.updatedAt || ''
  };
}

function getEvalEntry(itemId) {
  const saved = getSavedEvalEntry(itemId);
  const local = state.localEvalDrafts[itemId] || {};
  return {
    clarityScore: 'clarityScore' in local ? local.clarityScore : (saved.clarityScore ?? null),
    relevanceScore: 'relevanceScore' in local ? local.relevanceScore : (saved.relevanceScore ?? null),
    comment: 'comment' in local ? local.comment : (saved.comment || '')
  };
}

function entryNeedsComment(entry) {
  const cl = Number(entry && entry.clarityScore);
  const rel = Number(entry && entry.relevanceScore);
  const hasLowScore = (cl >= 1 && cl <= 3) || (rel >= 1 && rel <= 3);
  return hasLowScore && !String((entry && entry.comment) || '').trim();
}

// Kiểm tra trạng thái hợp lệ của 1 mục:
// - Thiếu điểm Rõ ràng hoặc thiếu điểm Liên quan -> 'unscored'
// - Đã chấm đủ 2 tiêu chí nhưng có ít nhất 1 điểm 1–3 mà góp ý rỗng -> 'needs_comment'
// - Đã chấm đủ 2 tiêu chí và (cả 2 đều điểm 4 hoặc đã có góp ý) -> 'complete'
function getItemEvalStatus(itemId) {
  const entry = getEvalEntry(itemId);
  const cl = Number(entry.clarityScore);
  const rel = Number(entry.relevanceScore);
  const hasClarity = cl >= 1 && cl <= 4;
  const hasRelevance = rel >= 1 && rel <= 4;

  if (!hasClarity || !hasRelevance) {
    return 'unscored';
  }
  if ((cl <= 3 || rel <= 3) && !String(entry.comment || '').trim()) {
    return 'needs_comment';
  }
  return 'complete';
}

function calcProgress() {
  const ids = getOrderedItemIds();
  const total = ids.length;
  let completed = 0;
  let needsComment = 0;
  let unscored = 0;

  ids.forEach(id => {
    const entry = getEvalEntry(id);
    const st = getItemEvalStatus(id);
    if (st === 'complete') completed += 1;
    else if (st === 'unscored') unscored += 1;
    if (entryNeedsComment(entry)) needsComment += 1;
  });

  const percent = total > 0 ? Math.round((completed / total) * 100) : 0;
  return { total, completed, needsComment, unscored, unfinished: total - completed, percent };
}

function getDirtyEvalCount() {
  const fwdDirty = Object.values(state.localEvalDrafts).filter(d => d && Object.keys(d).length > 0).length;
  const customDirty = Object.values(state.localCustomEvalDrafts).filter(d => d && Object.keys(d).length > 0).length;
  return fwdDirty + customDirty;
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

function scheduleAutoSave() {
  if (getDirtyEvalCount() > 0) {
    setAutoSaveStatusUI('saving');
    clearTimeout(autoSaveTimer);
    autoSaveTimer = setTimeout(() => {
      flushAutoSaveEvaluations();
    }, 600);
  } else {
    clearTimeout(autoSaveTimer);
    setAutoSaveStatusUI('saved');
  }
}

function updateRowVisualState(itemId) {
  const safeId = itemIdSafe(itemId);
  const isCustom = state.activeSection === 'custom';
  const entry = isCustom ? getCustomEvalEntry(itemId) : getEvalEntry(itemId);
  const status = isCustom ? getCustomRowEvalStatus(itemId) : getItemEvalStatus(itemId);
  const needsComment = entryNeedsComment(entry);
  const clScore = Number(entry.clarityScore || 0);
  const relScore = Number(entry.relevanceScore || 0);
  const clRubric = getRubricItem(clScore);
  const relRubric = getRubricItem(relScore);

  // 1. Cập nhật màu số STT
  const numEl = document.getElementById(`row-num-${safeId}`);
  if (numEl) {
    if (status === 'complete') numEl.className = 'text-xs font-bold text-emerald-700';
    else if (needsComment) numEl.className = 'text-xs font-bold text-rose-600';
    else numEl.className = 'text-xs font-bold text-slate-500';
  }

  // 2. Cập nhật trạng thái 4 nút điểm cho Mức độ rõ ràng & Mức độ liên quan
  SCORE_RUBRIC.forEach(r => {
    const clBtn = document.getElementById(`score-btn-${safeId}-clarity-${r.score}`);
    if (clBtn) {
      const isActive = clScore === r.score;
      clBtn.className = `w-7 h-7 rounded-lg border text-xs font-bold transition flex items-center justify-center ${
        isActive ? r.activeClass : r.idleClass
      }`;
      clBtn.setAttribute('aria-pressed', isActive ? 'true' : 'false');
    }

    const relBtn = document.getElementById(`score-btn-${safeId}-relevance-${r.score}`);
    if (relBtn) {
      const isActive = relScore === r.score;
      relBtn.className = `w-7 h-7 rounded-lg border text-xs font-bold transition flex items-center justify-center ${
        isActive ? r.activeClass : r.idleClass
      }`;
      relBtn.setAttribute('aria-pressed', isActive ? 'true' : 'false');
    }
  });

  // 3. Cập nhật nhãn mức độ cho từng tiêu chí
  const clLabelEl = document.getElementById(`score-level-label-${safeId}-clarity`);
  if (clLabelEl) {
    if (clRubric) {
      clLabelEl.className = `inline-block mt-1 px-1.5 py-0.5 text-[10px] font-semibold rounded border leading-tight ${clRubric.badgeClass}`;
      clLabelEl.textContent = clRubric.clarity;
    } else {
      clLabelEl.className = 'hidden';
      clLabelEl.textContent = '';
    }
  }

  const relLabelEl = document.getElementById(`score-level-label-${safeId}-relevance`);
  if (relLabelEl) {
    if (relRubric) {
      relLabelEl.className = `inline-block mt-1 px-1.5 py-0.5 text-[10px] font-semibold rounded border leading-tight ${relRubric.badgeClass}`;
      relLabelEl.textContent = relRubric.relevance;
    } else {
      relLabelEl.className = 'hidden';
      relLabelEl.textContent = '';
    }
  }

  // 4. Cập nhật viền ô góp ý & nhắc nhở bắt buộc góp ý (khi có điểm 1–3 ở bất kỳ tiêu chí nào)
  const commentCell = document.getElementById(`comment-cell-${safeId}`);
  const reqNotice = document.getElementById(`comment-required-notice-${safeId}`);
  if (commentCell) {
    if (needsComment) {
      commentCell.classList.add('bg-rose-50/70', 'ring-2', 'ring-inset', 'ring-rose-300');
      commentCell.classList.remove('bg-white');
    } else {
      commentCell.classList.remove('bg-rose-50/70', 'ring-2', 'ring-inset', 'ring-rose-300');
      commentCell.classList.add('bg-white');
    }
  }
  if (reqNotice) {
    reqNotice.classList.toggle('hidden', !needsComment);
  }
}

function updateLiveEvaluationSummaryUI() {
  const isCustom = state.activeSection === 'custom';
  const backpaqProg = calcProgress();
  const customProg = calcCustomProgress();
  const prog = isCustom ? customProg : backpaqProg;

  const badge = document.getElementById('section-progress-badge');
  if (badge) {
    badge.textContent = `${prog.completed}/${prog.total} (${prog.percent}%)`;
  }

  const tabBackpaqBadge = document.getElementById('tab-badge-backpaq');
  if (tabBackpaqBadge) tabBackpaqBadge.textContent = `${backpaqProg.completed}/${backpaqProg.total}`;

  const tabCustomBadge = document.getElementById('tab-badge-custom');
  if (tabCustomBadge) tabCustomBadge.textContent = `${customProg.completed}/${customProg.total}`;

  const filterAllEl = document.getElementById('filter-count-all');
  if (filterAllEl) filterAllEl.textContent = String(prog.total);

  const filterUnfEl = document.getElementById('filter-count-unfinished');
  if (filterUnfEl) filterUnfEl.textContent = String(prog.unfinished);

  const filterNeedEl = document.getElementById('filter-count-needs-comment');
  if (filterNeedEl) filterNeedEl.textContent = String(prog.needsComment);

  const submitBtn = document.getElementById('btn-submit-evaluation');
  if (submitBtn) {
    const isPublished = isCustom ? hasPublishedCustomEvaluation() : hasPublishedForwardSynthesis();
    const isAllDone = isPublished && prog.total > 0 && prog.completed >= prog.total;
    submitBtn.className = `px-4 py-2 text-sm font-bold rounded-xl shadow-sm transition ${
      isAllDone ? 'bg-emerald-600 hover:bg-emerald-700 text-white' : 'bg-slate-200 hover:bg-slate-300 text-slate-600'
    }`;
    submitBtn.title = !isPublished
      ? (isCustom ? 'Chờ Điều phối viên đồng bộ Bảng đánh giá tùy chọn' : 'Chờ Điều phối viên đồng bộ Bản dịch xuôi tổng hợp')
      : (isAllDone
        ? 'Gửi kết quả đánh giá cho Điều phối viên'
        : `Cần chấm đủ ${prog.total} mục và điền đủ góp ý cho các mục 1–3 điểm trước khi gửi`);
  }
}

function selectScore(itemId, criterion, scoreVal) {
  const isCustom = state.activeSection === 'custom';
  if (isCustom) {
    if (!getCurrentCustomVersionMeta()) {
      showToast('Chờ Điều phối viên đồng bộ Bảng đánh giá tùy chọn trước khi chấm điểm.', 'error');
      return;
    }
  } else {
    if (!getCurrentSynthesisVersionMeta()) {
      showToast('Chờ Điều phối viên đồng bộ Bản dịch xuôi tổng hợp trước khi chấm điểm.', 'error');
      return;
    }
  }

  const fieldKey = criterion === 'clarity' ? 'clarityScore' : 'relevanceScore';
  const saved = isCustom ? getSavedCustomEvalEntry(itemId) : getSavedEvalEntry(itemId);
  const localMap = isCustom ? state.localCustomEvalDrafts : state.localEvalDrafts;
  const nextScore = Number(scoreVal);

  if (!localMap[itemId]) localMap[itemId] = {};
  if (Number(saved[fieldKey] || 0) === nextScore) {
    delete localMap[itemId][fieldKey];
    if (Object.keys(localMap[itemId]).length === 0) {
      delete localMap[itemId];
    }
  } else {
    localMap[itemId][fieldKey] = nextScore;
  }

  updateRowVisualState(itemId);
  updateLiveEvaluationSummaryUI();
  scheduleAutoSave();

  // Nếu chọn 1–3 điểm mà chưa có góp ý -> đưa con trỏ vào ô Góp ý chỉnh sửa khi đã chấm đủ 2 tiêu chí
  if (nextScore >= 1 && nextScore <= 3) {
    const entry = isCustom ? getCustomEvalEntry(itemId) : getEvalEntry(itemId);
    const hasBoth = Number(entry.clarityScore) >= 1 && Number(entry.relevanceScore) >= 1;
    if (hasBoth && !String(entry.comment || '').trim()) {
      const ta = document.getElementById(`comment-input-${itemIdSafe(itemId)}`);
      if (ta) ta.focus();
    }
  }
}

function updateComment(itemId, value) {
  const isCustom = state.activeSection === 'custom';
  if (isCustom ? !getCurrentCustomVersionMeta() : !getCurrentSynthesisVersionMeta()) return;
  const saved = isCustom ? getSavedCustomEvalEntry(itemId) : getSavedEvalEntry(itemId);
  const localMap = isCustom ? state.localCustomEvalDrafts : state.localEvalDrafts;

  if (!localMap[itemId]) localMap[itemId] = {};
  if ((saved.comment || '') === value) {
    delete localMap[itemId].comment;
    if (Object.keys(localMap[itemId]).length === 0) {
      delete localMap[itemId];
    }
  } else {
    localMap[itemId].comment = value;
  }

  updateRowVisualState(itemId);
  updateLiveEvaluationSummaryUI();
  scheduleAutoSave();
}

async function flushAutoSaveEvaluations() {
  clearTimeout(autoSaveTimer);
  if (getDirtyEvalCount() === 0) {
    setAutoSaveStatusUI('saved');
    return;
  }
  const synMeta = getCurrentSynthesisVersionMeta();
  const customMeta = getCurrentCustomVersionMeta();
  const dirtyFwdIds = synMeta
    ? Object.keys(state.localEvalDrafts).filter(id => state.localEvalDrafts[id] && Object.keys(state.localEvalDrafts[id]).length > 0)
    : [];
  const dirtyCustomIds = customMeta
    ? Object.keys(state.localCustomEvalDrafts).filter(id => state.localCustomEvalDrafts[id] && Object.keys(state.localCustomEvalDrafts[id]).length > 0)
    : [];

  if (dirtyFwdIds.length === 0 && dirtyCustomIds.length === 0) {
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

  const myKey = getMyExpertKey();
  const nowIso = new Date().toISOString();
  const payload = {
    expertId: myKey,
    expertName: formatFullNameWithDegree(state.currentUser && state.currentUser.name, state.currentUser && state.currentUser.degree) || (state.currentUser && state.currentUser.email) || '',
    expertEmail: getUserEmail(fbUser) || (state.currentUser && state.currentUser.email) || '',
    updatedAt: nowIso
  };

  const forwardPatch = {};
  const sentFwdSnapshot = {};
  if (synMeta && dirtyFwdIds.length > 0) {
    dirtyFwdIds.forEach(id => {
      const prev = getSavedEvalEntry(id);
      const draft = state.localEvalDrafts[id];
      const nextClarity = 'clarityScore' in draft ? draft.clarityScore : (prev.clarityScore ?? null);
      const nextRelevance = 'relevanceScore' in draft ? draft.relevanceScore : (prev.relevanceScore ?? null);
      forwardPatch[id] = {
        clarityScore: nextClarity,
        relevanceScore: nextRelevance,
        score: (nextClarity && nextRelevance) ? Number(((Number(nextClarity) + Number(nextRelevance)) / 2).toFixed(2)) : null,
        comment: 'comment' in draft ? draft.comment : (prev.comment || ''),
        updatedAt: nowIso
      };
      sentFwdSnapshot[id] = { ...draft };
    });
    payload.synthesisVersionId = synMeta.versionId;
    payload.synthesisVersionNumber = synMeta.versionNumber;
    payload.synthesisPublishedAt = synMeta.publishedAt;
    payload.forwardByVersion = { [synMeta.versionId]: forwardPatch };
  }

  const customPatch = {};
  const sentCustomSnapshot = {};
  if (customMeta && dirtyCustomIds.length > 0) {
    dirtyCustomIds.forEach(id => {
      const prev = getSavedCustomEvalEntry(id);
      const draft = state.localCustomEvalDrafts[id];
      const nextClarity = 'clarityScore' in draft ? draft.clarityScore : (prev.clarityScore ?? null);
      const nextRelevance = 'relevanceScore' in draft ? draft.relevanceScore : (prev.relevanceScore ?? null);
      customPatch[id] = {
        clarityScore: nextClarity,
        relevanceScore: nextRelevance,
        score: (nextClarity && nextRelevance) ? Number(((Number(nextClarity) + Number(nextRelevance)) / 2).toFixed(2)) : null,
        comment: 'comment' in draft ? draft.comment : (prev.comment || ''),
        updatedAt: nowIso
      };
      sentCustomSnapshot[id] = { ...draft };
    });
    payload.customVersionId = customMeta.versionId;
    payload.customVersionNumber = customMeta.versionNumber;
    payload.customPublishedAt = customMeta.publishedAt;
    payload.customByVersion = { [customMeta.versionId]: customPatch };
  }

  try {
    await setDoc(getExpertDraftDoc(myKey), payload, { merge: true });
    if (!state.expertDraftDocData) state.expertDraftDocData = {};

    if (synMeta && dirtyFwdIds.length > 0) {
      if (!state.expertDraftDocData.forwardByVersion) state.expertDraftDocData.forwardByVersion = {};
      if (!state.expertDraftDocData.forwardByVersion[synMeta.versionId]) {
        state.expertDraftDocData.forwardByVersion[synMeta.versionId] = {};
      }
      Object.assign(state.expertDraftDocData.forwardByVersion[synMeta.versionId], forwardPatch);
      state.expertDraftDocData.synthesisVersionId = synMeta.versionId;
      state.expertDraftDocData.synthesisVersionNumber = synMeta.versionNumber;
      state.expertDraftDocData.synthesisPublishedAt = synMeta.publishedAt;

      Object.entries(sentFwdSnapshot).forEach(([id, sentDraft]) => {
        if (!state.localEvalDrafts[id]) return;
        Object.entries(sentDraft).forEach(([prop, sentVal]) => {
          if (state.localEvalDrafts[id][prop] === sentVal) delete state.localEvalDrafts[id][prop];
        });
        if (Object.keys(state.localEvalDrafts[id]).length === 0) delete state.localEvalDrafts[id];
      });
    }

    if (customMeta && dirtyCustomIds.length > 0) {
      if (!state.expertDraftDocData.customByVersion) state.expertDraftDocData.customByVersion = {};
      if (!state.expertDraftDocData.customByVersion[customMeta.versionId]) {
        state.expertDraftDocData.customByVersion[customMeta.versionId] = {};
      }
      Object.assign(state.expertDraftDocData.customByVersion[customMeta.versionId], customPatch);
      state.expertDraftDocData.customVersionId = customMeta.versionId;
      state.expertDraftDocData.customVersionNumber = customMeta.versionNumber;
      state.expertDraftDocData.customPublishedAt = customMeta.publishedAt;

      Object.entries(sentCustomSnapshot).forEach(([id, sentDraft]) => {
        if (!state.localCustomEvalDrafts[id]) return;
        Object.entries(sentDraft).forEach(([prop, sentVal]) => {
          if (state.localCustomEvalDrafts[id][prop] === sentVal) delete state.localCustomEvalDrafts[id][prop];
        });
        if (Object.keys(state.localCustomEvalDrafts[id]).length === 0) delete state.localCustomEvalDrafts[id];
      });
    }

    const savedTime = new Date(nowIso).toLocaleTimeString('vi-VN', { hour: '2-digit', minute: '2-digit' });
    setAutoSaveStatusUI('saved', `Đã tự động lưu lúc ${savedTime}`);
  } catch (err) {
    console.error('Error auto-saving expert evaluations:', err);
    setAutoSaveStatusUI('error', 'Lỗi tự động lưu');
  } finally {
    isAutoSaving = false;
    if (hasQueuedAutoSave || getDirtyEvalCount() > 0) {
      hasQueuedAutoSave = false;
      clearTimeout(autoSaveTimer);
      autoSaveTimer = setTimeout(() => {
        flushAutoSaveEvaluations();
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
  if (ta && document.activeElement !== ta) ta.focus();
}

// ============================================================================
// 8. GỬI ĐÁNH GIÁ CHÍNH THỨC (KIỂM TRA CHẶT ĐIỂM 1–3 BẮT BUỘC GÓP Ý)
// ============================================================================
function confirmSubmitEvaluation() {
  if (state.activeSection === 'custom') {
    confirmSubmitCustomEvaluation();
    return;
  }
  if (!isCloudReady()) {
    showToast('Chưa kết nối máy chủ dữ liệu.', 'error');
    return;
  }

  if (!hasPublishedForwardSynthesis()) {
    showToast('Điều phối viên chưa đồng bộ Bản dịch xuôi tổng hợp sang trang chuyên gia.', 'error');
    return;
  }

  const orderedIds = getOrderedItemIds();
  const unscoredList = [];
  const missingCommentList = [];

  orderedIds.forEach((id, idx) => {
    const entry = getEvalEntry(id);
    const st = getItemEvalStatus(id);
    if (st === 'unscored') unscoredList.push({ id, stt: idx + 1 });
    if (entryNeedsComment(entry)) missingCommentList.push({ id, stt: idx + 1 });
  });

  if (unscoredList.length > 0 || missingCommentList.length > 0) {
    const parts = [];
    if (unscoredList.length > 0) {
      const preview = unscoredList.slice(0, 6).map(x => x.stt).join(', ') + (unscoredList.length > 6 ? '...' : '');
      parts.push(`chưa chấm đủ cả 2 tiêu chí ở ${unscoredList.length} mục (STT: ${preview})`);
    }
    if (missingCommentList.length > 0) {
      const preview = missingCommentList.slice(0, 6).map(x => x.stt).join(', ') + (missingCommentList.length > 6 ? '...' : '');
      parts.push(`còn ${missingCommentList.length} mục có điểm 1–3 bắt buộc điền góp ý (STT: ${preview})`);
    }

    showToast(`Không thể gửi đánh giá: ${parts.join('; ')}.`, 'error');

    const firstIssue = missingCommentList[0] || unscoredList[0];
    if (firstIssue) {
      const firstSafeId = itemIdSafe(firstIssue.id);
      const focusFirstIssue = () => {
        const rowEl = document.getElementById(`eval-row-${firstSafeId}`);
        if (rowEl) rowEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
        if (missingCommentList.length > 0) {
          const ta = document.getElementById(`comment-input-${firstSafeId}`);
          if (ta) setTimeout(() => ta.focus(), 250);
        }
      };

      if (!document.getElementById(`eval-row-${firstSafeId}`)) {
        state.filterMode = 'ALL';
        renderExpertPage();
        setTimeout(focusFirstIssue, 100);
      } else {
        focusFirstIssue();
      }
    }
    return;
  }

  let sumClarity = 0;
  let sumRelevance = 0;
  orderedIds.forEach(id => {
    const e = getEvalEntry(id);
    sumClarity += Number(e.clarityScore || 0);
    sumRelevance += Number(e.relevanceScore || 0);
  });
  const avgClarity = (sumClarity / orderedIds.length).toFixed(2);
  const avgRelevance = (sumRelevance / orderedIds.length).toFixed(2);
  const avgOverall = ((Number(avgClarity) + Number(avgRelevance)) / 2).toFixed(2);
  const synMeta = getCurrentSynthesisVersionMeta();
  const synVerLabel = synMeta && synMeta.versionNumber ? ` (Phiên bản #${synMeta.versionNumber})` : '';

  openConfirmDialog(
    'Xác nhận gửi đánh giá',
    `Bạn đã hoàn thành đầy đủ ${orderedIds.length}/${orderedIds.length} mục cho Bản dịch xuôi tổng hợp${synVerLabel}.\nBạn có chắc chắn muốn gửi kết quả đánh giá này?`,
    async () => {
      try {
        clearTimeout(autoSaveTimer);
        await flushAutoSaveEvaluations();

        const myKey = getMyExpertKey();
        const nowIso = new Date().toISOString();
        const snapshot = {};
        const cachedFwdSubs = getLatestSubmissionsByTranslator(state.forwardSubmissions);
        const cachedBckSubs = getLatestSubmissionsByTranslator(state.backSubmissions);

        orderedIds.forEach(id => {
          const entry = getEvalEntry(id);
          const texts = getRowTexts(id, cachedFwdSubs, cachedBckSubs);
          const clNum = Number(entry.clarityScore);
          const relNum = Number(entry.relevanceScore);
          const clRb = getRubricItem(clNum);
          const relRb = getRubricItem(relNum);
          snapshot[id] = {
            english: texts.english || '',
            forward1: texts.forwardList[0] || '',
            forward2: texts.forwardList[1] || '',
            forwardList: texts.forwardList,
            back1: texts.backList[0] || '',
            back2: texts.backList[1] || '',
            backList: texts.backList,
            vietnamese: texts.vietnamese || '',
            clarityScore: clNum,
            clarityLevel: clRb ? clRb.clarity : '',
            relevanceScore: relNum,
            relevanceLevel: relRb ? relRb.relevance : '',
            score: Number(((clNum + relNum) / 2).toFixed(2)),
            comment: String(entry.comment || '').trim()
          };
        });

        const versionId = `expert_forward_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
        const fullDisplayName = formatFullNameWithDegree(
          state.currentUser && state.currentUser.name,
          state.currentUser && state.currentUser.degree
        ) || (state.currentUser && state.currentUser.email) || 'Thành viên Hội đồng';

        const baseRecord = {
          id: versionId,
          roleKey: 'expert_forward',
          evaluationSection: 'forward',
          evaluationSectionLabel: 'Bản dịch xuôi tổng hợp',
          synthesisVersionId: synMeta ? synMeta.versionId : '',
          synthesisVersionNumber: synMeta ? synMeta.versionNumber : null,
          synthesisPublishedAt: synMeta ? synMeta.publishedAt : '',
          expertKey: myKey,
          submitted: true,
          submittedAt: nowIso,
          submittedBy: fullDisplayName,
          submittedByDegree: (state.currentUser && state.currentUser.degree) || '',
          submittedByEmail: getUserEmail(fbUser) || (state.currentUser && state.currentUser.email) || '',
          submittedByUid: (fbUser && fbUser.uid) || '',
          completedCount: orderedIds.length,
          totalCount: orderedIds.length,
          averageClarityScore: Number(avgClarity),
          averageRelevanceScore: Number(avgRelevance),
          averageScore: Number(avgOverall),
          snapshot
        };

        await setDoc(getSubmissionHistoryDoc(versionId), {
          ...baseRecord,
          serverTimestamp: serverTimestamp()
        });

        state.mySubmittedEvaluations = [
          baseRecord,
          ...state.mySubmittedEvaluations.filter(x => x.id !== versionId)
        ];

        renderExpertPage();
        showToast('Đã gửi kết quả đánh giá thành công!', 'success');
      } catch (err) {
        console.error('Submit evaluation error:', err);
        showToast('Lỗi khi gửi kết quả đánh giá lên hệ thống.', 'error');
      }
    }
  );
}

function confirmSubmitCustomEvaluation() {
  if (!isCloudReady()) {
    showToast('Chưa kết nối máy chủ dữ liệu.', 'error');
    return;
  }

  const meta = getCurrentCustomVersionMeta();
  if (!meta || meta.rows.length === 0) {
    showToast('Điều phối viên chưa đồng bộ Bảng đánh giá tùy chọn sang trang chuyên gia.', 'error');
    return;
  }

  const unscoredList = [];
  const missingCommentList = [];
  meta.rows.forEach((row, idx) => {
    const entry = getCustomEvalEntry(row.id);
    const st = getCustomRowEvalStatus(row.id);
    if (st === 'unscored') unscoredList.push({ id: row.id, stt: idx + 1 });
    if (entryNeedsComment(entry)) missingCommentList.push({ id: row.id, stt: idx + 1 });
  });

  if (unscoredList.length > 0 || missingCommentList.length > 0) {
    const parts = [];
    if (unscoredList.length > 0) {
      const preview = unscoredList.slice(0, 6).map(x => x.stt).join(', ') + (unscoredList.length > 6 ? '...' : '');
      parts.push(`chưa chấm đủ cả 2 tiêu chí ở ${unscoredList.length} mục (STT: ${preview})`);
    }
    if (missingCommentList.length > 0) {
      const preview = missingCommentList.slice(0, 6).map(x => x.stt).join(', ') + (missingCommentList.length > 6 ? '...' : '');
      parts.push(`còn ${missingCommentList.length} mục có điểm 1–3 bắt buộc điền góp ý (STT: ${preview})`);
    }

    showToast(`Không thể gửi đánh giá: ${parts.join('; ')}.`, 'error');

    const firstIssue = missingCommentList[0] || unscoredList[0];
    if (firstIssue) {
      const firstSafeId = itemIdSafe(firstIssue.id);
      const focusFirstIssue = () => {
        const rowEl = document.getElementById(`eval-row-${firstSafeId}`);
        if (rowEl) rowEl.scrollIntoView({ behavior: 'smooth', block: 'center' });
        if (missingCommentList.length > 0) {
          const ta = document.getElementById(`comment-input-${firstSafeId}`);
          if (ta) setTimeout(() => ta.focus(), 250);
        }
      };

      if (!document.getElementById(`eval-row-${firstSafeId}`)) {
        state.filterMode = 'ALL';
        renderExpertPage();
        setTimeout(focusFirstIssue, 100);
      } else {
        focusFirstIssue();
      }
    }
    return;
  }

  let sumClarity = 0;
  let sumRelevance = 0;
  meta.rows.forEach(row => {
    const e = getCustomEvalEntry(row.id);
    sumClarity += Number(e.clarityScore || 0);
    sumRelevance += Number(e.relevanceScore || 0);
  });
  const avgClarity = (sumClarity / meta.rows.length).toFixed(2);
  const avgRelevance = (sumRelevance / meta.rows.length).toFixed(2);
  const avgOverall = ((Number(avgClarity) + Number(avgRelevance)) / 2).toFixed(2);
  const verLabel = meta.versionNumber ? ` (Phiên bản #${meta.versionNumber})` : '';

  openConfirmDialog(
    `Xác nhận gửi ${meta.title}`,
    `Bạn đã hoàn thành đầy đủ ${meta.rows.length}/${meta.rows.length} mục cho "${meta.title}"${verLabel}.\nBạn có chắc chắn muốn gửi kết quả đánh giá này?`,
    async () => {
      try {
        clearTimeout(autoSaveTimer);
        await flushAutoSaveEvaluations();

        const myKey = getMyExpertKey();
        const nowIso = new Date().toISOString();
        const snapshot = {};

        meta.rows.forEach((row, idx) => {
          const entry = getCustomEvalEntry(row.id);
          const clNum = Number(entry.clarityScore);
          const relNum = Number(entry.relevanceScore);
          const clRb = getRubricItem(clNum);
          const relRb = getRubricItem(relNum);
          const cellsCopy = {};
          meta.columns.forEach(col => {
            cellsCopy[col.id] = String((row.cells && row.cells[col.id]) || '');
          });
          snapshot[row.id] = {
            order: idx,
            cells: cellsCopy,
            clarityScore: clNum,
            clarityLevel: clRb ? clRb.clarity : '',
            relevanceScore: relNum,
            relevanceLevel: relRb ? relRb.relevance : '',
            score: Number(((clNum + relNum) / 2).toFixed(2)),
            comment: String(entry.comment || '').trim()
          };
        });

        const versionId = `expert_custom_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
        const fullDisplayName = formatFullNameWithDegree(
          state.currentUser && state.currentUser.name,
          state.currentUser && state.currentUser.degree
        ) || (state.currentUser && state.currentUser.email) || 'Thành viên Hội đồng';

        const baseRecord = {
          id: versionId,
          roleKey: 'expert_custom',
          evaluationSection: 'custom',
          evaluationSectionLabel: meta.title,
          customTitle: meta.title,
          customVersionId: meta.versionId,
          customVersionNumber: meta.versionNumber,
          customPublishedAt: meta.publishedAt,
          customColumns: meta.columns.map(c => ({ id: c.id, label: c.label })),
          customRowIds: meta.rows.map(r => r.id),
          expertKey: myKey,
          submitted: true,
          submittedAt: nowIso,
          submittedBy: fullDisplayName,
          submittedByDegree: (state.currentUser && state.currentUser.degree) || '',
          submittedByEmail: getUserEmail(fbUser) || (state.currentUser && state.currentUser.email) || '',
          submittedByUid: (fbUser && fbUser.uid) || '',
          completedCount: meta.rows.length,
          totalCount: meta.rows.length,
          averageClarityScore: Number(avgClarity),
          averageRelevanceScore: Number(avgRelevance),
          averageScore: Number(avgOverall),
          snapshot
        };

        await setDoc(getSubmissionHistoryDoc(versionId), {
          ...baseRecord,
          serverTimestamp: serverTimestamp()
        });

        state.myCustomEvaluations = [
          baseRecord,
          ...state.myCustomEvaluations.filter(x => x.id !== versionId)
        ];

        renderExpertPage();
        showToast(`Đã gửi kết quả "${meta.title}" thành công!`, 'success');
      } catch (err) {
        console.error('Submit custom evaluation error:', err);
        showToast('Lỗi khi gửi kết quả đánh giá tùy chọn lên hệ thống.', 'error');
      }
    }
  );
}

// ============================================================================
// 9. RENDER GIAO DIỆN CHÍNH (BACK-PAQ-10 & PHẦN ĐÁNH GIÁ TÙY CHỌN)
// ============================================================================
function setActiveSection(sectionKey) {
  const next = sectionKey === 'custom' ? 'custom' : 'backpaq';
  if (state.activeSection === next) return;
  flushAutoSaveEvaluations();
  state.activeSection = next;
  state.filterMode = 'ALL';
  renderExpertPage();
}

function setFilterMode(mode) {
  state.filterMode = mode;
  renderExpertPage();
}

function toggleGuidePanel() {
  state.guideOpen = !state.guideOpen;
  renderExpertPage();
}

function getFilteredItemIds() {
  return getOrderedItemIds().filter(id => {
    const entry = getEvalEntry(id);
    const st = getItemEvalStatus(id);
    if (state.filterMode === 'UNFINISHED') return st !== 'complete';
    if (state.filterMode === 'NEEDS_COMMENT') return entryNeedsComment(entry);
    return true;
  });
}

function getFilteredCustomRows() {
  const meta = getCurrentCustomVersionMeta();
  const rows = meta ? meta.rows : [];
  return rows.filter(row => {
    const entry = getCustomEvalEntry(row.id);
    const st = getCustomRowEvalStatus(row.id);
    if (state.filterMode === 'UNFINISHED') return st !== 'complete';
    if (state.filterMode === 'NEEDS_COMMENT') return entryNeedsComment(entry);
    return true;
  });
}

function renderSubmissionBadge() {
  if (state.activeSection === 'custom') {
    const meta = getCurrentCustomVersionMeta();
    const list = state.myCustomEvaluations;
    const currentVersionSubs = meta ? list.filter(doesMyCustomSubmissionMatchCurrentVersion) : [];
    if (currentVersionSubs.length > 0) {
      const latestTime = formatSavedTime(currentVersionSubs[0].serverTimestamp || currentVersionSubs[0].submittedAt);
      const verSuffix = meta && meta.versionNumber ? ` cho Phiên bản #${meta.versionNumber}` : '';
      return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200">✓ Đã gửi ${currentVersionSubs.length} bản${verSuffix} (mới nhất: ${latestTime})</span>`;
    }
    if (meta && list.length > 0) {
      return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-full bg-amber-50 text-amber-800 border border-amber-200">Chưa gửi cho Phiên bản #${meta.versionNumber}</span>`;
    }
    return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-full bg-amber-50 text-amber-800 border border-amber-200">Chưa gửi cho Điều phối viên</span>`;
  }

  const meta = getCurrentSynthesisVersionMeta();
  const list = state.mySubmittedEvaluations;
  const currentVersionSubs = meta ? list.filter(doesMySubmissionMatchCurrentVersion) : [];

  if (currentVersionSubs.length > 0) {
    const latestTime = formatSavedTime(currentVersionSubs[0].serverTimestamp || currentVersionSubs[0].submittedAt);
    const verSuffix = meta && meta.versionNumber ? ` cho Phiên bản #${meta.versionNumber}` : '';
    return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200">✓ Đã gửi ${currentVersionSubs.length} bản${verSuffix} (mới nhất: ${latestTime})</span>`;
  }
  if (meta && list.length > 0) {
    const verText = meta.versionNumber ? `Phiên bản #${meta.versionNumber}` : 'phiên bản mới nhất';
    return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-full bg-amber-50 text-amber-800 border border-amber-200">Chưa gửi cho ${verText}</span>`;
  }
  return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 text-xs font-semibold rounded-full bg-amber-50 text-amber-800 border border-amber-200">Chưa gửi cho Điều phối viên</span>`;
}

function renderRubricGuideCard() {
  return `
    <div class="bg-white rounded-2xl border border-sky-200 shadow-sm overflow-hidden">
      <button
        type="button"
        onclick="toggleGuidePanel()"
        class="w-full px-5 py-3 bg-sky-100/80 hover:bg-sky-100 text-left flex items-center justify-between gap-2 transition"
      >
        <h3 class="text-sm font-bold text-sky-950 uppercase tracking-wider">Hướng dẫn đánh giá (1 – 4 điểm)</h3>
        <span class="text-xs font-semibold text-sky-800">
          ${state.guideOpen ? 'Thu gọn ▲' : 'Mở rộng ▼'}
        </span>
      </button>

      ${state.guideOpen ? `
        <div class="overflow-x-auto border-t border-sky-200">
          <table class="w-full border-collapse text-sm">
            <thead>
              <tr class="bg-sky-50/70 text-sky-950 border-b border-sky-200 text-xs font-bold uppercase tracking-wider">
                <th class="border-r border-sky-200 px-3 py-2.5 text-center align-middle w-20">Điểm</th>
                <th class="border-r border-sky-200 px-4 py-2.5 text-left align-middle w-[45%]">Tính liên quan</th>
                <th class="px-4 py-2.5 text-left align-middle">Tính rõ ràng</th>
              </tr>
            </thead>
            <tbody class="divide-y divide-sky-100">
              ${SCORE_RUBRIC.map(r => `
                <tr class="hover:bg-sky-50/40">
                  <td class="border-r border-sky-200 px-3 py-2 text-center align-middle font-bold text-sky-950">${r.score}</td>
                  <td class="border-r border-sky-200 px-4 py-2 text-left align-middle text-slate-800 font-medium">${escapeHtml(r.relevance)}</td>
                  <td class="px-4 py-2 text-left align-middle text-slate-800 font-medium">${escapeHtml(r.clarity)}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
          <div class="px-4 py-2 bg-sky-50/40 border-t border-sky-100 text-xs text-slate-600">
            Điểm <strong>1–3</strong> (ở Mức độ rõ ràng hoặc Mức độ liên quan) bắt buộc điền góp ý chỉnh sửa; điểm <strong>4</strong> cho cả hai tiêu chí không cần góp ý.
          </div>
        </div>
      ` : ''}
    </div>
  `;
}

function renderStackedVersionsHtml(list, labelPrefix) {
  const safeList = Array.isArray(list) && list.length >= 2 ? list : [list && list[0] ? list[0] : '', list && list[1] ? list[1] : ''];
  return `
    <div class="divide-y divide-sky-100">
      ${safeList.map((txt, idx) => `
        <div class="${idx === 0 ? 'pb-1.5' : 'pt-1.5'}${idx > 0 && idx < safeList.length - 1 ? ' pb-1.5' : ''}">
          <div class="text-[10px] font-bold uppercase tracking-wide text-sky-700 mb-0.5">${escapeHtml(labelPrefix)} ${idx + 1}</div>
          <div class="text-xs sm:text-sm leading-relaxed text-sky-950 whitespace-pre-wrap">${txt ? escapeHtml(txt) : '<span class="text-slate-400">—</span>'}</div>
        </div>
      `).join('')}
    </div>
  `;
}

function renderFixedScoreAndCommentCells(itemId, stt, entry, needsComment) {
  const safeId = itemIdSafe(itemId);
  const clScore = Number(entry.clarityScore || 0);
  const relScore = Number(entry.relevanceScore || 0);
  const clRubric = getRubricItem(clScore);
  const relRubric = getRubricItem(relScore);

  return `
    <td class="border-r border-sky-200 px-2 py-2 text-center align-middle w-[220px] bg-white">
      <div class="space-y-2">
        <div>
          <div class="text-[10px] font-bold uppercase tracking-wide text-sky-800 mb-1">Mức độ rõ ràng</div>
          <div class="flex items-center justify-center gap-1">
            ${SCORE_RUBRIC.map(r => {
              const isActive = clScore === r.score;
              return `
                <button
                  id="score-btn-${safeId}-clarity-${r.score}"
                  type="button"
                  title="Rõ ràng ${r.score} - ${escapeAttr(r.clarity)}"
                  aria-label="Mục ${stt} - Mức độ rõ ràng điểm ${r.score} (${escapeAttr(r.clarity)})"
                  aria-pressed="${isActive ? 'true' : 'false'}"
                  onclick="selectScore('${escapeAttr(itemId)}', 'clarity', ${r.score})"
                  class="w-7 h-7 rounded-lg border text-xs font-bold transition flex items-center justify-center ${
                    isActive ? r.activeClass : r.idleClass
                  }"
                >
                  ${r.score}
                </button>
              `;
            }).join('')}
          </div>
          <div>
            <span id="score-level-label-${safeId}-clarity" class="${
              clRubric
                ? `inline-block mt-1 px-1.5 py-0.5 text-[10px] font-semibold rounded border leading-tight ${clRubric.badgeClass}`
                : 'hidden'
            }">
              ${clRubric ? escapeHtml(clRubric.clarity) : ''}
            </span>
          </div>
        </div>

        <div class="pt-2 border-t border-sky-100">
          <div class="text-[10px] font-bold uppercase tracking-wide text-sky-800 mb-1">Mức độ liên quan</div>
          <div class="flex items-center justify-center gap-1">
            ${SCORE_RUBRIC.map(r => {
              const isActive = relScore === r.score;
              return `
                <button
                  id="score-btn-${safeId}-relevance-${r.score}"
                  type="button"
                  title="Liên quan ${r.score} - ${escapeAttr(r.relevance)}"
                  aria-label="Mục ${stt} - Mức độ liên quan điểm ${r.score} (${escapeAttr(r.relevance)})"
                  aria-pressed="${isActive ? 'true' : 'false'}"
                  onclick="selectScore('${escapeAttr(itemId)}', 'relevance', ${r.score})"
                  class="w-7 h-7 rounded-lg border text-xs font-bold transition flex items-center justify-center ${
                    isActive ? r.activeClass : r.idleClass
                  }"
                >
                  ${r.score}
                </button>
              `;
            }).join('')}
          </div>
          <div>
            <span id="score-level-label-${safeId}-relevance" class="${
              relRubric
                ? `inline-block mt-1 px-1.5 py-0.5 text-[10px] font-semibold rounded border leading-tight ${relRubric.badgeClass}`
                : 'hidden'
            }">
              ${relRubric ? escapeHtml(relRubric.relevance) : ''}
            </span>
          </div>
        </div>
      </div>
    </td>

    <td
      id="comment-cell-${safeId}"
      onclick="focusCellTextarea(this)"
      class="px-2.5 py-2 text-left align-middle w-[240px] cursor-text transition focus-within:ring-2 focus-within:ring-inset focus-within:ring-sky-400 ${
        needsComment ? 'bg-rose-50/70 ring-2 ring-inset ring-rose-300' : 'bg-white'
      }"
    >
      <div id="comment-required-notice-${safeId}" class="${needsComment ? '' : 'hidden'} mb-1 text-xs font-semibold text-rose-600">
        * Bắt buộc góp ý
      </div>
      <textarea
        id="comment-input-${safeId}"
        rows="1"
        aria-label="Góp ý chỉnh sửa mục ${stt}"
        data-bind-eval="${escapeAttr(itemId)}"
        oninput="updateComment('${escapeAttr(itemId)}', this.value); autoResizeTextarea(this)"
        onblur="flushAutoSaveEvaluations()"
        class="block w-full bg-transparent text-left text-xs sm:text-sm leading-relaxed text-slate-700 outline-none resize-none overflow-hidden"
      >${escapeHtml(entry.comment || '')}</textarea>
    </td>
  `;
}

function renderExpertPage() {
  const main = document.getElementById('app-content');
  if (!main || !state.currentUser) return;

  const isCustom = state.activeSection === 'custom';
  const backpaqProg = calcProgress();
  const customProg = calcCustomProgress();
  const prog = isCustom ? customProg : backpaqProg;

  const synMeta = getCurrentSynthesisVersionMeta();
  const customMeta = getCurrentCustomVersionMeta();
  const customTitle = (customMeta && customMeta.title)
    || (state.customEvaluation && state.customEvaluation.title)
    || 'Đánh giá tùy chọn';

  const isPublished = isCustom ? hasPublishedCustomEvaluation() : hasPublishedForwardSynthesis();
  const hasSubmittedCurrent = isCustom
    ? (customMeta ? state.myCustomEvaluations.some(doesMyCustomSubmissionMatchCurrentVersion) : state.myCustomEvaluations.length > 0)
    : (synMeta ? state.mySubmittedEvaluations.some(doesMySubmissionMatchCurrentVersion) : state.mySubmittedEvaluations.length > 0);
  const isAllDone = isPublished && prog.total > 0 && prog.completed >= prog.total;

  const publishedTime = isCustom
    ? (customMeta && customMeta.publishedAt ? formatSavedTime(customMeta.publishedAt) : '')
    : (isPublished && state.forwardSynthesis && state.forwardSynthesis.publishedAt
      ? formatSavedTime(state.forwardSynthesis.publishedAt)
      : '');
  const versionBadgeText = isCustom
    ? (customMeta && customMeta.versionNumber ? `Phiên bản #${customMeta.versionNumber}` : '')
    : (synMeta && synMeta.versionNumber ? `Phiên bản #${synMeta.versionNumber}` : '');

  let tableSectionHtml = '';

  if (!isCustom) {
    const orderedIds = getOrderedItemIds();
    const filteredIds = getFilteredItemIds();
    const cachedFwdSubs = getLatestSubmissionsByTranslator(state.forwardSubmissions);
    const cachedBckSubs = getLatestSubmissionsByTranslator(state.backSubmissions);

    const rowsHtml = filteredIds.map(id => {
      const safeId = itemIdSafe(id);
      const stt = orderedIds.indexOf(id) + 1;
      const texts = getRowTexts(id, cachedFwdSubs, cachedBckSubs);
      const entry = getEvalEntry(id);
      const status = getItemEvalStatus(id);
      const needsComment = entryNeedsComment(entry);
      const numColorClass = status === 'complete' ? 'text-emerald-700' : (needsComment ? 'text-rose-600' : 'text-slate-500');

      return `
        <tr id="eval-row-${safeId}" class="border-b border-sky-200 hover:bg-sky-50/30 transition">
          <td class="border-r border-sky-200 px-1.5 py-2.5 text-center align-middle w-12 bg-sky-50/40 select-none">
            <span id="row-num-${safeId}" class="text-xs font-bold ${numColorClass}">${stt}</span>
          </td>
          <td class="border-r border-sky-200 px-3 py-2.5 text-left align-middle w-[14%] bg-sky-50/20 text-xs sm:text-sm leading-relaxed text-sky-950 whitespace-pre-wrap">${texts.english ? escapeHtml(texts.english) : '<span class="text-slate-400">—</span>'}</td>
          <td class="border-r border-sky-200 px-2.5 py-2 text-left align-middle w-[17%] bg-white">
            ${renderStackedVersionsHtml(texts.forwardList, 'Bản dịch xuôi')}
          </td>
          <td class="border-r border-sky-200 px-2.5 py-2 text-left align-middle w-[17%] bg-white">
            ${renderStackedVersionsHtml(texts.backList, 'Bản dịch ngược')}
          </td>
          <td class="border-r border-sky-200 px-3 py-2.5 text-left align-middle w-[15%] bg-sky-50/20 text-xs sm:text-sm leading-relaxed text-sky-950 font-medium whitespace-pre-wrap">${texts.vietnamese ? escapeHtml(texts.vietnamese) : '<span class="text-slate-400">—</span>'}</td>
          ${renderFixedScoreAndCommentCells(id, stt, entry, needsComment)}
        </tr>
      `;
    }).join('');

    tableSectionHtml = filteredIds.length === 0 ? `
      <div class="bg-white rounded-2xl p-8 text-center text-base text-slate-500 border border-sky-200 shadow-sm">
        Không có mục nào khớp với bộ lọc hiện tại.
      </div>
    ` : `
      <div class="bg-white rounded-2xl border border-sky-200 shadow-sm overflow-hidden">
        <div class="overflow-x-auto">
          <table class="w-full border-collapse table-fixed min-w-[1180px]">
            <thead>
              <tr class="bg-sky-100/80 text-sky-950 border-b border-sky-200 text-[11px] sm:text-xs uppercase tracking-wider font-bold">
                <th class="border-r border-sky-200 px-1.5 py-3 text-center align-middle w-12">STT</th>
                <th class="border-r border-sky-200 px-3 py-3 text-left align-middle w-[14%]">BẢN GỐC</th>
                <th class="border-r border-sky-200 px-2.5 py-3 text-left align-middle w-[17%] leading-snug">BẢN DỊCH XUÔI 1<br />BẢN DỊCH XUÔI 2</th>
                <th class="border-r border-sky-200 px-2.5 py-3 text-left align-middle w-[17%] leading-snug">BẢN DỊCH NGƯỢC 1<br />BẢN DỊCH NGƯỢC 2</th>
                <th class="border-r border-sky-200 px-3 py-3 text-left align-middle w-[15%]">BẢN DỊCH XUÔI TỔNG HỢP</th>
                <th class="border-r border-sky-200 px-2 py-3 text-center align-middle w-[220px] leading-snug">MỨC ĐỘ RÕ RÀNG<br />MỨC ĐỘ LIÊN QUAN</th>
                <th class="px-2.5 py-3 text-left align-middle w-[240px]">GÓP Ý CHỈNH SỬA</th>
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
            </tbody>
          </table>
        </div>
      </div>
    `;
  } else {
    // PHẦN ĐÁNH GIÁ TÙY CHỌN (Các cột động từ Điều phối viên + 2 cột cố định)
    if (!customMeta) {
      tableSectionHtml = `
        <div class="bg-white rounded-2xl p-8 text-center text-sm text-slate-500 border border-sky-200 shadow-sm">
          Chưa có dữ liệu bảng đánh giá tùy chọn nào được đồng bộ từ Điều phối viên.
        </div>
      `;
    } else {
      const filteredRows = getFilteredCustomRows();
      const minTableWidth = Math.max(820, 520 + customMeta.columns.length * 220);

      const customRowsHtml = filteredRows.map(row => {
        const safeId = itemIdSafe(row.id);
        const stt = customMeta.rows.findIndex(r => r.id === row.id) + 1;
        const entry = getCustomEvalEntry(row.id);
        const status = getCustomRowEvalStatus(row.id);
        const needsComment = entryNeedsComment(entry);
        const numColorClass = status === 'complete' ? 'text-emerald-700' : (needsComment ? 'text-rose-600' : 'text-slate-500');

        const dynamicCellsHtml = customMeta.columns.map(col => {
          const val = String((row.cells && row.cells[col.id]) || '').trim();
          return `
            <td class="border-r border-sky-200 px-3 py-2.5 text-left align-middle bg-sky-50/15 text-xs sm:text-sm leading-relaxed text-sky-950 whitespace-pre-wrap">
              ${val ? escapeHtml(val) : '<span class="text-slate-400">—</span>'}
            </td>
          `;
        }).join('');

        return `
          <tr id="eval-row-${safeId}" class="border-b border-sky-200 hover:bg-sky-50/30 transition">
            <td class="border-r border-sky-200 px-1.5 py-2.5 text-center align-middle w-12 bg-sky-50/40 select-none">
              <span id="row-num-${safeId}" class="text-xs font-bold ${numColorClass}">${stt}</span>
            </td>
            ${dynamicCellsHtml}
            ${renderFixedScoreAndCommentCells(row.id, stt, entry, needsComment)}
          </tr>
        `;
      }).join('');

      tableSectionHtml = filteredRows.length === 0 ? `
        <div class="bg-white rounded-2xl p-8 text-center text-base text-slate-500 border border-sky-200 shadow-sm">
          Không có mục nào khớp với bộ lọc hiện tại.
        </div>
      ` : `
        <div class="bg-white rounded-2xl border border-sky-200 shadow-sm overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full border-collapse" style="min-width: ${minTableWidth}px;">
              <thead>
                <tr class="bg-sky-100/80 text-sky-950 border-b border-sky-200 text-[11px] sm:text-xs uppercase tracking-wider font-bold">
                  <th class="border-r border-sky-200 px-1.5 py-3 text-center align-middle w-12">STT</th>
                  ${customMeta.columns.map(col => `
                    <th class="border-r border-sky-200 px-3 py-3 text-left align-middle">${escapeHtml(col.label || 'CỘT')}</th>
                  `).join('')}
                  <th class="border-r border-sky-200 px-2 py-3 text-center align-middle w-[220px] leading-snug">MỨC ĐỘ RÕ RÀNG<br />MỨC ĐỘ LIÊN QUAN</th>
                  <th class="px-2.5 py-3 text-left align-middle w-[240px]">GÓP Ý CHỈNH SỬA</th>
                </tr>
              </thead>
              <tbody>
                ${customRowsHtml}
              </tbody>
            </table>
          </div>
        </div>
      `;
    }
  }

  main.innerHTML = `
    <div class="space-y-4">
      <!-- Thanh công cụ chính đồng bộ vị trí và kiểu dáng với Dịch xuôi & Điều phối viên -->
      <div class="bg-white rounded-2xl px-5 py-3.5 border border-sky-200 shadow-sm flex flex-wrap items-center justify-between gap-3">
        <div class="flex items-center gap-2.5 flex-wrap">
          <h2 class="text-lg font-bold text-sky-950">Hội đồng chuyên gia</h2>
          <span id="section-progress-badge" class="px-2.5 py-0.5 text-sm font-bold rounded-full bg-sky-100 text-sky-800 border border-sky-200">
            ${prog.completed}/${prog.total} (${prog.percent}%)
          </span>
          <span id="auto-save-status" class="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-xl bg-emerald-50 text-emerald-700 border border-emerald-200">
            <span class="w-2 h-2 rounded-full bg-emerald-500"></span>
            <span>Đã tự động lưu</span>
          </span>
          ${renderSubmissionBadge()}
        </div>

        <div class="flex items-center gap-2 flex-wrap">
          ${!isCustom ? `
            <button type="button" onclick="openOriginalPreviewModal()" class="px-3.5 py-2 text-sm font-semibold rounded-xl border border-sky-200 bg-sky-50 hover:bg-sky-100 text-sky-900 shadow-sm transition">
              Xem bản gốc
            </button>
          ` : ''}
          <button type="button" onclick="openSubmittedModal()" class="px-3.5 py-2 text-sm font-semibold rounded-xl border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 shadow-sm transition">
            Xem bản đã gửi
          </button>
          <button
            id="btn-submit-evaluation"
            type="button"
            onclick="confirmSubmitEvaluation()"
            title="${isAllDone ? 'Gửi kết quả đánh giá cho Điều phối viên' : `Cần chấm đủ ${prog.total} mục và điền đủ góp ý cho các mục 1–3 điểm trước khi gửi`}"
            class="px-4 py-2 text-sm font-bold rounded-xl shadow-sm transition ${
              isAllDone ? 'bg-emerald-600 hover:bg-emerald-700 text-white' : 'bg-slate-200 hover:bg-slate-300 text-slate-600'
            }"
          >
            ${hasSubmittedCurrent ? 'Gửi đánh giá mới' : 'Gửi đánh giá'}
          </button>
        </div>
      </div>

      <!-- Chuyển đổi giữa Bảng Back-PAQ-10 và Phần đánh giá tùy chọn -->
      <div class="bg-white rounded-2xl p-2 border border-sky-200 shadow-sm flex flex-wrap items-center gap-2">
        <button
          type="button"
          onclick="setActiveSection('backpaq')"
          class="px-4 py-2 text-sm font-bold rounded-xl border transition flex items-center gap-2 ${
            !isCustom
              ? 'bg-sky-500 text-white border-sky-600 shadow-sm'
              : 'bg-white text-sky-900 border-sky-200 hover:bg-sky-50'
          }"
        >
          <span>Bảng Back-PAQ-10</span>
          <span id="tab-badge-backpaq" class="px-2 py-0.5 text-xs rounded-full ${
            !isCustom ? 'bg-white/20 text-white' : 'bg-sky-100 text-sky-800'
          }">${backpaqProg.completed}/${backpaqProg.total}</span>
        </button>

        <button
          type="button"
          onclick="setActiveSection('custom')"
          class="px-4 py-2 text-sm font-bold rounded-xl border transition flex items-center gap-2 ${
            isCustom
              ? 'bg-sky-500 text-white border-sky-600 shadow-sm'
              : 'bg-white text-sky-900 border-sky-200 hover:bg-sky-50'
          }"
        >
          <span>${escapeHtml(customTitle)}</span>
          <span id="tab-badge-custom" class="px-2 py-0.5 text-xs rounded-full ${
            isCustom ? 'bg-white/20 text-white' : 'bg-sky-100 text-sky-800'
          }">${customProg.completed}/${customProg.total}</span>
        </button>
      </div>

      <!-- Bảng hướng dẫn thang điểm 1–4 -->
      ${renderRubricGuideCard()}

      ${!isPublished ? `
        <div class="bg-amber-50 border border-amber-200 rounded-2xl px-4 py-3 text-sm text-amber-900">
          ${isCustom
            ? 'Điều phối viên chưa đồng bộ <strong>Bảng đánh giá tùy chọn</strong> sang trang Chuyên gia. Nội dung sẽ tự động hiển thị sau khi Điều phối viên nhập liệu và bấm <strong>Đồng bộ</strong>.'
            : 'Điều phối viên chưa đồng bộ <strong>Bản dịch xuôi tổng hợp</strong> sang trang Chuyên gia. Nội dung cột <strong>BẢN DỊCH XUÔI TỔNG HỢP</strong> sẽ tự động hiển thị sau khi Điều phối viên hoàn tất và bấm <strong>Đồng bộ</strong>.'}
        </div>
      ` : ''}

      <!-- Thanh bộ lọc đồng bộ -->
      <div class="flex flex-wrap items-center justify-between gap-2.5">
        <div class="flex flex-wrap items-center gap-2">
          <button type="button" onclick="setFilterMode('ALL')" class="px-3.5 py-1.5 text-sm font-semibold rounded-xl border transition ${
            state.filterMode === 'ALL'
              ? 'bg-sky-500 text-white border-sky-600 shadow-sm'
              : 'bg-white border-sky-200 text-sky-900 hover:bg-sky-50'
          }">
            Tất cả (<span id="filter-count-all">${prog.total}</span>)
          </button>
          <button type="button" onclick="setFilterMode('UNFINISHED')" class="px-3.5 py-1.5 text-sm font-semibold rounded-xl border transition ${
            state.filterMode === 'UNFINISHED'
              ? 'bg-sky-500 text-white border-sky-600 shadow-sm'
              : 'bg-white border-sky-200 text-sky-900 hover:bg-sky-50'
          }">
            Chưa hoàn thành (<span id="filter-count-unfinished">${prog.unfinished}</span>)
          </button>
          <button type="button" onclick="setFilterMode('NEEDS_COMMENT')" class="px-3.5 py-1.5 text-sm font-semibold rounded-xl border transition ${
            state.filterMode === 'NEEDS_COMMENT'
              ? 'bg-sky-500 text-white border-sky-600 shadow-sm'
              : 'bg-white border-sky-200 text-sky-900 hover:bg-sky-50'
          }">
            Thiếu góp ý (<span id="filter-count-needs-comment">${prog.needsComment}</span>)
          </button>
        </div>

        ${publishedTime ? `<span class="text-xs text-slate-600">${versionBadgeText ? `<strong class="text-sky-900">${escapeHtml(versionBadgeText)}</strong> • ` : ''}Cập nhật lúc <strong class="text-sky-900">${publishedTime}</strong></span>` : ''}
      </div>

      ${tableSectionHtml}
    </div>
  `;

  requestAnimationFrame(() => {
    document.querySelectorAll('#app-content textarea[data-bind-eval]').forEach(autoResizeTextarea);
  });
}

function itemIdSafe(id) {
  return String(id || '').replace(/[^a-zA-Z0-9_-]/g, '_');
}

// ============================================================================
// 10. HỘP THOẠI DÙNG CHUNG, XEM BẢN GỐC, LỊCH SỬ ĐÁNH GIÁ & XUẤT EXCEL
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

function switchSubmittedModalSection(sectionKey) {
  state.submittedModalSection = sectionKey === 'custom' ? 'custom' : 'backpaq';
  renderSubmittedModalContent();
}

function renderSubmittedModalContent() {
  const titleEl = document.getElementById('submitted-preview-modal-title');
  const bodyEl = document.getElementById('submitted-preview-modal-body');
  if (!bodyEl) return;
  if (titleEl) titleEl.textContent = 'Lịch sử đánh giá đã gửi của tôi';

  const isCustomTab = state.submittedModalSection === 'custom';
  const customTitle = (state.customEvaluation && (state.customEvaluation.publishedTitle || state.customEvaluation.title)) || 'Đánh giá tùy chọn';

  const switcherHtml = `
    <div class="flex flex-wrap items-center gap-2 mb-4">
      <button type="button" onclick="switchSubmittedModalSection('backpaq')" class="px-3.5 py-1.5 text-xs font-bold rounded-xl border transition ${
        !isCustomTab ? 'bg-sky-500 text-white border-sky-600 shadow-sm' : 'bg-white text-sky-900 border-sky-200 hover:bg-sky-50'
      }">
        Bảng Back-PAQ-10 (${state.mySubmittedEvaluations.length})
      </button>
      <button type="button" onclick="switchSubmittedModalSection('custom')" class="px-3.5 py-1.5 text-xs font-bold rounded-xl border transition ${
        isCustomTab ? 'bg-sky-500 text-white border-sky-600 shadow-sm' : 'bg-white text-sky-900 border-sky-200 hover:bg-sky-50'
      }">
        ${escapeHtml(customTitle)} (${state.myCustomEvaluations.length})
      </button>
    </div>
  `;

  if (isCustomTab) {
    const list = state.myCustomEvaluations;
    if (!list || list.length === 0) {
      bodyEl.innerHTML = switcherHtml + `
        <div class="bg-white p-8 rounded-xl border border-sky-200 text-center space-y-2 max-w-2xl mx-auto">
          <p class="text-sm text-amber-700">Bạn chưa gửi phiếu đánh giá nào cho phần tùy chọn.</p>
        </div>
      `;
      return;
    }

    const totalVersions = list.length;
    bodyEl.innerHTML = switcherHtml + `
      <div class="space-y-4">
        <div class="text-xs font-semibold text-sky-800">
          Tổng cộng ${totalVersions} bản đã gửi (sắp xếp từ mới tới cũ)
        </div>
        ${list.map((sub, vIdx) => {
          const versionNum = totalVersions - vIdx;
          const isLatest = vIdx === 0;
          const displayTime = formatSavedTime(sub.serverTimestamp || sub.submittedAt) || '—';
          const senderName = formatFullNameWithDegree(sub.submittedBy || '', sub.submittedByDegree || (state.currentUser && state.currentUser.degree) || '') || sub.submittedByEmail || 'Thành viên Hội đồng';
          const cols = Array.isArray(sub.customColumns) ? sub.customColumns : [];
          const rowIds = Array.isArray(sub.customRowIds)
            ? sub.customRowIds
            : Object.keys(sub.snapshot || {}).sort((a, b) => ((sub.snapshot[a] && sub.snapshot[a].order) ?? 0) - ((sub.snapshot[b] && sub.snapshot[b].order) ?? 0));

          const rowsHtml = rowIds.map((rid, idx) => {
            const snapItem = (sub.snapshot && sub.snapshot[rid]) || {};
            const clRb = getRubricItem(snapItem.clarityScore);
            const relRb = getRubricItem(snapItem.relevanceScore);
            return `
              <tr class="border-b border-sky-200 hover:bg-sky-50/40">
                <td class="border-r border-sky-200 py-2 px-2 font-bold text-sky-900 text-center align-middle w-12 bg-sky-50/30">${idx + 1}</td>
                ${cols.map(col => {
                  const cellVal = snapItem.cells && snapItem.cells[col.id] ? snapItem.cells[col.id] : '';
                  return `<td class="border-r border-sky-200 py-2 px-2.5 text-slate-800 text-left align-middle whitespace-pre-wrap">${cellVal ? escapeHtml(cellVal) : '<span class="text-slate-400">—</span>'}</td>`;
                }).join('')}
                <td class="border-r border-sky-200 py-2 px-2.5 text-left align-middle">
                  <div class="space-y-1">
                    <div>
                      <div class="text-[10px] font-bold uppercase text-sky-800">Rõ ràng</div>
                      ${clRb ? `<span class="inline-block px-2 py-0.5 rounded border text-[11px] font-bold ${clRb.badgeClass}">${clRb.score} — ${escapeHtml(clRb.clarity)}</span>` : '<span class="text-slate-400">—</span>'}
                    </div>
                    <div class="pt-1 border-t border-sky-100">
                      <div class="text-[10px] font-bold uppercase text-sky-800">Liên quan</div>
                      ${relRb ? `<span class="inline-block px-2 py-0.5 rounded border text-[11px] font-bold ${relRb.badgeClass}">${relRb.score} — ${escapeHtml(relRb.relevance)}</span>` : '<span class="text-slate-400">—</span>'}
                    </div>
                  </div>
                </td>
                <td class="py-2 px-2.5 text-slate-700 text-left align-middle whitespace-pre-wrap">${snapItem.comment ? escapeHtml(snapItem.comment) : '<span class="text-slate-400">—</span>'}</td>
              </tr>
            `;
          }).join('');

          return `
            <details ${isLatest ? 'open' : ''} class="bg-white rounded-2xl border ${isLatest ? 'border-sky-300' : 'border-sky-200'} shadow-sm overflow-hidden">
              <summary class="cursor-pointer list-none px-5 py-3.5 bg-sky-100/70 hover:bg-sky-100 flex flex-wrap items-center justify-between gap-2 transition">
                <div class="flex flex-wrap items-center gap-2">
                  <span class="px-2.5 py-0.5 rounded-lg text-xs font-bold ${isLatest ? 'bg-sky-500 text-white' : 'bg-white text-sky-900 border border-sky-200'}">
                    Bản #${versionNum}${isLatest ? ' • Mới nhất' : ''}
                  </span>
                  ${sub.customVersionNumber ? `<span class="px-2 py-0.5 rounded-md text-xs font-semibold bg-white text-sky-800 border border-sky-200">Phiên bản #${sub.customVersionNumber}</span>` : ''}
                  <span class="text-sm font-bold text-sky-950">${escapeHtml(senderName)}</span>
                  <span class="text-xs text-slate-600">• Lúc: <strong class="text-sky-900">${displayTime}</strong></span>
                </div>
                <div class="flex items-center gap-2 flex-wrap">
                  ${typeof sub.averageClarityScore === 'number' && typeof sub.averageRelevanceScore === 'number'
                    ? `<span class="px-2.5 py-0.5 text-xs font-bold rounded-full bg-sky-100 text-sky-900 border border-sky-200">Rõ ràng: ${sub.averageClarityScore.toFixed(2)}/4 • Liên quan: ${sub.averageRelevanceScore.toFixed(2)}/4</span>`
                    : ''}
                  <button type="button" onclick="event.preventDefault(); event.stopPropagation(); downloadSubmittedEvaluationExcel('${escapeAttr(sub.id)}')" class="px-2.5 py-1 text-xs font-semibold rounded-lg border border-sky-300 bg-white hover:bg-sky-50 text-sky-900 transition">
                    Tải Excel
                  </button>
                </div>
              </summary>
              <div class="overflow-x-auto border-t border-sky-200">
                <table class="w-full border-collapse text-xs sm:text-sm min-w-[780px]">
                  <thead>
                    <tr class="bg-sky-100/80 text-sky-950 border-b border-sky-200 text-[11px] uppercase tracking-wider font-bold">
                      <th class="border-r border-sky-200 py-2.5 px-2 text-center w-12">STT</th>
                      ${cols.map(col => `<th class="border-r border-sky-200 py-2.5 px-2.5 text-left">${escapeHtml(col.label || 'CỘT')}</th>`).join('')}
                      <th class="border-r border-sky-200 py-2.5 px-2.5 text-center w-48">MỨC ĐỘ RÕ RÀNG<br />MỨC ĐỘ LIÊN QUAN</th>
                      <th class="py-2.5 px-2.5 text-left w-56">GÓP Ý CHỈNH SỬA</th>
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
    return;
  }

  const list = state.mySubmittedEvaluations;
  if (!list || list.length === 0) {
    bodyEl.innerHTML = switcherHtml + `
      <div class="bg-white p-8 rounded-xl border border-sky-200 text-center space-y-2 max-w-2xl mx-auto">
        <p class="text-sm text-amber-700">Bạn chưa gửi bản đánh giá nào cho bảng Back-PAQ-10.</p>
      </div>
    `;
    return;
  }

  const orderedIds = getOrderedItemIds();
  const totalVersions = list.length;

  bodyEl.innerHTML = switcherHtml + `
    <div class="space-y-4">
      <div class="text-xs font-semibold text-sky-800">
        Tổng cộng ${totalVersions} bản đã gửi (sắp xếp từ mới tới cũ)
      </div>
      ${list.map((sub, vIdx) => {
        const versionNum = totalVersions - vIdx;
        const isLatest = vIdx === 0;
        const displayTime = formatSavedTime(sub.serverTimestamp || sub.submittedAt) || '—';
        const senderName = formatFullNameWithDegree(sub.submittedBy || '', sub.submittedByDegree || (state.currentUser && state.currentUser.degree) || '') || sub.submittedByEmail || 'Thành viên Hội đồng';

        const rowsHtml = orderedIds.map((id, idx) => {
          const snapItem = (sub.snapshot && sub.snapshot[id]) || {};
          const clScore = Number(snapItem.clarityScore || 0);
          const relScore = Number(snapItem.relevanceScore || 0);
          const clRb = getRubricItem(clScore);
          const relRb = getRubricItem(relScore);
          const legacyScore = Number(snapItem.score || 0);
          const legacyRb = getRubricItem(legacyScore);
          const fwdList = Array.isArray(snapItem.forwardList)
            ? snapItem.forwardList
            : [snapItem.forward1 || '', snapItem.forward2 || ''];
          const bckList = Array.isArray(snapItem.backList)
            ? snapItem.backList
            : [snapItem.back1 || '', snapItem.back2 || ''];

          let scoreCellHtml = '<span class="text-slate-400">—</span>';
          if (clRb || relRb) {
            scoreCellHtml = `
              <div class="space-y-1.5 text-left">
                <div>
                  <div class="text-[10px] font-bold uppercase text-sky-800">Rõ ràng</div>
                  ${clRb ? `<span class="inline-block px-2 py-0.5 rounded border text-[11px] font-bold ${clRb.badgeClass}">${clRb.score} — ${escapeHtml(clRb.clarity)}</span>` : '<span class="text-slate-400">—</span>'}
                </div>
                <div class="pt-1 border-t border-sky-100">
                  <div class="text-[10px] font-bold uppercase text-sky-800">Liên quan</div>
                  ${relRb ? `<span class="inline-block px-2 py-0.5 rounded border text-[11px] font-bold ${relRb.badgeClass}">${relRb.score} — ${escapeHtml(relRb.relevance)}</span>` : '<span class="text-slate-400">—</span>'}
                </div>
              </div>
            `;
          } else if (legacyRb) {
            scoreCellHtml = `<span class="inline-block px-2.5 py-1 rounded-lg border text-xs font-bold ${legacyRb.badgeClass}">${legacyRb.score} — ${escapeHtml(snapItem.level || legacyRb.relevance)}</span>`;
          }

          return `
            <tr class="border-b border-sky-200 hover:bg-sky-50/40">
              <td class="border-r border-sky-200 py-2 px-2 font-bold text-sky-900 text-center align-middle w-12 bg-sky-50/30">${idx + 1}</td>
              <td class="border-r border-sky-200 py-2 px-2.5 text-slate-700 text-left align-middle whitespace-pre-wrap">${snapItem.english ? escapeHtml(snapItem.english) : '<span class="text-slate-400">—</span>'}</td>
              <td class="border-r border-sky-200 py-2 px-2.5 text-left align-middle">${renderStackedVersionsHtml(fwdList, 'Bản dịch xuôi')}</td>
              <td class="border-r border-sky-200 py-2 px-2.5 text-left align-middle">${renderStackedVersionsHtml(bckList, 'Bản dịch ngược')}</td>
              <td class="border-r border-sky-200 py-2 px-2.5 text-sky-950 font-medium text-left align-middle whitespace-pre-wrap">${snapItem.vietnamese ? escapeHtml(snapItem.vietnamese) : '<span class="text-slate-400">—</span>'}</td>
              <td class="border-r border-sky-200 py-2 px-2.5 text-center align-middle">${scoreCellHtml}</td>
              <td class="py-2 px-2.5 text-slate-700 text-left align-middle whitespace-pre-wrap">${snapItem.comment ? escapeHtml(snapItem.comment) : '<span class="text-slate-400">—</span>'}</td>
            </tr>
          `;
        }).join('');

        return `
          <details ${isLatest ? 'open' : ''} class="bg-white rounded-2xl border ${isLatest ? 'border-sky-300' : 'border-sky-200'} shadow-sm overflow-hidden">
            <summary class="cursor-pointer list-none px-5 py-3.5 bg-sky-100/70 hover:bg-sky-100 flex flex-wrap items-center justify-between gap-2 transition">
              <div class="flex flex-wrap items-center gap-2">
                <span class="px-2.5 py-0.5 rounded-lg text-xs font-bold ${isLatest ? 'bg-sky-500 text-white' : 'bg-white text-sky-900 border border-sky-200'}">
                  Bản #${versionNum}${isLatest ? ' • Mới nhất' : ''}
                </span>
                ${sub.synthesisVersionNumber ? `<span class="px-2 py-0.5 rounded-md text-xs font-semibold bg-white text-sky-800 border border-sky-200">Đánh giá Phiên bản #${sub.synthesisVersionNumber}</span>` : ''}
                <span class="text-sm font-bold text-sky-950">${escapeHtml(senderName)}</span>
                <span class="text-xs text-slate-600">• Lúc: <strong class="text-sky-900">${displayTime}</strong></span>
              </div>
              <div class="flex items-center gap-2 flex-wrap">
                ${typeof sub.averageClarityScore === 'number' && typeof sub.averageRelevanceScore === 'number'
                  ? `<span class="px-2.5 py-0.5 text-xs font-bold rounded-full bg-sky-100 text-sky-900 border border-sky-200">Rõ ràng: ${sub.averageClarityScore.toFixed(2)}/4 • Liên quan: ${sub.averageRelevanceScore.toFixed(2)}/4</span>`
                  : (typeof sub.averageScore === 'number' ? `<span class="px-2.5 py-0.5 text-xs font-bold rounded-full bg-sky-100 text-sky-900 border border-sky-200">TB: ${sub.averageScore.toFixed(2)}/4</span>` : '')}
                <button type="button" onclick="event.preventDefault(); event.stopPropagation(); downloadSubmittedEvaluationExcel('${escapeAttr(sub.id)}')" class="px-2.5 py-1 text-xs font-semibold rounded-lg border border-sky-300 bg-white hover:bg-sky-50 text-sky-900 transition">
                  Tải Excel
                </button>
              </div>
            </summary>
            <div class="overflow-x-auto border-t border-sky-200">
              <table class="w-full border-collapse text-xs sm:text-sm min-w-[1080px]">
                <thead>
                  <tr class="bg-sky-100/80 text-sky-950 border-b border-sky-200 text-[11px] uppercase tracking-wider font-bold">
                    <th class="border-r border-sky-200 py-2.5 px-2 text-center align-middle w-12">STT</th>
                    <th class="border-r border-sky-200 py-2.5 px-2.5 text-left align-middle w-[14%]">BẢN GỐC</th>
                    <th class="border-r border-sky-200 py-2.5 px-2.5 text-left align-middle w-[17%]">BẢN DỊCH XUÔI 1<br />BẢN DỊCH XUÔI 2</th>
                    <th class="border-r border-sky-200 py-2.5 px-2.5 text-left align-middle w-[17%]">BẢN DỊCH NGƯỢC 1<br />BẢN DỊCH NGƯỢC 2</th>
                    <th class="border-r border-sky-200 py-2.5 px-2.5 text-left align-middle w-[15%]">BẢN DỊCH XUÔI TỔNG HỢP</th>
                    <th class="border-r border-sky-200 py-2.5 px-2.5 text-center align-middle w-[17%]">MỨC ĐỘ RÕ RÀNG<br />MỨC ĐỘ LIÊN QUAN</th>
                    <th class="py-2.5 px-2.5 text-left align-middle">GÓP Ý CHỈNH SỬA</th>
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
  state.submittedModalSection = state.activeSection;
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

async function downloadSubmittedEvaluationExcel(versionId) {
  const customSub = state.myCustomEvaluations.find(x => x.id === versionId);
  if (customSub) {
    await downloadSubmittedCustomEvaluationExcel(customSub);
    return;
  }

  const sub = state.mySubmittedEvaluations.find(x => x.id === versionId);
  if (!sub) {
    showToast('Không tìm thấy bản đánh giá để tải xuống.', 'error');
    return;
  }

  const orderedIds = getOrderedItemIds();
  const sentTime = formatSavedTime(sub.serverTimestamp || sub.submittedAt) || '—';
  const senderName = formatFullNameWithDegree(sub.submittedBy || '', sub.submittedByDegree || (state.currentUser && state.currentUser.degree) || '') || sub.submittedByEmail || 'Thành viên Hội đồng';

  const metaRows = [
    ['PHIẾU ĐÁNH GIÁ HỘI ĐỒNG CHUYÊN GIA — BACK-PAQ-10', ''],
    ['Nội dung đánh giá', sub.synthesisVersionNumber ? `Bản dịch xuôi tổng hợp — Phiên bản #${sub.synthesisVersionNumber}` : 'Bản dịch xuôi tổng hợp'],
    ['Thành viên Hội đồng', `${senderName}${sub.submittedByEmail ? ` (${sub.submittedByEmail})` : ''}`],
    ['Thời gian gửi', sentTime],
    ['Điểm TB Mức độ rõ ràng', typeof sub.averageClarityScore === 'number' ? `${sub.averageClarityScore.toFixed(2)} / 4` : '—'],
    ['Điểm TB Mức độ liên quan', typeof sub.averageRelevanceScore === 'number' ? `${sub.averageRelevanceScore.toFixed(2)} / 4` : (typeof sub.averageScore === 'number' ? `${sub.averageScore.toFixed(2)} / 4` : '—')]
  ];

  const headerRow = [
    'STT',
    'BẢN GỐC',
    'BẢN DỊCH XUÔI 1',
    'BẢN DỊCH XUÔI 2',
    'BẢN DỊCH NGƯỢC 1',
    'BẢN DỊCH NGƯỢC 2',
    'BẢN DỊCH XUÔI TỔNG HỢP',
    'MỨC ĐỘ RÕ RÀNG',
    'MỨC ĐỘ LIÊN QUAN',
    'GÓP Ý CHỈNH SỬA'
  ];
  const dataRows = orderedIds.map((id, idx) => {
    const snapItem = (sub.snapshot && sub.snapshot[id]) || {};
    const clRb = getRubricItem(snapItem.clarityScore);
    const relRb = getRubricItem(snapItem.relevanceScore || snapItem.score);
    const fwd1 = snapItem.forward1 || (Array.isArray(snapItem.forwardList) ? snapItem.forwardList[0] : '') || '';
    const fwd2 = snapItem.forward2 || (Array.isArray(snapItem.forwardList) ? snapItem.forwardList[1] : '') || '';
    const bck1 = snapItem.back1 || (Array.isArray(snapItem.backList) ? snapItem.backList[0] : '') || '';
    const bck2 = snapItem.back2 || (Array.isArray(snapItem.backList) ? snapItem.backList[1] : '') || '';
    return [
      idx + 1,
      snapItem.english || '',
      fwd1,
      fwd2,
      bck1,
      bck2,
      snapItem.vietnamese || '',
      clRb ? `${clRb.score} - ${clRb.clarity}` : '',
      relRb ? `${relRb.score} - ${relRb.relevance}` : '',
      snapItem.comment || ''
    ];
  });

  const allRows = [...metaRows, [], headerRow, ...dataRows];
  const safeName = String(senderName || 'ChuyenGia').replace(/[^\p{L}\p{N}_-]+/gu, '_').slice(0, 24);
  const dateStamp = (sub.submittedAt || new Date().toISOString()).slice(0, 10);
  const filenameBase = `DanhGia_DichXuoi_${safeName}_${dateStamp}`;

  try {
    const XLSX = await loadSheetJS();
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(allRows);
    ws['!cols'] = [
      { wch: 8 },
      { wch: 36 },
      { wch: 36 },
      { wch: 36 },
      { wch: 36 },
      { wch: 36 },
      { wch: 36 },
      { wch: 28 },
      { wch: 32 },
      { wch: 34 }
    ];
    XLSX.utils.book_append_sheet(wb, ws, 'DanhGiaHoiDong');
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

async function downloadSubmittedCustomEvaluationExcel(sub) {
  const sentTime = formatSavedTime(sub.serverTimestamp || sub.submittedAt) || '—';
  const senderName = formatFullNameWithDegree(sub.submittedBy || '', sub.submittedByDegree || (state.currentUser && state.currentUser.degree) || '') || sub.submittedByEmail || 'Thành viên Hội đồng';
  const title = sub.customTitle || 'Đánh giá tùy chọn';
  const cols = Array.isArray(sub.customColumns) ? sub.customColumns : [];
  const rowIds = Array.isArray(sub.customRowIds)
    ? sub.customRowIds
    : Object.keys(sub.snapshot || {}).sort((a, b) => ((sub.snapshot[a] && sub.snapshot[a].order) ?? 0) - ((sub.snapshot[b] && sub.snapshot[b].order) ?? 0));

  const metaRows = [
    [`PHIẾU ĐÁNH GIÁ — ${title.toUpperCase()}`, ''],
    ['Phiên bản', sub.customVersionNumber ? `Phiên bản #${sub.customVersionNumber}` : '—'],
    ['Thành viên Hội đồng', `${senderName}${sub.submittedByEmail ? ` (${sub.submittedByEmail})` : ''}`],
    ['Thời gian gửi', sentTime],
    ['Điểm TB Mức độ rõ ràng', typeof sub.averageClarityScore === 'number' ? `${sub.averageClarityScore.toFixed(2)} / 4` : '—'],
    ['Điểm TB Mức độ liên quan', typeof sub.averageRelevanceScore === 'number' ? `${sub.averageRelevanceScore.toFixed(2)} / 4` : '—']
  ];

  const headerRow = ['STT', ...cols.map(c => c.label || 'CỘT'), 'MỨC ĐỘ RÕ RÀNG', 'MỨC ĐỘ LIÊN QUAN', 'GÓP Ý CHỈNH SỬA'];
  const dataRows = rowIds.map((rid, idx) => {
    const snapItem = (sub.snapshot && sub.snapshot[rid]) || {};
    const clRb = getRubricItem(snapItem.clarityScore);
    const relRb = getRubricItem(snapItem.relevanceScore);
    return [
      idx + 1,
      ...cols.map(c => (snapItem.cells && snapItem.cells[c.id]) || ''),
      clRb ? `${clRb.score} - ${clRb.clarity}` : '',
      relRb ? `${relRb.score} - ${relRb.relevance}` : '',
      snapItem.comment || ''
    ];
  });

  const allRows = [...metaRows, [], headerRow, ...dataRows];
  const safeName = String(senderName || 'ChuyenGia').replace(/[^\p{L}\p{N}_-]+/gu, '_').slice(0, 24);
  const dateStamp = (sub.submittedAt || new Date().toISOString()).slice(0, 10);
  const filenameBase = `DanhGia_TuyChon_${safeName}_${dateStamp}`;

  try {
    const XLSX = await loadSheetJS();
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet(allRows);
    ws['!cols'] = [{ wch: 8 }, ...cols.map(() => ({ wch: 36 })), { wch: 28 }, { wch: 32 }, { wch: 34 }];
    XLSX.utils.book_append_sheet(wb, ws, 'DanhGiaTuyChon');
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
// 11. ĐĂNG KÝ SỰ KIỆN TOÀN CỤC & KHỞI CHẠY
// ============================================================================
Object.assign(window, {
  handleGoogleLogin,
  handleProfileSetupSubmit,
  openProfileEditModal,
  handleProfileEditSubmit,
  handleLogout,
  setActiveSection,
  setFilterMode,
  toggleGuidePanel,
  selectScore,
  updateComment,
  flushAutoSaveEvaluations,
  autoResizeTextarea,
  focusCellTextarea,
  confirmSubmitEvaluation,
  openModal,
  closeModal,
  openOriginalPreviewModal,
  openSubmittedModal,
  switchSubmittedModalSection,
  downloadSubmittedEvaluationExcel
});

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', initExpertAuth);
} else {
  initExpertAuth();
}
