import { initializeApp } from "https://www.gstatic.com/firebasejs/13.5.1/firebase-app.js";
import {
  getAuth,
  GoogleAuthProvider,
  signInWithPopup,
  signInWithEmailAndPassword,
  createUserWithEmailAndPassword,
  signOut,
  onAuthStateChanged,
} from "https://www.gstatic.com/firebasejs/13.5.1/firebase-auth.js";
import {
  getFirestore,
  collection,
  addDoc,
  getDocs,
  updateDoc,
  deleteDoc,
  doc,
  query,
  orderBy,
  limit,
} from "https://www.gstatic.com/firebasejs/13.5.1/firebase-firestore.js";

// =========================================================
// FIREBASE CONFIGURATION (generatai)
// =========================================================
const firebaseConfig = {
  apiKey: "AIzaSyAcBCnJmetZPP1MllObSo4FBDMSqetQ7gA",
  authDomain: "generatai.firebaseapp.com",
  projectId: "generatai",
  storageBucket: "generatai.firebasestorage.app",
  messagingSenderId: "493407556066",
  appId: "1:493407556066:web:b27c00be8b73e13316e9bb",
  measurementId: "G-82ZNJEB8L3",
};

const firebaseApp = initializeApp(firebaseConfig);
const auth = getAuth(firebaseApp);
const db = getFirestore(firebaseApp);
const googleProvider = new GoogleAuthProvider();
googleProvider.setCustomParameters({ prompt: "select_account" });

// =========================================================
// APP CONFIG & STATE (Render Backend + Firestore)
// =========================================================
const BACKEND_URL = "https://projectofgenreatpdf.onrender.com";

const STORAGE_KEYS = {
  THEME: "craftai_theme",
  DEFAULT_FORMAT: "craftai_default_format",
  HISTORY_PREFIX: "craftai_history_",
};

try {
  localStorage.removeItem("craftai_backend_url");
  localStorage.removeItem("doc_ai_backend_url");
} catch {
  // ignore
}

const VALID_FORMATS = ["pptx", "pdf", "docx", "xlsx"];
const MAX_TEMPLATE_BYTES = 25 * 1024 * 1024;
const MAX_FIRESTORE_FILE_BYTES = 600 * 1024; // Keeps base64 well below Firestore's 1 MiB limit

const FORMAT_META = {
  pptx: {
    label: "PPTX",
    badge: "PowerPoint (PPTX)",
    tagClass: "tag-pptx",
    iconClass: "fmt-pptx",
    mime: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  },
  pdf: {
    label: "PDF",
    badge: "PDF (PDF)",
    tagClass: "tag-pdf",
    iconClass: "fmt-pdf",
    mime: "application/pdf",
  },
  docx: {
    label: "DOCX",
    badge: "Word (DOCX)",
    tagClass: "tag-docx",
    iconClass: "fmt-docx",
    mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  },
  xlsx: {
    label: "XLSX",
    badge: "Excel (XLSX)",
    tagClass: "tag-xlsx",
    iconClass: "fmt-xlsx",
    mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  },
};

const savedDefaultFormat = (localStorage.getItem(STORAGE_KEYS.DEFAULT_FORMAT) || "pptx").toLowerCase();

const state = {
  theme: localStorage.getItem(STORAGE_KEYS.THEME) === "dark" ? "dark" : "light",
  defaultFormat: VALID_FORMATS.includes(savedDefaultFormat) ? savedDefaultFormat : "pptx",
  currentUser: null,
  authMode: "signin",
  pendingDashboardRedirect: false,
  selectedFormat: VALID_FORMATS.includes(savedDefaultFormat) ? savedDefaultFormat : "pptx",
  activeView: "newDocument",
  activeFilter: "ALL",
  isGenerating: false,
  history: [],
  templateFile: null,
  templateFormat: null,
  templateAnalysis: null,
  isTemplateProcessing: false,
};

// =========================================================
// DOM REFERENCES
// =========================================================
const el = {
  landingPage: document.getElementById("landingPage"),
  dashboardApp: document.getElementById("dashboardApp"),
  navAuthBtn: document.getElementById("navAuthBtn"),
  navGetStartedBtn: document.getElementById("navGetStartedBtn"),
  heroGetStartedBtn: document.getElementById("heroGetStartedBtn"),
  bottomGetStartedBtn: document.getElementById("bottomGetStartedBtn"),
  brandHomeBtn: document.getElementById("brandHomeBtn"),
  mobileBackHomeBtn: document.getElementById("mobileBackHomeBtn"),

  authModal: document.getElementById("authModal"),
  authBackdrop: document.getElementById("authBackdrop"),
  closeAuthModalBtn: document.getElementById("closeAuthModalBtn"),
  googleLoginBtn: document.getElementById("googleLoginBtn"),
  tabSignIn: document.getElementById("tabSignIn"),
  tabSignUp: document.getElementById("tabSignUp"),
  emailAuthForm: document.getElementById("emailAuthForm"),
  authEmail: document.getElementById("authEmail"),
  authPassword: document.getElementById("authPassword"),
  authErrorBox: document.getElementById("authErrorBox"),
  emailAuthSubmitBtn: document.getElementById("emailAuthSubmitBtn"),

  userAvatarImg: document.getElementById("userAvatarImg"),
  userAvatarFallback: document.getElementById("userAvatarFallback"),
  userDisplayName: document.getElementById("userDisplayName"),
  userEmailText: document.getElementById("userEmailText"),
  signOutBtn: document.getElementById("signOutBtn"),

  sidebar: document.getElementById("sidebar"),
  sidebarBackdrop: document.getElementById("sidebarBackdrop"),
  collapseSidebarBtn: document.getElementById("collapseSidebarBtn"),
  mobileMenuBtn: document.getElementById("mobileMenuBtn"),
  navItems: document.querySelectorAll(".nav-item"),

  viewPanels: {
    newDocument: document.getElementById("viewNewDocument"),
    createFromTemplate: document.getElementById("viewCreateFromTemplate"),
    myDocuments: document.getElementById("viewMyDocuments"),
    recentFiles: document.getElementById("viewRecentFiles"),
    settings: document.getElementById("viewSettings"),
  },

  formatCards: document.querySelectorAll(".fmt-card"),
  selectedFormatBadge: document.getElementById("selectedFormatBadge"),
  formatSelect: document.getElementById("formatSelect"),
  generateForm: document.getElementById("generateForm"),
  promptInput: document.getElementById("promptInput"),
  tryChips: document.querySelectorAll(".try-chip"),
  generateBtn: document.getElementById("generateBtn"),
  generateBtnText: document.getElementById("generateBtnText"),
  generationResultArea: document.getElementById("generationResultArea"),

  tplDropzone: document.getElementById("tplDropzone"),
  tplFileInput: document.getElementById("tplFileInput"),
  tplBrowseBtn: document.getElementById("tplBrowseBtn"),
  tplUploadedBar: document.getElementById("tplUploadedBar"),
  tplFileExtBadge: document.getElementById("tplFileExtBadge"),
  tplFilenameText: document.getElementById("tplFilenameText"),
  tplFilesizeText: document.getElementById("tplFilesizeText"),
  tplReplaceBtn: document.getElementById("tplReplaceBtn"),
  tplRemoveBtn: document.getElementById("tplRemoveBtn"),
  tplUploadProgressWrap: document.getElementById("tplUploadProgressWrap"),
  tplProgressText: document.getElementById("tplProgressText"),
  tplProgressPercent: document.getElementById("tplProgressPercent"),
  tplProgressBar: document.getElementById("tplProgressBar"),
  tplPreviewCard: document.getElementById("tplPreviewCard"),
  tplMetaGrid: document.getElementById("tplMetaGrid"),
  tplLimitationBanner: document.getElementById("tplLimitationBanner"),
  tplStructureList: document.getElementById("tplStructureList"),
  tplGenerateForm: document.getElementById("tplGenerateForm"),
  tplActiveFormatTag: document.getElementById("tplActiveFormatTag"),
  tplInstructionsInput: document.getElementById("tplInstructionsInput"),
  tplExampleChips: document.querySelectorAll(".tpl-example-chip"),
  tplGenerateBtn: document.getElementById("tplGenerateBtn"),
  tplGenerateBtnText: document.getElementById("tplGenerateBtnText"),
  tplResultArea: document.getElementById("tplResultArea"),

  recentPreviewList: document.getElementById("recentPreviewList"),
  clearRecentBtn: document.getElementById("clearRecentBtn"),
  myDocumentsList: document.getElementById("myDocumentsList"),
  recentFilesFullList: document.getElementById("recentFilesFullList"),
  filterPills: document.querySelectorAll(".filter-pill"),

  connectionStatus: document.getElementById("connectionStatus"),
  statusTitle: document.getElementById("statusTitle"),
  statusDetail: document.getElementById("statusDetail"),
  refreshHealthBtn: document.getElementById("refreshHealthBtn"),

  themeLightBtn: document.getElementById("themeLightBtn"),
  themeDarkBtn: document.getElementById("themeDarkBtn"),
  defaultFormatSelect: document.getElementById("defaultFormatSelect"),
  settingsClearHistoryBtn: document.getElementById("settingsClearHistoryBtn"),
  settingsSignOutBtn: document.getElementById("settingsSignOutBtn"),
  settingsHealthText: document.getElementById("settingsHealthText"),
  settingsModelText: document.getElementById("settingsModelText"),
  settingsAccountText: document.getElementById("settingsAccountText"),
};

// =========================================================
// THEME & UTILITY HELPERS
// =========================================================
function applyTheme(theme) {
  const next = theme === "dark" ? "dark" : "light";
  state.theme = next;
  document.documentElement.setAttribute("data-theme", next);
  try {
    localStorage.setItem(STORAGE_KEYS.THEME, next);
  } catch {
    // ignore
  }
  el.themeLightBtn.classList.toggle("active", next === "light");
  el.themeDarkBtn.classList.toggle("active", next === "dark");
}

function escapeHtml(text) {
  const div = document.createElement("div");
  div.textContent = text == null ? "" : String(text);
  return div.innerHTML;
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return "0 B";
  const units = ["B", "KB", "MB", "GB"];
  const idx = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), units.length - 1);
  return `${(bytes / Math.pow(1024, idx)).toFixed(idx === 0 ? 0 : 1)} ${units[idx]}`;
}

function extractFormatFromFilename(filename) {
  if (!filename || !filename.includes(".")) return "FILE";
  return filename.split(".").pop().toUpperCase();
}

function formatDateTime(iso) {
  if (!iso) return "";
  try {
    return new Date(iso).toLocaleString();
  } catch {
    return "";
  }
}

function extractApiErrorMessage(payload, statusCode) {
  if (!payload) return `Server returned status ${statusCode}.`;
  if (typeof payload.detail === "string") return payload.detail;
  if (Array.isArray(payload.detail)) {
    const joined = payload.detail
      .map((e) => (e && e.msg ? String(e.msg).replace(/^Value error,\s*/i, "") : ""))
      .filter(Boolean)
      .join(" ");
    if (joined) return joined;
  }
  if (typeof payload.message === "string") return payload.message;
  return `Server returned status ${statusCode}.`;
}

function blobToBase64(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => {
      const result = String(reader.result || "");
      const idx = result.indexOf(",");
      resolve(idx >= 0 ? result.slice(idx + 1) : result);
    };
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
}

function base64ToBlob(base64, mimeType) {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new Blob([bytes], { type: mimeType || "application/octet-stream" });
}

// =========================================================
// LOCAL CACHE + CLOUD FIRESTORE PER-USER STORAGE
// =========================================================
function getLocalCacheKey() {
  const uid = state.currentUser ? state.currentUser.uid : "guest";
  return `${STORAGE_KEYS.HISTORY_PREFIX}${uid}`;
}

function saveLocalCache() {
  try {
    // Store metadata only in localStorage so quota isn't exceeded
    const light = state.history.slice(0, 30).map(({ file_base64, ...meta }) => meta);
    localStorage.setItem(getLocalCacheKey(), JSON.stringify(light));
  } catch {
    // ignore quota errors
  }
}

function loadLocalCache() {
  try {
    const raw = localStorage.getItem(getLocalCacheKey());
    const parsed = raw ? JSON.parse(raw) : [];
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

function userDocsCollection(uid) {
  return collection(db, "users", uid, "documents");
}

async function loadUserDocumentsFromFirestore(uid) {
  try {
    const q = query(userDocsCollection(uid), orderBy("created_at_ms", "desc"), limit(50));
    const snapshot = await getDocs(q);
    const docs = [];
    snapshot.forEach((docSnap) => {
      const data = docSnap.data();
      docs.push({
        firestoreId: docSnap.id,
        ...data,
      });
    });

    // Only apply if same user is still logged in
    if (state.currentUser && state.currentUser.uid === uid) {
      state.history = docs;
      saveLocalCache();
      renderAllLists();
    }
  } catch (err) {
    console.warn("Firestore read fallback to local cache:", err?.code || err?.message);
  }
}

async function saveDocumentToFirestore(item) {
  const uid = state.currentUser?.uid;
  if (!uid) return;

  const payload = {
    uid,
    source: item.source || "scratch",
    original_filename: item.original_filename || null,
    prompt: item.prompt || "",
    file_id: item.file_id || null,
    filename: item.filename || "",
    format: (item.format || "").toLowerCase(),
    download_url: item.download_url || "",
    message: item.message || "",
    agent_output: item.agent_output || "",
    created_at: item.created_at || new Date().toISOString(),
    created_at_ms: Date.now(),
  };

  try {
    const docRef = await addDoc(userDocsCollection(uid), payload);
    item.firestoreId = docRef.id;

    // Cache file bytes inside Firestore in background (if <= 600 KB) so downloads
    // work across devices and even after Render free-tier restarts.
    cacheFileBytesInFirestore(uid, docRef.id, item).catch(() => {});
  } catch (err) {
    console.warn("Could not save document metadata to Firestore:", err?.code || err?.message);
  }
}

async function cacheFileBytesInFirestore(uid, firestoreId, item) {
  const targetUrl = resolveBackendDownloadUrl(item);
  if (!targetUrl) return;

  const resp = await fetch(targetUrl, { method: "GET" });
  if (!resp.ok) return;

  const blob = await resp.blob();
  if (!blob || blob.size <= 0 || blob.size > MAX_FIRESTORE_FILE_BYTES) {
    return;
  }

  const base64 = await blobToBase64(blob);
  const fmtKey = (item.format || "").toLowerCase();
  const mime = blob.type || FORMAT_META[fmtKey]?.mime || "application/octet-stream";

  item.file_base64 = base64;
  item.mime_type = mime;

  await updateDoc(doc(db, "users", uid, "documents", firestoreId), {
    file_base64: base64,
    mime_type: mime,
    size_bytes: blob.size,
  });
}

async function deleteDocumentFromFirestore(item) {
  const uid = state.currentUser?.uid;
  state.history = state.history.filter((entry) => entry !== item);
  saveLocalCache();
  renderAllLists();

  if (uid && item.firestoreId) {
    try {
      await deleteDoc(doc(db, "users", uid, "documents", item.firestoreId));
    } catch (err) {
      console.warn("Failed to delete Firestore doc:", err?.code || err?.message);
    }
  }
}

async function clearAllUserDocuments() {
  const uid = state.currentUser?.uid;
  const itemsToDelete = [...state.history];
  state.history = [];
  saveLocalCache();
  renderAllLists();

  if (!uid) return;
  try {
    const snapshot = await getDocs(userDocsCollection(uid));
    const deletions = [];
    snapshot.forEach((docSnap) => {
      deletions.push(deleteDoc(doc(db, "users", uid, "documents", docSnap.id)));
    });
    await Promise.all(deletions);
  } catch (err) {
    // Fallback delete known IDs
    await Promise.all(
      itemsToDelete
        .filter((it) => it.firestoreId)
        .map((it) => deleteDoc(doc(db, "users", uid, "documents", it.firestoreId)).catch(() => {}))
    );
    console.warn("Firestore clear error:", err?.code || err?.message);
  }
}

// =========================================================
// FIREBASE AUTHENTICATION
// =========================================================
function friendlyFirebaseError(err) {
  const code = err?.code || "";
  switch (code) {
    case "auth/popup-closed-by-user":
      return "Google sign-in popup was closed before finishing.";
    case "auth/popup-blocked":
      return "Popup was blocked by your browser. Please allow popups for this site.";
    case "auth/unauthorized-domain":
      return `Domain "${window.location.hostname}" is not authorized in Firebase Console → Authentication → Settings → Authorized domains.`;
    case "auth/operation-not-allowed":
      return "This sign-in provider is not enabled yet in Firebase Console → Authentication → Sign-in method.";
    case "auth/invalid-credential":
    case "auth/wrong-password":
    case "auth/user-not-found":
      return "Invalid email or password.";
    case "auth/email-already-in-use":
      return "An account with this email already exists. Try signing in instead.";
    case "auth/weak-password":
      return "Password should be at least 6 characters.";
    default:
      return err?.message || "Authentication failed. Please try again.";
  }
}

function showAuthError(msg) {
  el.authErrorBox.textContent = msg;
  el.authErrorBox.classList.remove("hidden");
}

function clearAuthError() {
  el.authErrorBox.textContent = "";
  el.authErrorBox.classList.add("hidden");
}

function openAuthModal(redirectAfterLogin = true) {
  state.pendingDashboardRedirect = redirectAfterLogin;
  clearAuthError();
  el.authModal.classList.remove("hidden");
}

function closeAuthModal() {
  el.authModal.classList.add("hidden");
  clearAuthError();
}

function setAuthMode(mode) {
  state.authMode = mode;
  clearAuthError();
  el.tabSignIn.classList.toggle("active", mode === "signin");
  el.tabSignUp.classList.toggle("active", mode === "signup");
  el.emailAuthSubmitBtn.textContent =
    mode === "signin" ? "Sign In to CraftAI" : "Create CraftAI Account";
  el.authPassword.setAttribute(
    "autocomplete",
    mode === "signin" ? "current-password" : "new-password"
  );
}

function handleGetStartedClick() {
  if (state.currentUser) {
    openDashboard();
  } else {
    openAuthModal(true);
  }
}

async function handleGoogleLogin() {
  clearAuthError();
  el.googleLoginBtn.disabled = true;
  try {
    state.pendingDashboardRedirect = true;
    await signInWithPopup(auth, googleProvider);
  } catch (err) {
    showAuthError(friendlyFirebaseError(err));
  } finally {
    el.googleLoginBtn.disabled = false;
  }
}

async function handleEmailAuthSubmit(event) {
  event.preventDefault();
  clearAuthError();

  const email = el.authEmail.value.trim();
  const password = el.authPassword.value;
  if (!email || !password) return;

  el.emailAuthSubmitBtn.disabled = true;
  try {
    state.pendingDashboardRedirect = true;
    if (state.authMode === "signin") {
      await signInWithEmailAndPassword(auth, email, password);
    } else {
      await createUserWithEmailAndPassword(auth, email, password);
    }
    el.emailAuthForm.reset();
  } catch (err) {
    showAuthError(friendlyFirebaseError(err));
  } finally {
    el.emailAuthSubmitBtn.disabled = false;
  }
}

async function handleSignOut() {
  try {
    await signOut(auth);
  } catch {
    // ignore
  }
}

function updateUserUI(user) {
  if (user) {
    const name = user.displayName || (user.email ? user.email.split("@")[0] : "CraftAI User");
    const email = user.email || "Authenticated";
    el.userDisplayName.textContent = name;
    el.userEmailText.textContent = email;
    el.settingsAccountText.textContent = `${name} (${email})`;
    el.navAuthBtn.textContent = "Dashboard";

    if (user.photoURL) {
      el.userAvatarImg.src = user.photoURL;
      el.userAvatarImg.classList.remove("hidden");
      el.userAvatarFallback.classList.add("hidden");
    } else {
      el.userAvatarImg.classList.add("hidden");
      el.userAvatarFallback.classList.remove("hidden");
      el.userAvatarFallback.textContent = name.charAt(0).toUpperCase();
    }
  } else {
    el.navAuthBtn.textContent = "Sign In";
    el.userDisplayName.textContent = "Not Signed In";
    el.userEmailText.textContent = "—";
    el.settingsAccountText.textContent = "Signed out";
  }
}

onAuthStateChanged(auth, async (user) => {
  state.currentUser = user;
  updateUserUI(user);

  if (user) {
    // Load local cache immediately, then sync authoritative per-user list from Firestore
    state.history = loadLocalCache();
    renderAllLists();
    closeAuthModal();

    if (state.pendingDashboardRedirect) {
      state.pendingDashboardRedirect = false;
      openDashboard();
    }

    await loadUserDocumentsFromFirestore(user.uid);
  } else {
    state.history = [];
    renderAllLists();
    openLandingPage();
  }
});

// =========================================================
// PAGE & VIEW NAVIGATION
// =========================================================
function openDashboard() {
  if (!state.currentUser) {
    openAuthModal(true);
    return;
  }
  el.landingPage.classList.add("hidden");
  el.dashboardApp.classList.remove("hidden");
  checkBackendHealth();
  window.scrollTo({ top: 0, behavior: "instant" });
}

function openLandingPage() {
  el.dashboardApp.classList.add("hidden");
  el.landingPage.classList.remove("hidden");
  closeMobileSidebar();
  window.scrollTo({ top: 0, behavior: "instant" });
}

function switchView(viewName) {
  state.activeView = viewName;
  el.navItems.forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.view === viewName);
  });
  Object.entries(el.viewPanels).forEach(([key, panel]) => {
    panel.classList.toggle("hidden", key !== viewName);
  });
  closeMobileSidebar();
  renderAllLists();
}

function openMobileSidebar() {
  el.sidebar.classList.add("open");
  el.sidebarBackdrop.classList.add("visible");
}

function closeMobileSidebar() {
  el.sidebar.classList.remove("open");
  el.sidebarBackdrop.classList.remove("visible");
}

// =========================================================
// NEW DOCUMENT: FORMAT SELECTION & GENERATION
// =========================================================
function setSelectedFormat(rawFormat) {
  const normalized = String(rawFormat || "").trim().toLowerCase();
  if (!VALID_FORMATS.includes(normalized)) {
    state.selectedFormat = "";
    el.formatCards.forEach((card) => {
      card.classList.remove("selected");
      const actionLabel = card.querySelector(".fmt-card-action");
      if (actionLabel) actionLabel.textContent = "Create →";
    });
    el.selectedFormatBadge.textContent = "Select a format";
    el.selectedFormatBadge.className = "format-tag tag-auto";
    return;
  }

  state.selectedFormat = normalized;

  el.formatCards.forEach((card) => {
    const isSelected = (card.dataset.format || "").toLowerCase() === normalized;
    card.classList.toggle("selected", isSelected);
    const actionLabel = card.querySelector(".fmt-card-action");
    if (actionLabel) {
      actionLabel.textContent = isSelected ? "Selected ✓" : "Create →";
    }
  });

  const meta = FORMAT_META[normalized];
  el.selectedFormatBadge.textContent = meta.badge;
  el.selectedFormatBadge.className = `format-tag ${meta.tagClass}`;
  el.formatSelect.value = normalized;
}

async function checkBackendHealth() {
  el.connectionStatus.className = "status-pill status-checking";
  el.statusTitle.textContent = "Connecting...";
  el.statusDetail.textContent = "Checking AI service";
  el.settingsHealthText.textContent = "Checking...";

  try {
    const resp = await fetch(`${BACKEND_URL}/health`, {
      method: "GET",
      headers: { Accept: "application/json" },
    });

    if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
    const health = await resp.json();

    if (health.model) {
      el.settingsModelText.textContent = health.model;
    }

    if (health.agent_initialized && health.generated_dir_exists) {
      el.connectionStatus.className = "status-pill status-online";
      el.statusTitle.textContent = "Service Online";
      el.statusDetail.textContent = "AI workspace ready";
      el.settingsHealthText.textContent = "Online (Ready)";
    } else {
      el.connectionStatus.className = "status-pill status-degraded";
      el.statusTitle.textContent = "Service Degraded";
      el.statusDetail.textContent = "AI initializing";
      el.settingsHealthText.textContent = "Degraded";
    }
  } catch {
    el.connectionStatus.className = "status-pill status-offline";
    el.statusTitle.textContent = "Service Offline";
    el.statusDetail.textContent = "Tap ↻ to retry";
    el.settingsHealthText.textContent = "Temporarily unavailable";
  }
}

function resolveBackendDownloadUrl(item) {
  if (item.download_url && /^https?:\/\//i.test(item.download_url)) {
    return item.download_url;
  }
  if (item.file_id) {
    return `${BACKEND_URL}/download/${encodeURIComponent(item.file_id)}`;
  }
  return "";
}

async function downloadGeneratedFile(item, buttonEl, errorReporter) {
  const origText = buttonEl.textContent;
  buttonEl.disabled = true;
  buttonEl.textContent = "Downloading...";

  try {
    let blob = null;

    // 1. If saved in Firestore, decode directly (works even across sessions/Render restarts)
    if (item.file_base64) {
      const fmtKey = (item.format || "").toLowerCase();
      blob = base64ToBlob(item.file_base64, item.mime_type || FORMAT_META[fmtKey]?.mime);
    } else {
      // 2. Otherwise fetch from backend endpoint
      const targetUrl = resolveBackendDownloadUrl(item);
      if (!targetUrl) {
        throw new Error("Download link is not available for this file.");
      }
      const resp = await fetch(targetUrl, { method: "GET" });
      if (!resp.ok) {
        let msg = `Download failed (HTTP ${resp.status}).`;
        try {
          const errJson = await resp.json();
          if (errJson.detail) msg = errJson.detail;
        } catch {
          // ignore
        }
        throw new Error(msg);
      }
      blob = await resp.blob();
    }

    const blobUrl = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = blobUrl;
    a.download = item.filename || "document";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(blobUrl);
  } catch (err) {
    errorReporter(err.message || "Unable to download the file right now.");
  } finally {
    buttonEl.disabled = false;
    buttonEl.textContent = origText;
  }
}

function showLoadingResult(fmt) {
  const fmtUpper = (fmt || "document").toUpperCase();
  el.generationResultArea.classList.remove("hidden");
  const started = Date.now();
  el.generationResultArea.innerHTML = `
    <div class="result-card">
      <div class="loading-flex">
        <div class="spinner"></div>
        <span id="loadingElapsed">CraftAI is generating your ${escapeHtml(fmtUpper)} document... (0s)</span>
      </div>
    </div>
  `;

  const timer = setInterval(() => {
    const label = document.getElementById("loadingElapsed");
    if (label) {
      const secs = Math.floor((Date.now() - started) / 1000);
      label.textContent = `CraftAI is generating your ${fmtUpper} document... (${secs}s)`;
    }
  }, 1000);

  return () => clearInterval(timer);
}

function showSuccessResult(item) {
  const fmtKey = (item.format || "").toLowerCase();
  const meta = FORMAT_META[fmtKey] || { label: (item.format || "FILE").toUpperCase(), tagClass: "tag-docx" };
  el.generationResultArea.classList.remove("hidden");
  el.generationResultArea.innerHTML = `
    <div class="result-card result-success">
      <div class="result-top-row">
        <div class="result-info">
          <h3>${escapeHtml(item.filename)}</h3>
          <p>${escapeHtml(item.agent_output || item.message)}</p>
          <div class="result-badges">
            <span class="format-tag ${meta.tagClass}">${escapeHtml(meta.label)}</span>
            <span class="status-badge-ok">✓ Saved to Your Account</span>
          </div>
        </div>
        <button id="latestDownloadBtn" class="btn-download" type="button">
          ⬇ Download ${escapeHtml(meta.label)}
        </button>
      </div>
    </div>
  `;

  const btn = document.getElementById("latestDownloadBtn");
  btn.addEventListener("click", () => downloadGeneratedFile(item, btn, showErrorResult));
}

function showErrorResult(message) {
  el.generationResultArea.classList.remove("hidden");
  el.generationResultArea.innerHTML = `
    <div class="result-card result-error">
      <strong>Generation Error:</strong> ${escapeHtml(message)}
    </div>
  `;
}

function buildDocRowCard(item, compact = true) {
  const fmtKey = (item.format || "").toLowerCase();
  const meta = FORMAT_META[fmtKey] || { label: (item.format || "FILE").toUpperCase(), iconClass: "fmt-docx" };
  const templateBadge =
    item.source === "template"
      ? `<span class="badge-template-src">From Template</span>`
      : "";

  const card = document.createElement("div");
  card.className = "doc-row-card";
  card.innerHTML = `
    <div class="doc-row-left">
      <div class="doc-row-icon ${meta.iconClass}">${escapeHtml(meta.label)}</div>
      <div class="doc-row-meta">
        <div class="doc-row-title">${escapeHtml(item.filename)}${templateBadge}</div>
        <div class="doc-row-sub">
          ${escapeHtml(item.prompt)}${!compact && item.created_at ? ` · ${escapeHtml(formatDateTime(item.created_at))}` : ""}
        </div>
      </div>
    </div>
    <div style="display:flex;align-items:center;gap:8px;flex-shrink:0;">
      <button class="btn-download-sm" type="button">⬇ Download</button>
      <button class="btn-outline-xs btn-danger-xs" type="button" title="Delete from your account">✕</button>
    </div>
  `;

  const dlBtn = card.querySelector(".btn-download-sm");
  dlBtn.addEventListener("click", () => downloadGeneratedFile(item, dlBtn, showErrorResult));

  const delBtn = card.querySelector(".btn-danger-xs");
  delBtn.addEventListener("click", () => deleteDocumentFromFirestore(item));

  return card;
}

function renderListInto(container, items, emptyMessage, compact = true) {
  container.innerHTML = "";
  if (!items.length) {
    container.innerHTML = `<div class="empty-state-card">${escapeHtml(emptyMessage)}</div>`;
    return;
  }
  items.forEach((item) => container.appendChild(buildDocRowCard(item, compact)));
}

function renderAllLists() {
  renderListInto(
    el.recentPreviewList,
    state.history.slice(0, 5),
    "No documents generated yet. Describe your first document above to get started.",
    true
  );

  const filteredDocs =
    state.activeFilter === "ALL"
      ? state.history
      : state.history.filter((d) => (d.format || "").toUpperCase() === state.activeFilter);

  renderListInto(el.myDocumentsList, filteredDocs, "No matching documents found yet.", false);
  renderListInto(el.recentFilesFullList, state.history, "Your recent generated files will appear here.", false);
}

async function handleGenerateSubmit(event) {
  if (event) event.preventDefault();
  if (state.isGenerating) return;

  if (!state.currentUser) {
    openAuthModal(true);
    return;
  }

  const selectedFormat = (state.selectedFormat || "").trim().toLowerCase();
  if (!VALID_FORMATS.includes(selectedFormat)) {
    showErrorResult("Please select a valid document format (PowerPoint, PDF, Word, or Excel).");
    return;
  }

  const rawPrompt = el.promptInput.value.trim();
  if (!rawPrompt) {
    showErrorResult("Please enter a description of the document you want to create.");
    el.promptInput.focus();
    return;
  }

  el.promptInput.value = "";
  state.isGenerating = true;
  el.generateBtn.disabled = true;
  el.promptInput.disabled = true;
  el.generateBtnText.textContent = "Generating...";
  const stopTimer = showLoadingResult(selectedFormat);

  try {
    const response = await fetch(`${BACKEND_URL}/generate`, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Accept: "application/json",
      },
      body: JSON.stringify({
        format: selectedFormat,
        prompt: rawPrompt,
      }),
    });

    let payload = null;
    try {
      payload = await response.json();
    } catch {
      payload = null;
    }

    stopTimer();

    if (!response.ok) {
      throw new Error(extractApiErrorMessage(payload, response.status));
    }

    if (!payload || payload.status !== "success" || !payload.file_id || !payload.filename) {
      throw new Error((payload && payload.message) || "Server did not return a valid generated file.");
    }

    const resolvedFormat = (payload.format || extractFormatFromFilename(payload.filename)).toLowerCase();

    const item = {
      source: "scratch",
      prompt: rawPrompt,
      file_id: payload.file_id,
      filename: payload.filename,
      format: resolvedFormat,
      download_url: payload.download_url,
      message: payload.message,
      agent_output: payload.agent_output,
      created_at: new Date().toISOString(),
    };

    state.history.unshift(item);
    state.history = state.history.slice(0, 30);
    saveLocalCache();
    renderAllLists();
    showSuccessResult(item);

    // Persist per-user record + small file bytes in Cloud Firestore
    saveDocumentToFirestore(item);
  } catch (err) {
    stopTimer();
    const msg =
      err.name === "TypeError"
        ? "Could not reach the CraftAI generation service. Please wait a few seconds (server may be waking up) and try again."
        : err.message || "Unexpected error while generating your document.";
    showErrorResult(msg);
  } finally {
    state.isGenerating = false;
    el.generateBtn.disabled = false;
    el.promptInput.disabled = false;
    el.generateBtnText.textContent = "✦ Generate Document";
    el.promptInput.focus();
  }
}

// =========================================================
// CREATE FROM TEMPLATE: UPLOAD, PREVIEW & MODIFICATION
// =========================================================
function setTemplateProgress(visible, text = "", percent = 0) {
  el.tplUploadProgressWrap.classList.toggle("hidden", !visible);
  el.tplProgressText.textContent = text;
  el.tplProgressPercent.textContent = `${percent}%`;
  el.tplProgressBar.style.width = `${percent}%`;
}

function showTemplateError(message) {
  el.tplResultArea.classList.remove("hidden");
  el.tplResultArea.innerHTML = `
    <div class="result-card result-error">
      <strong>Template Error:</strong> ${escapeHtml(message)}
    </div>
  `;
}

function showTemplateClarification(question) {
  el.tplResultArea.classList.remove("hidden");
  el.tplResultArea.innerHTML = `
    <div class="result-card result-clarification">
      <strong>Clarification Needed:</strong> ${escapeHtml(question)}
    </div>
  `;
}

function showTemplateSuccess(data, savedItem) {
  const fmtKey = (data.format || "").toLowerCase();
  const meta = FORMAT_META[fmtKey] || { label: (data.format || "FILE").toUpperCase(), tagClass: "tag-docx" };

  const changesHtml = (data.changes_applied || [])
    .map((c) => `<li>${escapeHtml(c)}</li>`)
    .join("");

  const limitationHtml = data.limitation_note
    ? `<div class="tpl-notice-banner" style="margin-top:10px;margin-bottom:0;"><strong>Note:</strong> ${escapeHtml(data.limitation_note)}</div>`
    : "";

  el.tplResultArea.classList.remove("hidden");
  el.tplResultArea.innerHTML = `
    <div class="result-card result-success">
      <div class="result-top-row">
        <div class="result-info">
          <h3>${escapeHtml(data.updated_filename)}</h3>
          <p>Original template: <strong>${escapeHtml(data.original_filename)}</strong> · ${escapeHtml(data.message)}</p>
          <div class="result-badges">
            <span class="format-tag ${meta.tagClass}">${escapeHtml(meta.label)}</span>
            <span class="status-badge-ok">✓ Saved to Your Account</span>
          </div>
          ${changesHtml ? `<ul class="tpl-changes-list">${changesHtml}</ul>` : ""}
          ${limitationHtml}
        </div>
        <div class="tpl-result-actions">
          <button id="tplDownloadUpdatedBtn" class="btn-download" type="button">
            ⬇ Download ${escapeHtml(meta.label)}
          </button>
          <button id="tplAnotherVersionBtn" class="btn-outline-sm" type="button">
            Create Another Version
          </button>
        </div>
      </div>
    </div>
  `;

  const dlBtn = document.getElementById("tplDownloadUpdatedBtn");
  dlBtn.addEventListener("click", () => {
    downloadGeneratedFile(savedItem, dlBtn, showTemplateError);
  });

  const anotherBtn = document.getElementById("tplAnotherVersionBtn");
  anotherBtn.addEventListener("click", () => {
    el.tplResultArea.classList.add("hidden");
    el.tplInstructionsInput.value = "";
    el.tplInstructionsInput.focus();
  });
}

function renderTemplatePreview(analysis) {
  const fmt = (analysis.format || "").toLowerCase();
  const prev = analysis.preview || {};
  const metaBoxes = [
    { label: "Original Filename", value: analysis.filename },
    { label: "Document Format", value: fmt.toUpperCase() },
  ];

  if (fmt === "pptx") {
    metaBoxes.push({ label: "Slides", value: String(prev.slide_count ?? 0) });
    metaBoxes.push({ label: "Tables / Images", value: `${prev.table_count ?? 0} / ${prev.image_count ?? 0}` });
  } else if (fmt === "pdf") {
    metaBoxes.push({ label: "Pages", value: String(prev.page_count ?? 0) });
    metaBoxes.push({
      label: "PDF Type",
      value: prev.is_scanned ? (prev.ocr_used ? "Scanned (OCR)" : "Scanned Image") : "Text / Vector",
    });
  } else if (fmt === "docx") {
    metaBoxes.push({ label: "Paragraphs", value: String(prev.paragraph_count ?? 0) });
    metaBoxes.push({ label: "Tables / Images", value: `${prev.table_count ?? 0} / ${prev.image_count ?? 0}` });
  } else if (fmt === "xlsx") {
    metaBoxes.push({ label: "Worksheets", value: String(prev.sheet_count ?? 0) });
    metaBoxes.push({ label: "Sheet Names", value: (prev.sheet_names || []).join(", ") || "—" });
  }

  el.tplMetaGrid.innerHTML = metaBoxes
    .map(
      (b) => `
      <div class="info-box">
        <span>${escapeHtml(b.label)}</span>
        <strong>${escapeHtml(b.value)}</strong>
      </div>
    `
    )
    .join("");

  if (prev.limitation_hint) {
    el.tplLimitationBanner.textContent = prev.limitation_hint;
    el.tplLimitationBanner.classList.remove("hidden");
  } else {
    el.tplLimitationBanner.classList.add("hidden");
  }

  const items = prev.items || [];
  if (items.length) {
    el.tplStructureList.innerHTML = items
      .map(
        (it) => `
        <div class="tpl-structure-item">
          <strong>${escapeHtml(it.label)}</strong>
          <span>${escapeHtml(it.snippet || "—")}</span>
        </div>
      `
      )
      .join("");
  } else {
    el.tplStructureList.innerHTML = `<div class="tpl-structure-item"><span>No text preview items detected.</span></div>`;
  }

  el.tplPreviewCard.classList.remove("hidden");
}

function clearUploadedTemplate() {
  state.templateFile = null;
  state.templateFormat = null;
  state.templateAnalysis = null;
  el.tplFileInput.value = "";
  el.tplUploadedBar.classList.add("hidden");
  el.tplPreviewCard.classList.add("hidden");
  el.tplResultArea.classList.add("hidden");
  setTemplateProgress(false);
  el.tplActiveFormatTag.textContent = "No template uploaded";
  el.tplActiveFormatTag.className = "format-tag tag-auto";
  el.tplGenerateBtn.disabled = true;
}

async function handleTemplateFileSelected(file) {
  if (!file) return;
  el.tplResultArea.classList.add("hidden");

  const ext = (file.name.split(".").pop() || "").toLowerCase();
  if (!VALID_FORMATS.includes(ext)) {
    showTemplateError(
      `Unsupported file format '.${ext}'. Please upload a PPTX, PDF, DOCX, or XLSX file.`
    );
    return;
  }
  if (file.size <= 0) {
    showTemplateError("The selected file is empty (0 bytes).");
    return;
  }
  if (file.size > MAX_TEMPLATE_BYTES) {
    showTemplateError("Template file is too large. Maximum allowed size is 25 MB.");
    return;
  }

  state.templateFile = file;
  state.templateFormat = ext;
  const meta = FORMAT_META[ext];

  el.tplFileExtBadge.textContent = meta.label;
  el.tplFileExtBadge.className = `format-tag ${meta.tagClass}`;
  el.tplFilenameText.textContent = file.name;
  el.tplFilesizeText.textContent = formatBytes(file.size);
  el.tplUploadedBar.classList.remove("hidden");

  el.tplActiveFormatTag.textContent = `Preserving ${meta.badge}`;
  el.tplActiveFormatTag.className = `format-tag ${meta.tagClass}`;

  setTemplateProgress(true, "Uploading & analyzing template structure...", 45);
  el.tplGenerateBtn.disabled = true;

  try {
    const formData = new FormData();
    formData.append("file", file);

    const resp = await fetch(`${BACKEND_URL}/api/template/analyze`, {
      method: "POST",
      body: formData,
    });

    let payload = null;
    try {
      payload = await resp.json();
    } catch {
      payload = null;
    }

    if (!resp.ok) {
      throw new Error(extractApiErrorMessage(payload, resp.status));
    }

    setTemplateProgress(true, "Template ready", 100);
    setTimeout(() => setTemplateProgress(false), 500);

    state.templateAnalysis = payload;
    renderTemplatePreview(payload);
    el.tplGenerateBtn.disabled = false;
  } catch (err) {
    setTemplateProgress(false);
    el.tplPreviewCard.classList.add("hidden");
    el.tplGenerateBtn.disabled = true;
    showTemplateError(
      err.name === "TypeError"
        ? "Could not reach the CraftAI service. Please wait a few seconds and try uploading again."
        : err.message || "Failed to analyze the uploaded template."
    );
  }
}

async function handleTemplateGenerateSubmit(event) {
  if (event) event.preventDefault();
  if (state.isTemplateProcessing) return;

  if (!state.currentUser) {
    openAuthModal(true);
    return;
  }

  if (!state.templateFile || !state.templateFormat) {
    showTemplateError("Please upload a template file (PPTX, PDF, DOCX, or XLSX) first.");
    return;
  }

  const instructions = el.tplInstructionsInput.value.trim();
  if (instructions.length < 3) {
    showTemplateError("Please describe the changes you want to make to your template.");
    el.tplInstructionsInput.focus();
    return;
  }

  state.isTemplateProcessing = true;
  el.tplGenerateBtn.disabled = true;
  el.tplInstructionsInput.disabled = true;
  el.tplGenerateBtnText.textContent = "Updating Template...";
  setTemplateProgress(true, "Sending template & AI modification instructions...", 35);

  el.tplResultArea.classList.remove("hidden");
  el.tplResultArea.innerHTML = `
    <div class="result-card">
      <div class="loading-flex">
        <div class="spinner"></div>
        <span>CraftAI is reading your template, planning edits, and generating your updated ${escapeHtml(state.templateFormat.toUpperCase())} copy...</span>
      </div>
    </div>
  `;

  try {
    const formData = new FormData();
    formData.append("file", state.templateFile);
    formData.append("instructions", instructions);

    setTimeout(() => {
      if (state.isTemplateProcessing) {
        setTemplateProgress(true, "Applying format-preserving modifications...", 75);
      }
    }, 900);

    const resp = await fetch(`${BACKEND_URL}/api/template/generate`, {
      method: "POST",
      body: formData,
    });

    let payload = null;
    try {
      payload = await resp.json();
    } catch {
      payload = null;
    }

    if (!resp.ok) {
      throw new Error(extractApiErrorMessage(payload, resp.status));
    }

    setTemplateProgress(true, "Completed", 100);
    setTimeout(() => setTemplateProgress(false), 500);

    if (payload.status === "clarification_needed") {
      showTemplateClarification(
        payload.clarification_question || payload.message || "Please clarify your instructions."
      );
      return;
    }

    if (payload.status !== "success" || !payload.updated_filename) {
      throw new Error(payload.message || "Failed to generate updated template document.");
    }

    const historyEntry = {
      source: "template",
      original_filename: payload.original_filename,
      prompt: `[Template: ${payload.original_filename}] ${instructions}`,
      file_id: payload.file_id,
      filename: payload.updated_filename,
      format: (payload.format || state.templateFormat).toLowerCase(),
      download_url: payload.download_url,
      message: payload.message,
      created_at: new Date().toISOString(),
    };

    state.history.unshift(historyEntry);
    state.history = state.history.slice(0, 30);
    saveLocalCache();
    renderAllLists();
    showTemplateSuccess(payload, historyEntry);

    // Persist per-user record + small file bytes in Cloud Firestore
    saveDocumentToFirestore(historyEntry);
  } catch (err) {
    setTemplateProgress(false);
    const msg =
      err.name === "TypeError"
        ? "Could not reach the CraftAI service. Please wait a few seconds and try again."
        : err.message || "Template modification failed.";
    showTemplateError(msg);
  } finally {
    state.isTemplateProcessing = false;
    el.tplGenerateBtn.disabled = !state.templateFile;
    el.tplInstructionsInput.disabled = false;
    el.tplGenerateBtnText.textContent = "✦ Generate Updated Document";
  }
}

// =========================================================
// EVENT BINDINGS
// =========================================================
function bindEvents() {
  el.navAuthBtn.addEventListener("click", handleGetStartedClick);
  el.navGetStartedBtn.addEventListener("click", handleGetStartedClick);
  el.heroGetStartedBtn.addEventListener("click", handleGetStartedClick);
  el.bottomGetStartedBtn.addEventListener("click", handleGetStartedClick);
  el.brandHomeBtn.addEventListener("click", openLandingPage);
  el.mobileBackHomeBtn.addEventListener("click", openLandingPage);

  el.closeAuthModalBtn.addEventListener("click", closeAuthModal);
  el.authBackdrop.addEventListener("click", closeAuthModal);
  el.googleLoginBtn.addEventListener("click", handleGoogleLogin);
  el.tabSignIn.addEventListener("click", () => setAuthMode("signin"));
  el.tabSignUp.addEventListener("click", () => setAuthMode("signup"));
  el.emailAuthForm.addEventListener("submit", handleEmailAuthSubmit);
  el.signOutBtn.addEventListener("click", handleSignOut);
  el.settingsSignOutBtn.addEventListener("click", handleSignOut);

  el.navItems.forEach((btn) => {
    btn.addEventListener("click", () => switchView(btn.dataset.view));
  });
  el.collapseSidebarBtn.addEventListener("click", () => {
    el.sidebar.classList.toggle("collapsed");
  });
  el.mobileMenuBtn.addEventListener("click", openMobileSidebar);
  el.sidebarBackdrop.addEventListener("click", closeMobileSidebar);

  // New Document
  el.formatCards.forEach((card) => {
    card.addEventListener("click", () => setSelectedFormat(card.dataset.format));
  });
  el.formatSelect.addEventListener("change", (e) => setSelectedFormat(e.target.value));

  el.tryChips.forEach((chip) => {
    chip.addEventListener("click", () => {
      if (chip.dataset.format) setSelectedFormat(chip.dataset.format);
      el.promptInput.value = chip.dataset.prompt || "";
      el.promptInput.focus();
    });
  });

  el.generateForm.addEventListener("submit", handleGenerateSubmit);
  el.promptInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      handleGenerateSubmit();
    }
  });

  // Create from Template
  el.tplBrowseBtn.addEventListener("click", (e) => {
    e.stopPropagation();
    el.tplFileInput.click();
  });
  el.tplReplaceBtn.addEventListener("click", () => el.tplFileInput.click());
  el.tplRemoveBtn.addEventListener("click", clearUploadedTemplate);
  el.tplDropzone.addEventListener("click", () => el.tplFileInput.click());
  el.tplDropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      el.tplFileInput.click();
    }
  });
  el.tplDropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    el.tplDropzone.classList.add("drag-over");
  });
  el.tplDropzone.addEventListener("dragleave", () => {
    el.tplDropzone.classList.remove("drag-over");
  });
  el.tplDropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    el.tplDropzone.classList.remove("drag-over");
    const dropped = e.dataTransfer?.files?.[0];
    if (dropped) handleTemplateFileSelected(dropped);
  });
  el.tplFileInput.addEventListener("change", (e) => {
    const picked = e.target.files?.[0];
    if (picked) handleTemplateFileSelected(picked);
  });

  el.tplExampleChips.forEach((chip) => {
    chip.addEventListener("click", () => {
      el.tplInstructionsInput.value = chip.dataset.text || "";
      el.tplInstructionsInput.focus();
    });
  });

  el.tplGenerateForm.addEventListener("submit", handleTemplateGenerateSubmit);

  // History & Filters (clears both UI and Firestore for this user)
  el.clearRecentBtn.addEventListener("click", clearAllUserDocuments);
  el.settingsClearHistoryBtn.addEventListener("click", clearAllUserDocuments);

  el.filterPills.forEach((pill) => {
    pill.addEventListener("click", () => {
      state.activeFilter = pill.dataset.filter;
      el.filterPills.forEach((p) => p.classList.toggle("active", p === pill));
      renderAllLists();
    });
  });

  // Settings: Theme & Default Format
  el.themeLightBtn.addEventListener("click", () => applyTheme("light"));
  el.themeDarkBtn.addEventListener("click", () => applyTheme("dark"));
  el.defaultFormatSelect.addEventListener("change", (e) => {
    const fmt = (e.target.value || "pptx").toLowerCase();
    if (VALID_FORMATS.includes(fmt)) {
      state.defaultFormat = fmt;
      localStorage.setItem(STORAGE_KEYS.DEFAULT_FORMAT, fmt);
      setSelectedFormat(fmt);
    }
  });

  el.refreshHealthBtn.addEventListener("click", checkBackendHealth);
}

function init() {
  applyTheme(state.theme);
  el.defaultFormatSelect.value = state.defaultFormat;
  setSelectedFormat(state.selectedFormat);
  renderAllLists();
  bindEvents();
}

init();