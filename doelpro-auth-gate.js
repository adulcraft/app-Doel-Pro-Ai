(function () {
  "use strict";

  const SESSION_KEY = "doelpro_auth_session_v1";
  const LOCAL_USERS_KEY = "doelpro_local_demo_users_v1";
  const DEMO_MODE_KEY = "doelpro_demo_mode_v1";

  const DEFAULT_FIREBASE_CONFIG = {
    apiKey: "AIzaSyAtbj5jptFvtb2AwqZ9XekwMDjZKkNdTZA",
    authDomain: "doelpro-studio-prod.firebaseapp.com",
    databaseURL: "https://doelpro-studio-prod-default-rtdb.asia-southeast1.firebasedatabase.app",
    projectId: "doelpro-studio-prod",
    storageBucket: "doelpro-studio-prod.firebasestorage.app",
    messagingSenderId: "780997268324",
    appId: "1:780997268324:web:e589ef9204f83651792071"
  };
  const rawCfg = window.DOELPRO_FIREBASE_CONFIG || {};
  const cfg = (rawCfg.apiKey && !String(rawCfg.apiKey).startsWith("ISI_")) ? rawCfg : DEFAULT_FIREBASE_CONFIG;
  const provider = window.DOELPRO_PROVIDER || {
    brand: "@doelcraft",
    whatsapp: "081298352951",
    whatsappIntl: "6281298352951"
  };

  function isFirebaseConfigured() {
    return (
      cfg.apiKey &&
      cfg.databaseURL &&
      !String(cfg.apiKey).startsWith("ISI_") &&
      !String(cfg.databaseURL).includes("ISI_PROJECT_ID")
    );
  }

  function todayISO() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
  }

  function formatDateID(iso) {
    if (!iso) return "-";
    const [y, m, d] = String(iso).split("-");
    if (!y || !m || !d) return iso;
    return `${d}/${m}/${y}`;
  }

  function saveSession(session) {
    try {
      localStorage.setItem(SESSION_KEY, JSON.stringify(session));
    } catch (_) {}
  }

  function loadSession() {
    try {
      const raw = localStorage.getItem(SESSION_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch (_) {
      return null;
    }
  }

  function clearSession() {
    try {
      localStorage.removeItem(SESSION_KEY);
      sessionStorage.removeItem(DEMO_MODE_KEY);
    } catch (_) {}
  }

  function isDemoMode() {
    try {
      return sessionStorage.getItem(DEMO_MODE_KEY) === "1";
    } catch (_) {
      return false;
    }
  }

  function dbBase() {
    return String(cfg.databaseURL || "").replace(/\/+$/, "");
  }

  async function firebaseSignIn(email, password) {
    const url = `https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=${encodeURIComponent(cfg.apiKey)}`;
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ email, password, returnSecureToken: true })
    });
    const data = await res.json();
    if (!res.ok) {
      throw new Error(mapAuthError(data?.error?.message));
    }
    return data;
  }

  async function firebaseSignUp(email, password) {
    const url = `https://identitytoolkit.googleapis.com/v1/accounts:signUp?key=${encodeURIComponent(cfg.apiKey)}`;
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ email, password, returnSecureToken: true })
    });
    const data = await res.json();
    if (!res.ok) {
      throw new Error(mapAuthError(data?.error?.message));
    }
    return data;
  }

  async function firebaseRefreshToken(refreshToken) {
    const url = `https://securetoken.googleapis.com/v1/token?key=${encodeURIComponent(cfg.apiKey)}`;
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: `grant_type=refresh_token&refresh_token=${encodeURIComponent(refreshToken)}`
    });
    const data = await res.json();
    if (!res.ok) {
      throw new Error("Sesi berakhir, silakan login ulang.");
    }
    return {
      idToken: data.id_token,
      refreshToken: data.refresh_token,
      localId: data.user_id
    };
  }

  async function firebaseResetPassword(email) {
    const url = `https://identitytoolkit.googleapis.com/v1/accounts:sendOobCode?key=${encodeURIComponent(cfg.apiKey)}`;
    const res = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ requestType: "PASSWORD_RESET", email })
    });
    const data = await res.json();
    if (!res.ok) {
      throw new Error(mapAuthError(data?.error?.message));
    }
    return true;
  }

  async function firebaseGetUserProfile(uid, idToken) {
    const url = `${dbBase()}/users/${encodeURIComponent(uid)}.json?auth=${encodeURIComponent(idToken)}`;
    const res = await fetch(url);
    if (!res.ok) throw new Error("Gagal membaca status akun.");
    return await res.json();
  }

  async function firebaseCreateUserProfile(uid, idToken, profile) {
    const url = `${dbBase()}/users/${encodeURIComponent(uid)}.json?auth=${encodeURIComponent(idToken)}`;
    const res = await fetch(url, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(profile)
    });
    if (!res.ok) throw new Error("Gagal menyimpan profil pengguna.");
    return await res.json();
  }

  function mapAuthError(code) {
    const c = String(code || "");
    if (c.includes("INVALID_LOGIN_CREDENTIALS") || c.includes("EMAIL_NOT_FOUND") || c.includes("INVALID_PASSWORD")) {
      return "Email atau kata sandi salah.";
    }
    if (c.includes("EMAIL_EXISTS")) return "Email ini sudah terdaftar. Silakan masuk di tab Login.";
    if (c.includes("INVALID_EMAIL")) return "Format alamat email tidak valid.";
    if (c.includes("WEAK_PASSWORD")) return "Kata sandi minimal 6 karakter.";
    if (c.includes("TOO_MANY_ATTEMPTS")) return "Terlalu banyak percobaan. Tunggu sebentar lalu coba lagi.";
    if (c.includes("USER_DISABLED")) return "Akun ini telah dinonaktifkan oleh Admin.";
    return "Gagal terhubung: " + (c || "Periksa koneksi internet Anda.");
  }

  function isProfileActive(profile) {
    if (!profile) return { ok: false, reason: "Profil akun belum ditemukan. Hubungi Admin." };
    if (profile.status === "pending") {
      return { ok: false, reason: "Akun Anda masih menunggu aktivasi oleh Super Admin." };
    }
    if (profile.status_aktif === false || profile.status === "nonaktif") {
      return { ok: false, reason: "Akun Anda sedang dinonaktifkan oleh Super Admin." };
    }
    if (profile.masa_berlaku && profile.masa_berlaku < todayISO()) {
      return { ok: false, reason: `Masa aktif akun telah berakhir pada ${formatDateID(profile.masa_berlaku)}.` };
    }
    return { ok: true };
  }

  function waUrl(message) {
    return `https://wa.me/${provider.whatsappIntl}?text=${encodeURIComponent(message)}`;
  }

  function injectStyles() {
    if (document.getElementById("doelpro-auth-style")) return;
    const style = document.createElement("style");
    style.id = "doelpro-auth-style";
    style.textContent = `
      #dp-auth-overlay, #dp-auth-overlay * {
        box-sizing: border-box;
      }
      #dp-auth-overlay {
        position: fixed;
        inset: 0;
        z-index: 99999;
        display: flex;
        align-items: center;
        justify-content: center;
        padding: 16px 14px;
        background:
          radial-gradient(circle at top right, rgba(212, 175, 55, 0.16), transparent 45%),
          radial-gradient(circle at bottom left, rgba(61, 82, 42, 0.35), transparent 50%),
          linear-gradient(145deg, #0d140a 0%, #172212 52%, #11190e 100%);
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
        overflow-y: auto;
      }
      .dp-card {
        width: 100%;
        max-width: min(400px, calc(100vw - 28px));
        background: rgba(20, 29, 16, 0.96);
        border: 1px solid rgba(212, 175, 55, 0.45);
        border-radius: 18px;
        box-shadow: 0 24px 60px rgba(0, 0, 0, 0.55);
        overflow: hidden;
        color: #f3f4ed;
        margin: auto;
      }
      .dp-head {
        padding: 22px 22px 16px;
        text-align: center;
        border-bottom: 1px solid rgba(212, 175, 55, 0.2);
        background: linear-gradient(180deg, rgba(212,175,55,0.10), transparent);
      }
      .dp-logo {
        width: 60px;
        height: 60px;
        border-radius: 50%;
        object-fit: cover;
        border: 2px solid #d4af37;
        margin: 0 auto 10px;
        display: block;
        background: #111;
      }
      .dp-title {
        font-size: 20px;
        font-weight: 800;
        letter-spacing: -0.02em;
        margin: 0;
        color: #fff;
      }
      .dp-sub {
        margin: 4px 0 0;
        font-size: 12px;
        color: #cbd5c0;
      }
      .dp-tabs {
        display: grid;
        grid-template-columns: 1fr 1fr;
        gap: 6px;
        padding: 14px 20px 0;
      }
      .dp-tab {
        border: 1px solid rgba(212, 175, 55, 0.25);
        background: rgba(0, 0, 0, 0.25);
        color: #cbd5c0;
        font-weight: 700;
        font-size: 13px;
        padding: 9px;
        border-radius: 10px;
        cursor: pointer;
        transition: all 0.15s ease;
      }
      .dp-tab.active {
        background: #d4af37;
        color: #131c0e;
        border-color: #d4af37;
      }
      .dp-body {
        padding: 16px 20px 20px;
      }
      .dp-field {
        margin-bottom: 11px;
      }
      .dp-label {
        display: block;
        font-size: 11px;
        font-weight: 700;
        color: #e2e8d9;
        margin-bottom: 5px;
      }
      .dp-input {
        width: 100%;
        box-sizing: border-box;
        padding: 10px 12px;
        border-radius: 10px;
        border: 1px solid rgba(212, 175, 55, 0.28);
        background: rgba(8, 12, 6, 0.72);
        color: #fff;
        font-size: 13.5px;
        outline: none;
      }
      .dp-input:focus {
        border-color: #d4af37;
        box-shadow: 0 0 0 2px rgba(212, 175, 55, 0.18);
      }
      .dp-btn {
        width: 100%;
        border: none;
        border-radius: 11px;
        padding: 11px 14px;
        font-size: 14px;
        font-weight: 800;
        cursor: pointer;
        transition: transform 0.08s ease, opacity 0.15s ease;
      }
      .dp-btn:active { transform: scale(0.99); }
      .dp-btn-gold {
        background: linear-gradient(135deg, #e5c358, #c79f28);
        color: #131c0e;
        margin-top: 6px;
      }
      .dp-btn-ghost {
        background: rgba(255,255,255,0.06);
        color: #e5e9de;
        border: 1px solid rgba(255,255,255,0.16);
        margin-top: 8px;
        font-size: 12.5px;
        font-weight: 700;
      }
      .dp-btn-wa {
        background: #16a34a;
        color: #fff;
        margin-top: 8px;
        font-size: 12.5px;
        font-weight: 700;
        display: inline-block;
        text-align: center;
        text-decoration: none;
        box-sizing: border-box;
      }
      .dp-alert {
        padding: 10px 12px;
        border-radius: 10px;
        font-size: 12px;
        line-height: 1.45;
        margin-bottom: 12px;
        display: none;
      }
      .dp-alert.error {
        display: block;
        background: rgba(220, 38, 38, 0.18);
        border: 1px solid rgba(248, 113, 113, 0.45);
        color: #fecaca;
      }
      .dp-alert.ok {
        display: block;
        background: rgba(22, 163, 74, 0.18);
        border: 1px solid rgba(74, 222, 128, 0.45);
        color: #bbf7d0;
      }
      .dp-alert.warn {
        display: block;
        background: rgba(217, 119, 6, 0.2);
        border: 1px solid rgba(251, 191, 36, 0.45);
        color: #fde68a;
      }
      .dp-row-link {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-top: 8px;
        font-size: 11.5px;
      }
      .dp-link {
        color: #e5c358;
        background: none;
        border: none;
        padding: 0;
        cursor: pointer;
        font-size: 11.5px;
        text-decoration: underline;
      }
      .dp-foot {
        padding: 12px 18px 16px;
        text-align: center;
        border-top: 1px solid rgba(212, 175, 55, 0.16);
        font-size: 11px;
        color: #a8b59a;
      }
      .dp-badge-mode {
        display: inline-block;
        margin-top: 6px;
        padding: 3px 9px;
        border-radius: 999px;
        font-size: 10px;
        font-weight: 700;
        background: rgba(212, 175, 55, 0.15);
        color: #f3d778;
        border: 1px solid rgba(212, 175, 55, 0.35);
      }
      
      .dp-pw-wrap {
        position: relative;
        display: flex;
        align-items: center;
      }
      .dp-pw-wrap .dp-input {
        padding-right: 40px;
      }
      .dp-eye-btn {
        position: absolute;
        right: 8px;
        top: 50%;
        transform: translateY(-50%);
        background: none;
        border: none;
        color: #cbd5c0;
        cursor: pointer;
        padding: 4px;
        display: flex;
        align-items: center;
        justify-content: center;
      }
      .dp-eye-btn:hover { color: #e5c358; }

      #dp-account-pill {
        position: fixed;
        right: 12px;
        bottom: 12px;
        z-index: 9990;
        display: flex;
        align-items: center;
        gap: 8px;
        padding: 6px 10px;
        border-radius: 999px;
        background: rgba(19, 28, 14, 0.94);
        border: 1px solid rgba(212, 175, 55, 0.55);
        color: #f5f5ef;
        font-size: 11.5px;
        font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
        box-shadow: 0 8px 24px rgba(0,0,0,0.35);
      }
      #dp-account-pill button {
        border: none;
        background: #d4af37;
        color: #131c0e;
        font-weight: 800;
        font-size: 10.5px;
        padding: 4px 8px;
        border-radius: 999px;
        cursor: pointer;
      }
    `;
    document.head.appendChild(style);
  }

  function removeOverlay() {
    const el = document.getElementById("dp-auth-overlay");
    if (el) el.remove();
  }

  function showAccountPill(label) {
    const old = document.getElementById("dp-account-pill");
    if (old) old.remove();
    const pill = document.createElement("div");
    pill.id = "dp-account-pill";
    const span = document.createElement("span");
    span.textContent = label;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.textContent = "Keluar";
    btn.addEventListener("click", () => {
      clearSession();
      pill.remove();
      renderGate();
    });
    pill.appendChild(span);
    pill.appendChild(btn);
    document.body.appendChild(pill);
  }

  function renderGate(initialAlert) {
    injectStyles();
    removeOverlay();

    const firebaseReady = isFirebaseConfigured();
    const wrap = document.createElement("div");
    wrap.id = "dp-auth-overlay";
    wrap.innerHTML = `
      <div class="dp-card">
        <div class="dp-head">
          <img src="icon.png" alt="@doelPro Studio" class="dp-logo" onerror="this.style.display='none'">
          <h2 class="dp-title">@doelPro Studio</h2>
          <p class="dp-sub">Masuk atau daftar akun untuk mengakses studio</p>
          ${firebaseReady ? "" : `<span class="dp-badge-mode">Mode Pratinjau Lokal (Firebase belum dihubungkan)</span>`}
        </div>

        <div class="dp-tabs">
          <button type="button" class="dp-tab active" id="dpTabLogin">Masuk</button>
          <button type="button" class="dp-tab" id="dpTabSignup">Daftar Akun</button>
        </div>

        <div class="dp-body">
          <div id="dpAlert" class="dp-alert"></div>

          <form id="dpLoginForm">
            <div class="dp-field">
              <label class="dp-label">Email</label>
              <input type="email" id="dpLoginEmail" class="dp-input" placeholder="nama@email.com" required autocomplete="email">
            </div>
            <div class="dp-field">
              <label class="dp-label">Kata Sandi</label>
              <div class="dp-pw-wrap"><input type="password" id="dpLoginPass" class="dp-input" placeholder="Minimal 6 karakter" required autocomplete="current-password"><button type="button" class="dp-eye-btn" data-toggle-pw="dpLoginPass" aria-label="Tampilkan sandi"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg></button></div>
            </div>
            <button type="submit" id="dpLoginBtn" class="dp-btn dp-btn-gold">Masuk ke Studio</button>
            <div class="dp-row-link">
              <button type="button" id="dpForgotBtn" class="dp-link">Lupa kata sandi?</button>
              <button type="button" id="dpGoSignup" class="dp-link">Belum punya akun?</button>
            </div>
          </form>

          <form id="dpSignupForm" style="display:none;">
            <div class="dp-field">
              <label class="dp-label">Nama Lengkap</label>
              <input type="text" id="dpSignupName" class="dp-input" placeholder="Nama Anda" required>
            </div>
            <div class="dp-field">
              <label class="dp-label">Nomor WhatsApp</label>
              <input type="tel" id="dpSignupWa" class="dp-input" placeholder="0812xxxxxxxx" required>
            </div>
            <div class="dp-field">
              <label class="dp-label">Email</label>
              <input type="email" id="dpSignupEmail" class="dp-input" placeholder="nama@email.com" required autocomplete="email">
            </div>
            <div class="dp-field">
              <label class="dp-label">Kata Sandi</label>
              <div class="dp-pw-wrap"><input type="password" id="dpSignupPass" class="dp-input" placeholder="Minimal 6 karakter" minlength="6" required autocomplete="new-password"><button type="button" class="dp-eye-btn" data-toggle-pw="dpSignupPass" aria-label="Tampilkan sandi"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg></button></div>
            </div>
            <div class="dp-field">
              <label class="dp-label">Ulangi Kata Sandi</label>
              <div class="dp-pw-wrap"><input type="password" id="dpSignupPass2" class="dp-input" placeholder="Ulangi kata sandi" minlength="6" required autocomplete="new-password"><button type="button" class="dp-eye-btn" data-toggle-pw="dpSignupPass2" aria-label="Tampilkan sandi"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg></button></div>
            </div>
            <button type="submit" id="dpSignupBtn" class="dp-btn dp-btn-gold">Daftar Akun Baru</button>
          </form>

          <button type="button" id="dpDemoBtn" class="dp-btn dp-btn-ghost">Coba Mode Demo (Lihat Fitur)</button>
          <a id="dpWaBtn" class="dp-btn dp-btn-wa" href="${waUrl("Halo @doelcraft, saya ingin aktivasi akun @doelPro Studio.")}" target="_blank" rel="noopener">
            Hubungi Layanan Aktivasi (WA ${provider.whatsapp})
          </a>
        </div>

        <div class="dp-foot">
          Penyedia Layanan : ${provider.whatsapp} | ${provider.brand}
        </div>
      </div>
    `;
    document.body.appendChild(wrap);

    const alertEl = wrap.querySelector("#dpAlert");
    const tabLogin = wrap.querySelector("#dpTabLogin");
    const tabSignup = wrap.querySelector("#dpTabSignup");
    const loginForm = wrap.querySelector("#dpLoginForm");
    const signupForm = wrap.querySelector("#dpSignupForm");

    function setAlert(type, msg) {
      alertEl.className = "dp-alert " + (type || "");
      alertEl.textContent = msg || "";
      if (!msg) alertEl.style.display = "none";
      else alertEl.style.display = "block";
    }

    function switchMode(mode) {
      const isLogin = mode === "login";
      tabLogin.classList.toggle("active", isLogin);
      tabSignup.classList.toggle("active", !isLogin);
      loginForm.style.display = isLogin ? "block" : "none";
      signupForm.style.display = isLogin ? "none" : "block";
      setAlert("", "");
    }

    if (initialAlert) setAlert(initialAlert.type, initialAlert.msg);

    
    const EYE_OPEN = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z"/><circle cx="12" cy="12" r="3"/></svg>';
    const EYE_OFF = '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9.88 9.88a3 3 0 1 0 4.24 4.24"/><path d="M10.73 5.08A10.43 10.43 0 0 1 12 5c7 0 10 7 10 7a13.16 13.16 0 0 1-1.67 2.68"/><path d="M6.61 6.61A13.526 13.526 0 0 0 2 12s3 7 10 7a9.74 9.74 0 0 0 5.39-1.61"/><line x1="2" x2="22" y1="2" y2="22"/></svg>';
    wrap.querySelectorAll('.dp-eye-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        const target = wrap.querySelector('#' + btn.getAttribute('data-toggle-pw'));
        if (!target) return;
        const show = target.type === 'password';
        target.type = show ? 'text' : 'password';
        btn.innerHTML = show ? EYE_OFF : EYE_OPEN;
      });
    });

    tabLogin.addEventListener("click", () => switchMode("login"));
    tabSignup.addEventListener("click", () => switchMode("signup"));
    wrap.querySelector("#dpGoSignup").addEventListener("click", () => switchMode("signup"));

    wrap.querySelector("#dpDemoBtn").addEventListener("click", () => {
      try { sessionStorage.setItem(DEMO_MODE_KEY, "1"); } catch (_) {}
      removeOverlay();
      showAccountPill("Mode Demo");
      applyDemoRestrictions();
    });

    wrap.querySelector("#dpForgotBtn").addEventListener("click", async () => {
      const email = wrap.querySelector("#dpLoginEmail").value.trim();
      if (!email) {
        setAlert("warn", "Masukkan alamat email Anda terlebih dahulu, lalu tekan Lupa kata sandi.");
        return;
      }
      if (!firebaseReady) {
        setAlert("warn", "Hubungkan Firebase di firebase-config.js untuk mengaktifkan reset kata sandi email.");
        return;
      }
      try {
        await firebaseResetPassword(email);
        setAlert("ok", `Link reset kata sandi telah dikirim ke ${email}.`);
      } catch (err) {
        setAlert("error", err.message);
      }
    });

    loginForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const email = wrap.querySelector("#dpLoginEmail").value.trim().toLowerCase();
      const pass = wrap.querySelector("#dpLoginPass").value;
      const btn = wrap.querySelector("#dpLoginBtn");
      btn.disabled = true;
      btn.textContent = "Memeriksa akun...";
      setAlert("", "");

      try {
        if (!firebaseReady) {
          const users = JSON.parse(localStorage.getItem(LOCAL_USERS_KEY) || "[]");
          const found = users.find((u) => u.email === email && u.pass === pass);
          if (!found) throw new Error("Email/sandi belum terdaftar di pratinjau lokal. Silakan tab Daftar Akun.");
          saveSession({ uid: "local", email: found.email, nama: found.nama, mode: "local" });
          removeOverlay();
          showAccountPill(found.nama || found.email);
          return;
        }

        const auth = await firebaseSignIn(email, pass);
        const profile = await firebaseGetUserProfile(auth.localId, auth.idToken);
        const check = isProfileActive(profile);
        if (!check.ok) {
          wrap.querySelector("#dpWaBtn").href = waUrl(
            `Halo @doelcraft, mohon aktivasi akun @doelPro Studio saya.\nEmail: ${email}\nNama: ${profile?.nama || "-"}`
          );
          setAlert("warn", check.reason);
          return;
        }

        saveSession({
          uid: auth.localId,
          email: auth.email,
          nama: profile.nama || auth.email,
          idToken: auth.idToken,
          refreshToken: auth.refreshToken,
          masa_berlaku: profile.masa_berlaku || ""
        });
        removeOverlay();
        showAccountPill(profile.nama || auth.email);
      } catch (err) {
        setAlert("error", err.message);
      } finally {
        btn.disabled = false;
        btn.textContent = "Masuk ke Studio";
      }
    });

    signupForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const nama = wrap.querySelector("#dpSignupName").value.trim();
      const wa = wrap.querySelector("#dpSignupWa").value.trim();
      const email = wrap.querySelector("#dpSignupEmail").value.trim().toLowerCase();
      const pass = wrap.querySelector("#dpSignupPass").value;
      const pass2 = wrap.querySelector("#dpSignupPass2").value;
      const btn = wrap.querySelector("#dpSignupBtn");

      if (pass !== pass2) {
        setAlert("error", "Konfirmasi kata sandi tidak sama.");
        return;
      }

      btn.disabled = true;
      btn.textContent = "Mendaftarkan...";
      setAlert("", "");

      try {
        if (!firebaseReady) {
          const users = JSON.parse(localStorage.getItem(LOCAL_USERS_KEY) || "[]");
          if (users.some((u) => u.email === email)) throw new Error("Email ini sudah terdaftar.");
          users.push({ nama, wa, email, pass, createdAt: todayISO() });
          localStorage.setItem(LOCAL_USERS_KEY, JSON.stringify(users));
          switchMode("login");
          wrap.querySelector("#dpLoginEmail").value = email;
          setAlert("ok", "Pendaftaran lokal berhasil! Silakan masuk menggunakan akun yang baru dibuat.");
          return;
        }

        const auth = await firebaseSignUp(email, pass);
        const profile = {
          nama,
          whatsapp: wa,
          email,
          role: "user",
          status: "pending",
          status_aktif: false,
          masa_berlaku: "",
          dibuat_pada: new Date().toISOString()
        };
        await firebaseCreateUserProfile(auth.localId, auth.idToken, profile);
        wrap.querySelector("#dpWaBtn").href = waUrl(
          `Halo @doelcraft, saya baru daftar @doelPro Studio.\nNama: ${nama}\nEmail: ${email}\nWA: ${wa}\nMohon aktivasi akun saya.`
        );
        switchMode("login");
        wrap.querySelector("#dpLoginEmail").value = email;
        setAlert(
          "ok",
          "Pendaftaran berhasil! Akun Anda berstatus menunggu aktivasi. Tekan tombol WhatsApp di bawah untuk mempercepat aktivasi oleh Admin."
        );
      } catch (err) {
        setAlert("error", err.message);
      } finally {
        btn.disabled = false;
        btn.textContent = "Daftar Akun Baru";
      }
    });
  }


  /* ==================== PEMBATASAN MODE DEMO ==================== */
  let dpDemoGuardInstalled = false;

  function showDemoLockModal(featureName) {
    if (document.getElementById("dpDemoLockModal")) return;
    const modal = document.createElement("div");
    modal.id = "dpDemoLockModal";
    modal.style.cssText = "position:fixed;inset:0;z-index:2147483645;background:rgba(15,23,14,0.72);backdrop-filter:blur(4px);display:flex;align-items:center;justify-content:center;padding:16px;font-family:'Plus Jakarta Sans',system-ui,sans-serif;";
    modal.innerHTML = `
      <div style="background:#fffdf6;border:2px solid #d4af37;border-radius:18px;max-width:400px;width:100%;padding:22px;box-shadow:0 24px 60px rgba(0,0,0,0.45);text-align:center;">
        <div style="width:48px;height:48px;margin:0 auto 10px;border-radius:999px;background:#fef3c7;border:1.5px solid #d4af37;display:flex;align-items:center;justify-content:center;font-size:22px;">🔒</div>
        <h3 style="margin:0 0 6px;font-size:16px;font-weight:800;color:#1c2419;">Fitur Terkunci di Mode Demo</h3>
        <p style="margin:0 0 14px;font-size:12.5px;line-height:1.55;color:#475569;">
          <strong>${featureName || "Fitur ini"}</strong> tidak dapat digunakan pada <strong>Mode Demo</strong>.<br>
          Ekspor Word/PDF/PPT, Cetak, Salin dokumen, Foto/Scan KTP, Arsip, dan AI Gemini hanya tersedia untuk akun yang sudah diaktivasi.
        </p>
        <div style="display:flex;flex-direction:column;gap:8px;">
          <a href="https://wa.me/6281298352951?text=Halo%20Admin%20%40doelPro%20Studio%2C%20saya%20ingin%20aktivasi%20akun." target="_blank" rel="noopener" style="display:block;padding:10px 14px;border-radius:11px;background:#27351e;color:#f6e27a;font-size:12.5px;font-weight:800;text-decoration:none;">Hubungi Aktivasi (WA 081298352951)</a>
          <button type="button" id="dpDemoGoLogin" style="padding:10px 14px;border-radius:11px;background:#f4f3ec;border:1px solid #d6d3c4;color:#1c2419;font-size:12px;font-weight:700;cursor:pointer;">Masuk / Daftar Akun Teraktivasi</button>
          <button type="button" id="dpDemoCloseLock" style="padding:7px 14px;border-radius:10px;background:transparent;border:none;color:#64748b;font-size:11.5px;font-weight:600;cursor:pointer;">Tutup &amp; Lanjut Lihat Fitur</button>
        </div>
      </div>`;
    document.body.appendChild(modal);
    modal.addEventListener("click", (e) => { if (e.target === modal) modal.remove(); });
    modal.querySelector("#dpDemoCloseLock").addEventListener("click", () => modal.remove());
    modal.querySelector("#dpDemoGoLogin").addEventListener("click", () => {
      modal.remove();
      try { sessionStorage.removeItem(DEMO_MODE_KEY); } catch (_) {}
      location.reload();
    });
  }

  function applyDemoRestrictions() {
    if (!isDemoMode() || dpDemoGuardInstalled) return;
    dpDemoGuardInstalled = true;

    const st = document.createElement("style");
    st.id = "dpDemoStyle";
    st.textContent = `
      #legalPrintArea, #printArea, #bundlePrintArea, #proposalPreviewSheet {
        position: relative !important;
        overflow: hidden !important;
        user-select: none !important;
        -webkit-user-select: none !important;
      }
      #legalPrintArea::after, #printArea::after, #bundlePrintArea::after, #proposalPreviewSheet::after {
        content: "MODE DEMO\\A @doelPro Studio\\A Aktivasi: 0812-9835-2951";
        white-space: pre-line;
        position: absolute;
        top: 50%;
        left: 50%;
        width: 88%;
        max-width: 460px;
        text-align: center;
        font-family: 'Plus Jakarta Sans', Arial, sans-serif;
        font-size: clamp(14px, 4.2vw, 24px);
        line-height: 1.45;
        font-weight: 900;
        letter-spacing: 0.06em;
        color: rgba(153, 27, 27, 0.16);
        transform: translate(-50%, -50%) rotate(-24deg);
        box-sizing: border-box;
        pointer-events: none !important;
        z-index: 20;
      }
      #dpDemoBanner {
        position: sticky;
        top: 0;
        z-index: 9000;
        background: linear-gradient(135deg, #6b151a 0%, #831c23 100%);
        color: #fff8eb;
        font-family: 'Plus Jakarta Sans', system-ui, sans-serif;
        font-size: 12.5px;
        line-height: 1.45;
        letter-spacing: 0.015em;
        font-weight: 600;
        text-align: center;
        padding: 10px 16px;
        display: flex;
        flex-wrap: wrap;
        align-items: center;
        justify-content: center;
        gap: 8px 12px;
        border-bottom: 2px solid #d4af37;
        box-shadow: 0 3px 12px rgba(0, 0, 0, 0.22);
      }
      #dpDemoBanner span {
        text-align: center;
        max-width: 680px;
      }
      #dpDemoBanner strong {
        color: #f6e27a;
        font-weight: 800;
      }
      #dpDemoBanner a {
        background: linear-gradient(135deg, #f6e27a 0%, #d4af37 100%);
        color: #161f12;
        padding: 6px 16px;
        border-radius: 999px;
        text-decoration: none;
        font-weight: 800;
        font-size: 12px;
        letter-spacing: 0.02em;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.25);
        white-space: nowrap;
      }
      @media print {
        body * { display: none !important; }
        body::after {
          display: block !important;
          content: "Cetak tidak tersedia di Mode Demo @doelPro Studio. Aktivasi: WA 081298352951";
          font-size: 20px; font-weight: bold; padding: 40px; text-align: center;
        }
      }
    `;
    document.head.appendChild(st);

    if (!document.getElementById("dpDemoBanner")) {
      const bn = document.createElement("div");
      bn.id = "dpDemoBanner";
      bn.innerHTML = `<span>🔒 <strong>Mode Demo (Lihat Fitur)</strong> — Ekspor Word/PDF/PPT, Cetak, Salin, Scan KTP, Arsip &amp; AI dikunci.</span><a href="https://wa.me/6281298352951?text=Halo%20Admin%20%40doelPro%20Studio%2C%20saya%20ingin%20aktivasi%20akun." target="_blank" rel="noopener">Aktivasi Sekarang</a>`;
      document.body.insertBefore(bn, document.body.firstChild);
    }

    ["printArea", "legalPrintArea", "bundlePrintArea", "proposalPreviewSheet"].forEach(id => {
      const el = document.getElementById(id);
      if (el) el.setAttribute("contenteditable", "false");
    });

    ["copy", "cut", "contextmenu"].forEach(evt => {
      document.addEventListener(evt, (e) => {
        if (!isDemoMode()) return;
        const inSheet = e.target && e.target.closest && e.target.closest("#legalPrintArea, #printArea, #bundlePrintArea, #proposalPreviewSheet");
        if (inSheet) {
          e.preventDefault();
          e.stopPropagation();
          showDemoLockModal("Salin teks dokumen");
        }
      }, true);
    });

    const _origPrint = window.print;
    window.print = function () {
      if (isDemoMode()) {
        showDemoLockModal("Cetak dokumen");
        return;
      }
      return _origPrint.apply(window, arguments);
    };

    const blockedRe = /\b(word|pdf|ppt|cetak|print|salin|copy|arsipkan|gabungkan|sempurnakan ai|proses dengan ai|analisis ai|foto\s*\/\s*scan ktp|scan ktp|ai engine|ai aktif)\b/i;
    const blockedOnclickRe = /export|buildRealDocx|print\b|copy|openPptModal|saveBundleToArchive|mergeBundleToPreview|enhanceLegalWithAI|openAiModal|scanKtpToParty|analyzeLegalRefDocs/i;

    document.addEventListener("click", (e) => {
      if (!isDemoMode()) return;
      if (e.target && e.target.closest && (e.target.closest("#dpDemoLockModal") || e.target.closest("#dpDemoBanner") || e.target.closest("#dpAccountPill"))) return;
      const el = e.target && e.target.closest ? e.target.closest("button, a, label") : null;
      if (!el) return;
      const txt = (el.textContent || "").trim();
      const oc = el.getAttribute("onclick") || "";
      const hasKtpInput = el.querySelector && el.querySelector('input[onchange*="scanKtpToParty"]');
      if (hasKtpInput || blockedRe.test(txt) || blockedOnclickRe.test(oc)) {
        e.preventDefault();
        e.stopPropagation();
        e.stopImmediatePropagation();
        showDemoLockModal(hasKtpInput ? "Foto / Scan KTP" : (txt.slice(0, 40) || "Fitur ini"));
      }
    }, true);

    document.addEventListener("change", (e) => {
      if (!isDemoMode()) return;
      const oc = (e.target && e.target.getAttribute && e.target.getAttribute("onchange")) || "";
      if (/scanKtpToParty|handleBundleFiles|handleLegalRefFiles/i.test(oc)) {
        e.preventDefault();
        e.stopPropagation();
        e.target.value = "";
        showDemoLockModal("Upload / Scan Dokumen");
      }
    }, true);
  }

  async function boot() {
    if (isDemoMode()) {
      injectStyles();
      showAccountPill("Mode Demo");
      applyDemoRestrictions();
      return;
    }

    const session = loadSession();
    if (!session) {
      renderGate();
      return;
    }

    if (!isFirebaseConfigured()) {
      injectStyles();
      showAccountPill(session.nama || session.email);
      return;
    }

    // Re-validasi status akun di latar belakang
    try {
      let idToken = session.idToken;
      let refreshToken = session.refreshToken;
      let profile = null;

      try {
        profile = await firebaseGetUserProfile(session.uid, idToken);
      } catch (_) {
        const refreshed = await firebaseRefreshToken(refreshToken);
        idToken = refreshed.idToken;
        refreshToken = refreshed.refreshToken;
        profile = await firebaseGetUserProfile(session.uid, idToken);
      }

      const check = isProfileActive(profile);
      if (!check.ok) {
        clearSession();
        renderGate({ type: "warn", msg: check.reason });
        return;
      }

      saveSession({
        ...session,
        nama: profile.nama || session.email,
        idToken,
        refreshToken,
        masa_berlaku: profile.masa_berlaku || ""
      });
      injectStyles();
      showAccountPill(profile.nama || session.email);
    } catch (_) {
      clearSession();
      renderGate({ type: "warn", msg: "Sesi berakhir. Silakan login kembali." });
    }
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", boot);
  } else {
    boot();
  }
})();
