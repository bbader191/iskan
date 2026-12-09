[index.html](https://github.com/user-attachments/files/36079705/index.html)
<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="theme-color" content="#0a2540">
<title>نظام أمناء العمائر</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Tajawal:wght@400;500;700;900&family=Reem+Kufi:wght@500;700&display=swap" rel="stylesheet">
<script src="https://cdn.sheetjs.com/xlsx-0.20.1/package/dist/xlsx.full.min.js"></script>
<script src="https://cdn.jsdelivr.net/npm/@emailjs/browser@4.3.3/dist/email.min.js"></script>
<style>
* { margin: 0; padding: 0; box-sizing: border-box; -webkit-tap-highlight-color: transparent; }
:root {
  --navy-deep: #0a2540; --navy: #1a3a5c; --navy-light: #2d5278;
  --gold: #d4a857; --gold-soft: #e8c989;
  --white: #ffffff; --gray-50: #f8fafc; --gray-100: #f1f5f9;
  --gray-200: #e2e8f0; --gray-400: #94a3b8; --gray-600: #475569; --gray-800: #1e293b;
  --green: #16a34a; --green-soft: #dcfce7;
  --red: #dc2626; --red-soft: #fee2e2;
  --orange: #ea580c; --orange-soft: #ffedd5;
  --blue: #2563eb; --blue-soft: #dbeafe;
  --shadow-sm: 0 1px 2px rgba(10,37,64,0.06);
  --shadow: 0 4px 12px rgba(10,37,64,0.08);
  --shadow-lg: 0 12px 32px rgba(10,37,64,0.12);
}
html, body { height: 100%; overscroll-behavior: none; }
body { font-family: 'Tajawal', sans-serif; background: var(--gray-50); color: var(--gray-800); font-size: 15px; line-height: 1.6; min-height: 100vh; }
.display-font { font-family: 'Reem Kufi', sans-serif; letter-spacing: -0.5px; }

.loading-screen { position: fixed; inset: 0; background: linear-gradient(135deg, var(--navy-deep), var(--navy)); display: flex; align-items: center; justify-content: center; z-index: 999; color: white; }
.loading-screen .spinner { width: 50px; height: 50px; border: 4px solid rgba(255,255,255,0.2); border-top-color: var(--gold); border-radius: 50%; animation: spin 1s linear infinite; margin-bottom: 16px; }
@keyframes spin { to { transform: rotate(360deg); } }
.loading-text { font-size: 15px; font-weight: 700; }

.login-screen { min-height: 100vh; background: linear-gradient(135deg, var(--navy-deep), var(--navy) 60%, var(--navy-light)); display: none; align-items: center; justify-content: center; padding: 20px; }
.login-screen.active { display: flex; }
.login-box { background: var(--white); border-radius: 24px; padding: 40px 28px; width: 100%; max-width: 420px; box-shadow: 0 20px 60px rgba(0,0,0,0.3); }
.logo-wrap { display: flex; flex-direction: column; align-items: center; margin-bottom: 32px; }
.logo-icon { width: 80px; height: 80px; background: linear-gradient(135deg, var(--navy-deep), var(--navy)); border-radius: 20px; display: flex; align-items: center; justify-content: center; margin-bottom: 16px; box-shadow: var(--shadow-lg); position: relative; }
.logo-icon::after { content: ''; position: absolute; inset: -3px; border: 2px solid var(--gold); border-radius: 23px; opacity: 0.4; }

.iskan-logo-big { display: flex; flex-direction: column; align-items: center; gap: 8px; }
.iskan-logo-icon { width: 90px; height: 90px; background: linear-gradient(135deg, #f7f3eb, #ffffff); border-radius: 24px; display: flex; align-items: center; justify-content: center; box-shadow: 0 8px 24px rgba(10,37,64,0.15); border: 2px solid var(--gold); }
.iskan-logo-text { font-size: 42px; font-weight: 900; color: var(--navy-deep); letter-spacing: 4px; margin-top: 8px; background: linear-gradient(135deg, var(--navy-deep), var(--gold)); -webkit-background-clip: text; -webkit-text-fill-color: transparent; background-clip: text; }
.iskan-logo-subtext { font-size: 11px; color: var(--gray-600); font-weight: 500; letter-spacing: 0.5px; }
.brand-title { font-size: 26px; font-weight: 700; color: var(--navy-deep); margin-bottom: 4px; }
.brand-sub { font-size: 13px; color: var(--gray-600); font-weight: 500; }

.field { margin-bottom: 16px; }
.field label { display: block; font-size: 13px; font-weight: 700; color: var(--navy-deep); margin-bottom: 8px; }
.field input, .field select, .field textarea { width: 100%; padding: 14px 16px; border: 2px solid var(--gray-200); border-radius: 12px; font-size: 15px; font-family: inherit; background: var(--gray-50); transition: all 0.2s; }
.field input:focus, .field select:focus, .field textarea:focus { outline: none; border-color: var(--navy); background: var(--white); box-shadow: 0 0 0 4px rgba(26,58,92,0.08); }
.field input:disabled { background: var(--gray-100); color: var(--gray-400); }

.btn { width: 100%; padding: 14px; border: none; border-radius: 12px; font-size: 15px; font-weight: 700; font-family: inherit; cursor: pointer; transition: all 0.2s; display: flex; align-items: center; justify-content: center; gap: 8px; }
.btn-primary { background: linear-gradient(135deg, var(--navy-deep), var(--navy)); color: var(--white); box-shadow: var(--shadow); }
.btn-primary:active { transform: scale(0.98); }
.btn-primary:disabled { opacity: 0.6; cursor: not-allowed; }
.btn-ghost { background: var(--gray-100); color: var(--gray-800); }
.btn-success { background: var(--green-soft); color: var(--green); }

.hint { background: linear-gradient(135deg, #fef3c7, #fef9e7); border: 1px solid #fde68a; border-radius: 12px; padding: 12px 14px; font-size: 12px; color: #78350f; margin-top: 16px; line-height: 1.7; }
.hint b { color: #451a03; }

.app-screen { display: none; min-height: 100vh; padding-bottom: 90px; }
.app-screen.active { display: block; }

.top-bar { background: linear-gradient(135deg, var(--navy-deep), var(--navy)); color: var(--white); padding: 18px 20px; position: sticky; top: 0; z-index: 100; box-shadow: var(--shadow); }
.top-bar-content { display: flex; justify-content: space-between; align-items: center; max-width: 900px; margin: 0 auto; }
.user-info { display: flex; align-items: center; gap: 12px; }
.avatar { width: 44px; height: 44px; border-radius: 12px; background: linear-gradient(135deg, var(--gold), var(--gold-soft)); color: var(--navy-deep); display: flex; align-items: center; justify-content: center; font-weight: 900; font-size: 18px; }
.user-name { font-weight: 700; font-size: 15px; }
.user-role { font-size: 11px; opacity: 0.7; font-weight: 500; }
.logout-btn { background: rgba(255,255,255,0.1); border: none; color: white; width: 40px; height: 40px; border-radius: 10px; cursor: pointer; display: flex; align-items: center; justify-content: center; }

.container { max-width: 900px; margin: 0 auto; padding: 20px; }

.welcome-section { background: linear-gradient(135deg, var(--navy-deep), var(--navy)); color: white; border-radius: 20px; padding: 24px; margin-bottom: 20px; position: relative; overflow: hidden; }
.welcome-section::after { content: ''; position: absolute; top: -40px; left: -40px; width: 150px; height: 150px; border-radius: 50%; background: radial-gradient(circle, rgba(212,168,87,0.25), transparent 70%); }
.welcome-title { font-size: 13px; opacity: 0.7; margin-bottom: 6px; }
.welcome-name { font-size: 22px; font-weight: 700; margin-bottom: 4px; }
.welcome-date { font-size: 13px; opacity: 0.8; }

.stats-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 12px; margin-bottom: 24px; }
.stat-card { background: white; border-radius: 16px; padding: 18px; box-shadow: var(--shadow-sm); border: 1px solid var(--gray-200); }
.stat-icon { width: 40px; height: 40px; border-radius: 10px; display: flex; align-items: center; justify-content: center; margin-bottom: 12px; font-size: 18px; }
.stat-value { font-size: 24px; font-weight: 900; color: var(--navy-deep); margin-bottom: 2px; }
.stat-label { font-size: 12px; color: var(--gray-600); font-weight: 500; }

.section-title { display: flex; align-items: center; justify-content: space-between; margin: 24px 0 14px; }
.section-title h2 { font-size: 17px; font-weight: 700; color: var(--navy-deep); }

.action-card { background: white; border-radius: 16px; padding: 18px; margin-bottom: 12px; box-shadow: var(--shadow-sm); border: 1px solid var(--gray-200); display: flex; align-items: center; gap: 14px; cursor: pointer; transition: all 0.2s; }
.action-card:active { transform: scale(0.98); }
.action-card-icon { width: 48px; height: 48px; border-radius: 12px; display: flex; align-items: center; justify-content: center; flex-shrink: 0; font-size: 20px; }
.action-card-content { flex: 1; }
.action-card-title { font-size: 15px; font-weight: 700; color: var(--navy-deep); margin-bottom: 2px; }
.action-card-desc { font-size: 12px; color: var(--gray-600); }
.action-card-arrow { color: var(--gray-400); }

.bottom-nav { position: fixed; bottom: 0; left: 0; right: 0; background: white; border-top: 1px solid var(--gray-200); padding: 8px 0 12px; display: flex; justify-content: space-around; z-index: 99; box-shadow: 0 -4px 16px rgba(10,37,64,0.06); }
.nav-item { display: flex; flex-direction: column; align-items: center; gap: 4px; padding: 8px 12px; cursor: pointer; color: var(--gray-400); border: none; background: transparent; font-family: inherit; transition: color 0.2s; }
.nav-item.active { color: var(--navy-deep); }
.nav-item span { font-size: 11px; font-weight: 700; }

.page-title { font-size: 22px; font-weight: 700; color: var(--navy-deep); margin-bottom: 4px; }
.page-subtitle { font-size: 13px; color: var(--gray-600); margin-bottom: 20px; }

.type-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; }
.type-btn { background: white; border: 2px solid var(--gray-200); border-radius: 14px; padding: 16px 8px; cursor: pointer; transition: all 0.2s; font-family: inherit; text-align: center; }
.type-btn.selected { border-color: var(--navy); background: linear-gradient(135deg, #f0f7ff, #ffffff); }
.type-btn-icon { font-size: 26px; margin-bottom: 6px; }
.type-btn-label { font-size: 12px; font-weight: 700; color: var(--navy-deep); }

.severity-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; }
.sev-btn { padding: 10px; border: 2px solid transparent; border-radius: 10px; cursor: pointer; font-weight: 700; font-size: 13px; font-family: inherit; transition: all 0.2s; }
.sev-btn.low { background: var(--green-soft); color: var(--green); }
.sev-btn.med { background: var(--orange-soft); color: var(--orange); }
.sev-btn.high { background: var(--red-soft); color: var(--red); }
.sev-btn.selected { border-color: currentColor; transform: scale(1.05); }

.image-uploader { background: white; border: 2px dashed var(--gray-200); border-radius: 14px; padding: 24px; text-align: center; cursor: pointer; transition: all 0.2s; }
.image-uploader:hover { border-color: var(--navy); background: var(--gray-50); }
.image-uploader.has-image { padding: 8px; border-style: solid; }
.image-uploader img { max-width: 100%; max-height: 200px; border-radius: 10px; }
.image-uploader-icon { font-size: 32px; color: var(--gray-400); margin-bottom: 8px; }
.image-uploader-text { font-size: 13px; color: var(--gray-600); font-weight: 500; }

.search-bar { background: white; border-radius: 14px; padding: 4px 4px 4px 16px; margin-bottom: 16px; display: flex; align-items: center; gap: 8px; box-shadow: var(--shadow-sm); border: 1px solid var(--gray-200); }
.search-bar input { flex: 1; border: none; padding: 10px 0; font-size: 14px; font-family: inherit; background: transparent; outline: none; }
.search-bar button { background: var(--navy-deep); color: white; border: none; padding: 10px 18px; border-radius: 10px; font-family: inherit; font-weight: 700; font-size: 13px; cursor: pointer; }

.filter-tabs { display: flex; gap: 8px; margin-bottom: 16px; overflow-x: auto; padding-bottom: 4px; }
.filter-tab { padding: 8px 16px; border-radius: 100px; background: var(--gray-100); color: var(--gray-600); font-size: 13px; font-weight: 700; cursor: pointer; border: none; font-family: inherit; white-space: nowrap; transition: all 0.2s; }
.filter-tab.active { background: var(--navy-deep); color: white; }

.report-card { background: white; border-radius: 16px; padding: 16px; margin-bottom: 12px; box-shadow: var(--shadow-sm); border: 1px solid var(--gray-200); border-right: 4px solid var(--navy); }
.report-card.status-pending { border-right-color: var(--orange); }
.report-card.status-progress { border-right-color: var(--blue); }
.report-card.status-done { border-right-color: var(--green); }
.report-card.overdue { background: linear-gradient(135deg, #fff5f5, #ffffff); border: 1px solid #fecaca; border-right: 4px solid var(--red); }

.overdue-alert { background: var(--red-soft); color: var(--red); padding: 8px 12px; border-radius: 8px; font-size: 12px; font-weight: 700; margin-bottom: 10px; display: flex; align-items: center; gap: 6px; }

.report-head { display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 10px; flex-wrap: wrap; gap: 6px; }
.report-number { font-family: 'Reem Kufi', sans-serif; font-size: 13px; font-weight: 700; color: var(--navy-deep); background: var(--gold-soft); padding: 3px 10px; border-radius: 8px; letter-spacing: 0.5px; }
.report-type { display: inline-flex; align-items: center; gap: 6px; padding: 4px 10px; border-radius: 100px; font-size: 11px; font-weight: 700; }
.tag-maintenance { background: var(--blue-soft); color: var(--blue); }
.tag-cleaning { background: var(--green-soft); color: var(--green); }
.tag-issue { background: var(--orange-soft); color: var(--orange); }

.status-badge { font-size: 11px; padding: 4px 10px; border-radius: 100px; font-weight: 700; }
.bg-pending { background: var(--orange-soft); color: var(--orange); }
.bg-progress { background: var(--blue-soft); color: var(--blue); }
.bg-done { background: var(--green-soft); color: var(--green); }

.report-title { font-size: 15px; font-weight: 700; color: var(--navy-deep); margin-bottom: 6px; }
.report-desc { font-size: 13px; color: var(--gray-600); margin-bottom: 10px; }

.report-image-preview { width: 100%; max-height: 200px; object-fit: cover; border-radius: 10px; margin-bottom: 10px; cursor: pointer; }

.report-meta { display: flex; flex-wrap: wrap; gap: 12px; font-size: 11px; color: var(--gray-400); padding-top: 10px; border-top: 1px solid var(--gray-100); }
.report-meta span { display: flex; align-items: center; gap: 4px; }

.report-actions { display: flex; gap: 8px; margin-top: 12px; padding-top: 12px; border-top: 1px solid var(--gray-100); flex-wrap: wrap; }
.mini-btn { flex: 1; min-width: 100px; padding: 8px; border: none; border-radius: 8px; font-size: 12px; font-weight: 700; cursor: pointer; font-family: inherit; }

.empty-state { text-align: center; padding: 48px 20px; color: var(--gray-400); }
.empty-state-icon { font-size: 48px; margin-bottom: 12px; opacity: 0.4; }

.mgmt-card { background: white; border-radius: 14px; padding: 14px 16px; margin-bottom: 10px; box-shadow: var(--shadow-sm); border: 1px solid var(--gray-200); display: flex; align-items: center; gap: 12px; }
.mgmt-card-avatar { width: 44px; height: 44px; border-radius: 12px; background: linear-gradient(135deg, var(--navy-deep), var(--navy)); color: white; display: flex; align-items: center; justify-content: center; font-weight: 900; flex-shrink: 0; }
.mgmt-card-avatar.gold { background: linear-gradient(135deg, var(--gold), var(--gold-soft)); color: var(--navy-deep); }
.mgmt-card-info { flex: 1; min-width: 0; }
.mgmt-card-name { font-weight: 700; color: var(--navy-deep); font-size: 14px; }
.mgmt-card-meta { font-size: 12px; color: var(--gray-600); margin-top: 2px; }
.mgmt-card-actions { display: flex; gap: 6px; }
.icon-btn { width: 36px; height: 36px; border-radius: 10px; border: none; cursor: pointer; display: flex; align-items: center; justify-content: center; }
.icon-btn.edit { background: var(--blue-soft); color: var(--blue); }
.icon-btn.delete { background: var(--red-soft); color: var(--red); }

.add-btn { padding: 6px 14px; background: var(--gold-soft); color: var(--navy-deep); border: none; border-radius: 8px; font-family: inherit; font-weight: 700; font-size: 12px; cursor: pointer; }

.check-list { display: flex; flex-direction: column; gap: 8px; max-height: 250px; overflow-y: auto; }
.check-item { display: flex; align-items: center; gap: 10px; padding: 12px 14px; background: var(--gray-50); border-radius: 10px; cursor: pointer; border: 2px solid transparent; transition: all 0.2s; }
.check-item.selected { background: var(--blue-soft); border-color: var(--blue); }
.check-item input { width: 20px; height: 20px; cursor: pointer; }
.check-item-label { flex: 1; font-weight: 500; color: var(--navy-deep); }

.modal-overlay { position: fixed; inset: 0; background: rgba(10,37,64,0.6); display: none; align-items: flex-end; justify-content: center; z-index: 200; backdrop-filter: blur(4px); }
.modal-overlay.active { display: flex; }
.modal { background: white; width: 100%; max-width: 500px; border-radius: 24px 24px 0 0; padding: 24px; max-height: 90vh; overflow-y: auto; animation: slideUp 0.3s; }
@keyframes slideUp { from { transform: translateY(100%); } }
.modal-handle { width: 40px; height: 4px; background: var(--gray-200); border-radius: 100px; margin: 0 auto 16px; }
.modal-title { font-size: 18px; font-weight: 700; color: var(--navy-deep); margin-bottom: 16px; }

.toast { position: fixed; top: 80px; left: 50%; transform: translateX(-50%); background: var(--navy-deep); color: white; padding: 12px 20px; border-radius: 12px; font-weight: 700; font-size: 14px; z-index: 300; box-shadow: var(--shadow-lg); opacity: 0; pointer-events: none; transition: opacity 0.3s; max-width: 90%; text-align: center; }
.toast.show { opacity: 1; }
.toast.success { background: var(--green); }
.toast.error { background: var(--red); }

.export-card { background: white; border-radius: 16px; padding: 16px; margin-bottom: 12px; border: 1px solid var(--gray-200); display: flex; align-items: center; gap: 12px; cursor: pointer; }
.export-card:active { transform: scale(0.98); }
.export-icon { width: 44px; height: 44px; border-radius: 12px; background: var(--green-soft); color: var(--green); display: flex; align-items: center; justify-content: center; font-size: 22px; flex-shrink: 0; }

@media (min-width: 600px) { .stats-grid { grid-template-columns: repeat(4, 1fr); } }
</style>
</head>
<body>

<div id="loadingScreen" class="loading-screen">
  <div style="text-align:center">
    <div class="spinner" style="margin:0 auto 16px"></div>
    <div class="loading-text">جاري التحميل...</div>
  </div>
</div>

<div id="loginScreen" class="login-screen">
  <div class="login-box">
    <div class="logo-wrap">
      <div class="iskan-logo-big">
        <div class="iskan-logo-icon">
          <svg viewBox="0 0 60 60" fill="none" width="60" height="60">
            <path d="M8 50V22L30 8L52 22V50H8Z" fill="url(#g1)" stroke="#d4a857" stroke-width="2" stroke-linejoin="round"/>
            <path d="M22 50V32H38V50" stroke="#d4a857" stroke-width="2.5" stroke-linejoin="round" fill="none"/>
            <circle cx="30" cy="20" r="3" fill="#d4a857"/>
            <defs><linearGradient id="g1" x1="0" y1="0" x2="60" y2="60"><stop stop-color="#0a2540"/><stop offset="1" stop-color="#1a3a5c"/></linearGradient></defs>
          </svg>
        </div>
        <div class="iskan-logo-text display-font">ISKAN</div>
        <div class="iskan-logo-subtext">إسكان طلاب جامعة الملك فهد</div>
      </div>
      <h1 class="brand-title display-font" style="margin-top:20px">نظام أمناء العمائر</h1>
      <p class="brand-sub">إدارة ومتابعة الأعمال الشهرية</p>
    </div>
    <div class="field"><label>البريد الإلكتروني</label><input type="email" id="loginEmail" placeholder="example@kfupm.edu.sa" autocomplete="username"></div>
    <div class="field"><label>كلمة المرور</label><input type="password" id="loginPass" placeholder="••••••" autocomplete="current-password"></div>
    <button class="btn btn-primary" id="loginBtn" onclick="doLogin()">دخول</button>

    <div class="hint" id="firstTimeHint">
      <b>أول مرة تستخدم النظام؟</b><br>
      اضغط على <b>"إنشاء حساب المشرف العام"</b> لإنشاء حسابك الأول.<br>
      بعد ذلك تقدر تضيف أمناء العمائر من داخل النظام.
      <br><br>
      <button class="btn btn-success" style="padding:10px;font-size:13px" onclick="showSignup()">إنشاء حساب المشرف العام</button>
    </div>
  </div>
</div>

<div id="signupScreen" class="login-screen">
  <div class="login-box">
    <div class="logo-wrap">
      <div class="iskan-logo-big">
        <div class="iskan-logo-icon">
          <svg viewBox="0 0 60 60" fill="none" width="60" height="60">
            <path d="M8 50V22L30 8L52 22V50H8Z" fill="url(#g2)" stroke="#d4a857" stroke-width="2" stroke-linejoin="round"/>
            <path d="M22 50V32H38V50" stroke="#d4a857" stroke-width="2.5" stroke-linejoin="round" fill="none"/>
            <circle cx="30" cy="20" r="3" fill="#d4a857"/>
            <defs><linearGradient id="g2" x1="0" y1="0" x2="60" y2="60"><stop stop-color="#0a2540"/><stop offset="1" stop-color="#1a3a5c"/></linearGradient></defs>
          </svg>
        </div>
        <div class="iskan-logo-text display-font">ISKAN</div>
      </div>
      <h1 class="brand-title display-font" style="margin-top:20px">إنشاء حساب</h1>
      <p class="brand-sub">المشرف العام للنظام</p>
    </div>
    <div class="field"><label>الاسم الكامل</label><input type="text" id="signupName" placeholder="مثلاً: بدر آل شهاب"></div>
    <div class="field"><label>البريد الإلكتروني</label><input type="email" id="signupEmail" placeholder="example@kfupm.edu.sa"></div>
    <div class="field"><label>كلمة المرور (6 أحرف على الأقل)</label><input type="password" id="signupPass" placeholder="••••••"></div>
    <button class="btn btn-primary" onclick="doSignup()">إنشاء الحساب</button>
    <button class="btn btn-ghost" style="margin-top:10px" onclick="showLogin()">رجوع لتسجيل الدخول</button>
  </div>
</div>

<div id="appScreen" class="app-screen">
  <div class="top-bar">
    <div class="top-bar-content">
      <div class="user-info">
        <div class="avatar" id="userAvatar">؟</div>
        <div><div class="user-name" id="userName">—</div><div class="user-role" id="userRole">—</div></div>
      </div>
      <button class="logout-btn" onclick="doLogout()" title="خروج">
        <svg width="18" height="18" viewBox="0 0 24 24" fill="none"><path d="M9 21H5C4.5 21 4 20.8 3.6 20.4C3.2 20 3 19.5 3 19V5C3 4.5 3.2 4 3.6 3.6C4 3.2 4.5 3 5 3H9M16 17L21 12L16 7M21 12H9" stroke="white" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>
      </button>
    </div>
  </div>
  <div class="container" id="pageContent"></div>
  <div class="bottom-nav" id="bottomNav"></div>
</div>

<div class="modal-overlay" id="modal" onclick="if(event.target===this)closeModal()">
  <div class="modal"><div class="modal-handle"></div><div id="modalContent"></div></div>
</div>

<div class="toast" id="toast"></div>

<!-- Firebase SDK -->
<script type="module">
import { initializeApp } from "https://www.gstatic.com/firebasejs/10.14.1/firebase-app.js";
import { getAuth, signInWithEmailAndPassword, createUserWithEmailAndPassword, signOut, onAuthStateChanged } from "https://www.gstatic.com/firebasejs/10.14.1/firebase-auth.js";
import { getFirestore, collection, doc, getDoc, getDocs, setDoc, updateDoc, deleteDoc, addDoc, query, where, orderBy, onSnapshot, serverTimestamp } from "https://www.gstatic.com/firebasejs/10.14.1/firebase-firestore.js";

const firebaseConfig = {
  apiKey: "AIzaSyA9k65Vc2WDy8qjSw6ukNZrYTYgSeOV3kA",
  authDomain: "iskan-omana.firebaseapp.com",
  projectId: "iskan-omana",
  storageBucket: "iskan-omana.firebasestorage.app",
  messagingSenderId: "421092905324",
  appId: "1:421092905324:web:1e90383894ae72e693e349"
};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

window.fb = {
  auth, db,
  signInWithEmailAndPassword, createUserWithEmailAndPassword, signOut, onAuthStateChanged,
  collection, doc, getDoc, getDocs, setDoc, updateDoc, deleteDoc, addDoc, query, where, orderBy, onSnapshot, serverTimestamp
};

// Check if there's any admin registered
onAuthStateChanged(auth, async (user) => {
  if (user) {
    // Load user data from Firestore
    try {
      const userDoc = await getDoc(doc(db, 'users', user.uid));
      if (userDoc.exists()) {
        window.currentUser = { uid: user.uid, email: user.email, ...userDoc.data() };
        window.showApp();
      } else {
        // User exists in Auth but not in Firestore — sign out
        await signOut(auth);
        window.showLogin();
      }
    } catch(e) {
      console.error(e);
      window.showLogin();
    }
  } else {
    window.showLogin();
  }
});

window.firebaseReady = true;
</script>

<script>
let currentUser = null, currentPage = 'home', currentFilter = 'all';
let newReportData = { type:null, severity:null, imageData:null };
let editingItem = null, selectedBuildings = [];
let BUILDINGS_CACHE = {};
let USERS_CACHE = {};

/* ==================== EMAILJS CONFIG ==================== */
const EMAIL_CONFIG = {
  serviceId: 'service_teahdwl',
  templateId: 'template_8yw1jmg',
  publicKey: 'EMi7nvej4hjNb_3wv'
};

// Initialize EmailJS
try { emailjs.init({ publicKey: EMAIL_CONFIG.publicKey }); } catch(e) { console.error('EmailJS init:', e); }

async function sendCredentialsEmail(name, email, password, role) {
  const roleArabic = {
    'general_supervisor': 'مشرف عام',
    'amin': 'أمين عمائر',
    'supervisor': 'مشرف طوابق'
  }[role] || role;

  try {
    await emailjs.send(EMAIL_CONFIG.serviceId, EMAIL_CONFIG.templateId, {
      to_name: name,
      to_email: email,
      password: password,
      role: roleArabic
    });
    return true;
  } catch(e) {
    console.error('Email send error:', e);
    return false;
  }
}

const REPORT_TYPES = {
  maintenance: { label:'صيانة', icon:'🔧', tag:'tag-maintenance' },
  cleaning:    { label:'نظافة', icon:'🧹', tag:'tag-cleaning' },
  issue:       { label:'مشكلة', icon:'⚠️', tag:'tag-issue' },
};
const STATUS_MAP = {
  pending:  { label:'قيد المراجعة', cls:'bg-pending',  brd:'status-pending' },
  progress: { label:'جاري الحل',    cls:'bg-progress', brd:'status-progress' },
  done:     { label:'تم الحل',      cls:'bg-done',     brd:'status-done' },
};
const OVERDUE_DAYS = 3;

/* ==================== AUTH ==================== */
function showLogin() {
  document.getElementById('loadingScreen').style.display = 'none';
  document.getElementById('appScreen').classList.remove('active');
  document.getElementById('signupScreen').classList.remove('active');
  document.getElementById('loginScreen').classList.add('active');
}

function showSignup() {
  document.getElementById('loginScreen').classList.remove('active');
  document.getElementById('signupScreen').classList.add('active');
}

async function doSignup() {
  const name = document.getElementById('signupName').value.trim();
  const email = document.getElementById('signupEmail').value.trim();
  const pass = document.getElementById('signupPass').value.trim();
  if (!name || !email || !pass) return toast('املأ كل البيانات', 'error');
  if (pass.length < 6) return toast('كلمة المرور يجب أن تكون 6 أحرف على الأقل', 'error');

  try {
    const cred = await fb.createUserWithEmailAndPassword(fb.auth, email, pass);
    await fb.setDoc(fb.doc(fb.db, 'users', cred.user.uid), {
      name, email, role: 'admin',
      initial: name[0],
      createdAt: new Date().toISOString()
    });
    // Initialize counter
    await fb.setDoc(fb.doc(fb.db, 'meta', 'counter'), { value: 1000 });
    toast('تم إنشاء الحساب بنجاح', 'success');
  } catch(e) {
    console.error(e);
    if (e.code === 'auth/email-already-in-use') toast('البريد مستخدم من قبل', 'error');
    else if (e.code === 'auth/invalid-email') toast('البريد الإلكتروني غير صحيح', 'error');
    else toast('خطأ: ' + e.message, 'error');
  }
}

async function doLogin() {
  const email = document.getElementById('loginEmail').value.trim();
  const pass = document.getElementById('loginPass').value.trim();
  if (!email || !pass) return toast('املأ البيانات', 'error');

  const btn = document.getElementById('loginBtn');
  btn.disabled = true;
  btn.textContent = 'جاري الدخول...';

  try {
    await fb.signInWithEmailAndPassword(fb.auth, email, pass);
  } catch(e) {
    console.error(e);
    if (e.code === 'auth/invalid-credential' || e.code === 'auth/wrong-password' || e.code === 'auth/user-not-found') {
      toast('بيانات الدخول غير صحيحة', 'error');
    } else if (e.code === 'auth/invalid-email') {
      toast('البريد الإلكتروني غير صحيح', 'error');
    } else {
      toast('خطأ: ' + e.message, 'error');
    }
    btn.disabled = false;
    btn.textContent = 'دخول';
  }
}

async function doLogout() {
  await fb.signOut(fb.auth);
  currentUser = null;
  BUILDINGS_CACHE = {};
  USERS_CACHE = {};
}

async function showApp() {
  currentUser = window.currentUser;
  document.getElementById('loadingScreen').style.display = 'none';
  document.getElementById('loginScreen').classList.remove('active');
  document.getElementById('signupScreen').classList.remove('active');
  document.getElementById('appScreen').classList.add('active');
  document.getElementById('userAvatar').textContent = currentUser.initial || currentUser.name[0];
  document.getElementById('userName').textContent = currentUser.name;
  const roleLabels = { admin:'المدير العام', general_supervisor:'مشرف عام', amin:'أمين عمائر', supervisor:'مشرف طوابق' };
  document.getElementById('userRole').textContent = roleLabels[currentUser.role];
  await refreshCaches();
  await logNotification('login', `تسجيل دخول: ${currentUser.name}`, { role: currentUser.role });
  renderNav();
  goTo('home');
}

window.showLogin = showLogin;
window.showApp = showApp;
window.showSignup = showSignup;

/* ==================== FIRESTORE HELPERS ==================== */
async function refreshCaches() {
  try {
    const bSnap = await fb.getDocs(fb.collection(fb.db, 'buildings'));
    BUILDINGS_CACHE = {};
    bSnap.forEach(d => BUILDINGS_CACHE[d.id] = d.data());

    const uSnap = await fb.getDocs(fb.collection(fb.db, 'users'));
    USERS_CACHE = {};
    uSnap.forEach(d => USERS_CACHE[d.id] = { uid: d.id, ...d.data() });
  } catch(e) { console.error(e); }
}

async function loadReports() {
  try {
    const snap = await fb.getDocs(fb.collection(fb.db, 'reports'));
    const reports = [];
    snap.forEach(d => reports.push({ id: d.id, ...d.data() }));
    reports.sort((a,b) => new Date(b.createdAt) - new Date(a.createdAt));
    return reports;
  } catch(e) { console.error(e); return []; }
}

async function nextReportNumber() {
  try {
    const counterRef = fb.doc(fb.db, 'meta', 'counter');
    const snap = await fb.getDoc(counterRef);
    let c = snap.exists() ? snap.data().value : 1000;
    c = c + 1;
    await fb.setDoc(counterRef, { value: c });
    return c;
  } catch(e) { console.error(e); return Date.now(); }
}

/* ==================== NOTIFICATIONS ==================== */
async function logNotification(type, message, data = {}) {
  try {
    await fb.addDoc(fb.collection(fb.db, 'notifications'), {
      type, message, data,
      userId: currentUser?.uid || '',
      userName: currentUser?.name || '',
      userRole: currentUser?.role || '',
      createdAt: new Date().toISOString(),
      read: false
    });
  } catch(e) { console.error(e); }
}

async function loadNotifications(limit = 50) {
  try {
    const snap = await fb.getDocs(fb.collection(fb.db, 'notifications'));
    const notifs = [];
    snap.forEach(d => notifs.push({ id: d.id, ...d.data() }));
    notifs.sort((a,b) => new Date(b.createdAt) - new Date(a.createdAt));
    return notifs.slice(0, limit);
  } catch(e) { console.error(e); return []; }
}

async function markAllNotificationsRead() {
  try {
    const snap = await fb.getDocs(fb.collection(fb.db, 'notifications'));
    const updates = [];
    snap.forEach(d => {
      if (!d.data().read) {
        updates.push(fb.updateDoc(fb.doc(fb.db, 'notifications', d.id), { read: true }));
      }
    });
    await Promise.all(updates);
  } catch(e) { console.error(e); }
}

/* ==================== NAVIGATION ==================== */
function renderNav() {
  const nav = document.getElementById('bottomNav');
  let items = [];
  if (currentUser.role === 'supervisor') {
    items = [
      { id:'home', label:'الرئيسية', icon:iconHome() },
      { id:'newReport', label:'تقرير جديد', icon:iconPlus() },
      { id:'myReports', label:'تقاريري', icon:iconList() },
      { id:'searchReport', label:'بحث', icon:iconSearch() },
    ];
  } else if (currentUser.role === 'amin') {
    items = [
      { id:'home', label:'الرئيسية', icon:iconHome() },
      { id:'reviewReports', label:'مراجعة', icon:iconCheck() },
      { id:'manageSupervisors', label:'المشرفين', icon:iconUsers() },
      { id:'searchReport', label:'بحث', icon:iconSearch() },
    ];
  } else {
    // admin + general_supervisor يشوفون نفس القائمة
    items = [
      { id:'home', label:'الرئيسية', icon:iconHome() },
      { id:'manageAmins', label:'الأمناء', icon:iconUsers() },
      { id:'allReports', label:'التقارير', icon:iconList() },
      { id:'notifications', label:'إشعارات', icon:iconBell() },
      { id:'exports', label:'تصدير', icon:iconDownload() },
    ];
  }
  nav.innerHTML = items.map(i => `<button class="nav-item ${currentPage===i.id?'active':''}" onclick="goTo('${i.id}')">${i.icon}<span>${i.label}</span></button>`).join('');
}

async function goTo(page) {
  currentPage = page;
  await refreshCaches();
  renderNav();
  window.scrollTo(0, 0);
  switch(page) {
    case 'home': renderHome(); break;
    case 'newReport': renderNewReport(); break;
    case 'myReports': renderMyReports(); break;
    case 'searchReport': renderSearchReport(); break;
    case 'reviewReports': renderReviewReports(); break;
    case 'manageSupervisors': renderManageSupervisors(); break;
    case 'manageAmins': renderManageAmins(); break;
    case 'allReports': renderAllReports(); break;
    case 'notifications': renderNotifications(); break;
    case 'exports': renderExports(); break;
  }
}

async function renderNotifications() {
  await markAllNotificationsRead();
  const notifs = await loadNotifications(100);
  const typeInfo = {
    login: { icon: '🔓', color: 'var(--blue)', bg: 'var(--blue-soft)', label: 'تسجيل دخول' },
    amin_deleted: { icon: '🗑️', color: 'var(--red)', bg: 'var(--red-soft)', label: 'حذف أمين' },
    supervisor_deleted: { icon: '🗑️', color: 'var(--red)', bg: 'var(--red-soft)', label: 'حذف مشرف' },
    amin_added: { icon: '➕', color: 'var(--green)', bg: 'var(--green-soft)', label: 'إضافة أمين' },
    supervisor_added: { icon: '➕', color: 'var(--green)', bg: 'var(--green-soft)', label: 'إضافة مشرف' },
    general_supervisor_added: { icon: '👨‍💼', color: '#7c3aed', bg: '#f3e8ff', label: 'إضافة مشرف عام' },
    general_supervisor_deleted: { icon: '🗑️', color: 'var(--red)', bg: 'var(--red-soft)', label: 'حذف مشرف عام' },
    building_added: { icon: '🏢', color: 'var(--navy)', bg: 'var(--blue-soft)', label: 'إضافة عمارة' },
    building_deleted: { icon: '🗑️', color: 'var(--red)', bg: 'var(--red-soft)', label: 'حذف عمارة' },
    report_new: { icon: '📋', color: 'var(--orange)', bg: 'var(--orange-soft)', label: 'تقرير جديد' },
    report_status: { icon: '🔄', color: 'var(--blue)', bg: 'var(--blue-soft)', label: 'تحديث حالة' }
  };

  let html = `<h1 class="page-title display-font">الإشعارات</h1>
    <p class="page-subtitle">كل الأحداث في النظام (${notifs.length})</p>`;

  if (notifs.length === 0) {
    html += `<div class="empty-state"><div class="empty-state-icon">🔔</div><div>لا توجد إشعارات</div></div>`;
  } else {
    html += notifs.map(n => {
      const info = typeInfo[n.type] || { icon: '📌', color: 'var(--gray-600)', bg: 'var(--gray-100)', label: 'حدث' };
      const when = new Date(n.createdAt);
      const date = when.toLocaleDateString('ar-SA');
      const time = when.toLocaleTimeString('ar-SA', { hour:'2-digit', minute:'2-digit' });
      return `<div class="mgmt-card" style="padding:14px 16px">
        <div class="mgmt-card-avatar" style="background:${info.bg};color:${info.color}">${info.icon}</div>
        <div class="mgmt-card-info">
          <div class="mgmt-card-name">${escapeHtml(n.message)}</div>
          <div class="mgmt-card-meta">
            <span style="background:${info.bg};color:${info.color};padding:2px 8px;border-radius:6px;font-weight:700;font-size:10px">${info.label}</span>
            • 📅 ${date} ${time}
          </div>
        </div>
      </div>`;
    }).join('');
  }
  document.getElementById('pageContent').innerHTML = html;
}

function isOverdue(report) {
  if (report.status === 'done') return false;
  return (new Date() - new Date(report.createdAt)) / (1000*60*60*24) > OVERDUE_DAYS;
}

// دالة تحقق إذا المستخدم عنده صلاحيات إدارية (admin أو مشرف عام)
function isAdminLevel() {
  return currentUser.role === 'admin' || currentUser.role === 'general_supervisor';
}
// فقط الـ admin الأساسي يقدر يضيف/يحذف مشرفين عامين
function isMainAdmin() {
  return currentUser.role === 'admin';
}

function getBuildingsForUser() {
  if (isAdminLevel()) return BUILDINGS_CACHE;
  if (currentUser.role === 'amin') {
    const f = {};
    Object.entries(BUILDINGS_CACHE).forEach(([id,b]) => { if (b.aminId === currentUser.uid) f[id] = b; });
    return f;
  }
  if (currentUser.role === 'supervisor' && currentUser.building) {
    return { [currentUser.building]: BUILDINGS_CACHE[currentUser.building] };
  }
  return {};
}

function getSupervisorsForAmin(aminId) {
  return Object.entries(USERS_CACHE).filter(([_,u]) => u.role === 'supervisor' && u.aminId === aminId);
}

/* ==================== HOME ==================== */
async function renderHome() {
  const reports = await loadReports();
  const today = new Date().toLocaleDateString('ar-SA', { weekday:'long', year:'numeric', month:'long', day:'numeric' });
  let html = `<div class="welcome-section">
    <div class="welcome-title">مرحباً بك</div>
    <div class="welcome-name display-font">${escapeHtml(currentUser.name)}</div>
    <div class="welcome-date">${today}</div>
  </div>`;

  if (currentUser.role === 'supervisor') {
    const mine = reports.filter(r => r.supervisorId === currentUser.uid);
    const pending = mine.filter(r => r.status === 'pending').length;
    const overdueCount = mine.filter(r => isOverdue(r)).length;
    const done = mine.filter(r => r.status === 'done').length;
    html += `
      <div class="stats-grid">
        ${statCard('📋', mine.length, 'إجمالي تقاريري', 'var(--blue-soft)', 'var(--blue)')}
        ${statCard('⏳', pending, 'قيد المراجعة', 'var(--orange-soft)', 'var(--orange)')}
        ${statCard('🚨', overdueCount, 'متأخرة', 'var(--red-soft)', 'var(--red)')}
        ${statCard('✅', done, 'تم الحل', 'var(--green-soft)', 'var(--green)')}
      </div>
      ${menuCard('newReport', '➕', 'رفع تقرير جديد', 'صيانة • نظافة • مشكلة', 'var(--navy-deep)', 'white')}
      ${menuCard('myReports', '📋', 'تقاريري السابقة', 'عرض وتتبع حالة التقارير', 'var(--gold-soft)', 'var(--navy-deep)')}
      ${menuCard('searchReport', '🔍', 'بحث برقم الطلب', 'ابحث عن أي تقرير', 'var(--blue-soft)', 'var(--blue)')}`;
  } else if (currentUser.role === 'amin') {
    const buildings = getBuildingsForUser();
    const buildingIds = Object.keys(buildings);
    const supervisors = getSupervisorsForAmin(currentUser.uid);
    const aminReports = reports.filter(r => buildingIds.includes(r.building));
    const pending = aminReports.filter(r => r.status==='pending').length;
    const overdueCount = aminReports.filter(r => isOverdue(r)).length;
    html += `
      <div class="stats-grid">
        ${statCard('🏢', buildingIds.length, 'عمائري', 'var(--blue-soft)', 'var(--blue)')}
        ${statCard('👥', supervisors.length, 'المشرفين', 'var(--gold-soft)', 'var(--orange)')}
        ${statCard('⏳', pending, 'تنتظر مراجعة', 'var(--orange-soft)', 'var(--orange)')}
        ${statCard('🚨', overdueCount, 'متأخرة', 'var(--red-soft)', 'var(--red)')}
      </div>
      ${menuCard('reviewReports', '✅', 'مراجعة التقارير', `${pending} تقرير ينتظر إجراء`, 'var(--orange-soft)', 'var(--orange)')}
      ${menuCard('manageSupervisors', '👥', 'إدارة مشرفي الطوابق', 'إضافة وتعيين مشرفين', 'var(--navy-deep)', 'white')}
      ${menuCard('searchReport', '🔍', 'بحث برقم الطلب', 'ابحث عن أي تقرير', 'var(--blue-soft)', 'var(--blue)')}`;
  } else {
    const amins = Object.values(USERS_CACHE).filter(u => u.role === 'amin').length;
    const sups = Object.values(USERS_CACHE).filter(u => u.role === 'supervisor').length;
    const overdueCount = reports.filter(r => isOverdue(r)).length;
    html += `
      <div class="stats-grid">
        ${statCard('👤', amins, 'الأمناء', 'var(--gold-soft)', 'var(--orange)')}
        ${statCard('🏢', Object.keys(BUILDINGS_CACHE).length, 'العمائر', 'var(--blue-soft)', 'var(--blue)')}
        ${statCard('👥', sups, 'مشرفي طوابق', 'var(--green-soft)', 'var(--green)')}
        ${statCard('🚨', overdueCount, 'متأخرة', 'var(--red-soft)', 'var(--red)')}
      </div>
      ${menuCard('manageAmins', '👤', 'إدارة الأمناء والعمائر', 'إضافة أمناء وتعيين عمائرهم', 'var(--navy-deep)', 'white')}
      ${menuCard('allReports', '📋', 'كل التقارير', 'عرض كافة التقارير', 'var(--gold-soft)', 'var(--navy-deep)')}
      ${menuCard('notifications', '🔔', 'الإشعارات', 'كل أحداث النظام (دخول/حذف/إضافة)', 'var(--orange-soft)', 'var(--orange)')}
      ${menuCard('exports', '📊', 'تصدير Excel', 'تنزيل تقارير كاملة', 'var(--green-soft)', 'var(--green)')}`;
  }
  document.getElementById('pageContent').innerHTML = html;
}

function statCard(icon, value, label, bg, color) {
  return `<div class="stat-card"><div class="stat-icon" style="background:${bg};color:${color}">${icon}</div><div class="stat-value">${value}</div><div class="stat-label">${label}</div></div>`;
}
function menuCard(page, icon, title, desc, bg, color) {
  return `<div class="action-card" onclick="goTo('${page}')">
    <div class="action-card-icon" style="background:${bg};color:${color}">${icon}</div>
    <div class="action-card-content"><div class="action-card-title">${title}</div><div class="action-card-desc">${desc}</div></div>
    <div class="action-card-arrow">${iconArrow()}</div>
  </div>`;
}

/* ==================== ADMIN: MANAGE AMINS & BUILDINGS ==================== */
function renderManageAmins() {
  const amins = Object.entries(USERS_CACHE).filter(([_,u]) => u.role === 'amin');
  const generalSupervisors = Object.entries(USERS_CACHE).filter(([_,u]) => u.role === 'general_supervisor');

  let html = `<h1 class="page-title display-font">إدارة الأمناء والعمائر</h1>
    <p class="page-subtitle">أضف العمائر والأمناء، وعين العمائر لكل أمين</p>`;

  // قسم المشرفين العامين (يظهر فقط للـ admin الأساسي)
  if (isMainAdmin()) {
    html += `
    <div class="section-title"><h2>المشرفين العامين (${generalSupervisors.length})</h2>
      <button class="add-btn" onclick="openGeneralSupervisorModal()">+ إضافة مشرف عام</button></div>`;

    if (generalSupervisors.length === 0) {
      html += `<div class="empty-state" style="padding:24px 20px"><div style="font-size:13px">لا يوجد مشرفين عامين</div></div>`;
    } else {
      for (const [uid, u] of generalSupervisors) {
        html += `<div class="mgmt-card">
          <div class="mgmt-card-avatar" style="background:linear-gradient(135deg, #7c3aed, #a78bfa);color:white">${u.initial || u.name[0]}</div>
          <div class="mgmt-card-info">
            <div class="mgmt-card-name">${escapeHtml(u.name)}</div>
            <div class="mgmt-card-meta">${escapeHtml(u.email)} • صلاحيات مشرف عام</div>
          </div>
          <div class="mgmt-card-actions">
            <button class="icon-btn delete" onclick="deleteGeneralSupervisor('${uid}')" title="حذف">${iconTrash()}</button>
          </div>
        </div>`;
      }
    }
  }

  html += `
    <div class="section-title"><h2>العمائر (${Object.keys(BUILDINGS_CACHE).length})</h2>
      <button class="add-btn" onclick="openBuildingModal()">+ إضافة عمارة</button></div>`;

  if (Object.keys(BUILDINGS_CACHE).length === 0) {
    html += `<div class="empty-state"><div class="empty-state-icon">🏢</div><div>لا توجد عمائر</div></div>`;
  } else {
    Object.entries(BUILDINGS_CACHE).forEach(([id, b]) => {
      const amin = b.aminId ? USERS_CACHE[b.aminId] : null;
      html += `<div class="mgmt-card">
        <div class="mgmt-card-avatar">🏢</div>
        <div class="mgmt-card-info">
          <div class="mgmt-card-name">${escapeHtml(b.name)}</div>
          <div class="mgmt-card-meta">${amin ? '👤 ' + escapeHtml(amin.name) : '⚠️ غير معينة لأمين'}</div>
        </div>
        <div class="mgmt-card-actions">
          <button class="icon-btn edit" onclick="openBuildingModal('${id}')">${iconEdit()}</button>
          <button class="icon-btn delete" onclick="deleteBuilding('${id}')">${iconTrash()}</button>
        </div>
      </div>`;
    });
  }

  html += `<div class="section-title"><h2>الأمناء (${amins.length})</h2>
    <button class="add-btn" onclick="openAminModal()">+ إضافة أمين</button></div>`;

  if (amins.length === 0) {
    html += `<div class="empty-state"><div class="empty-state-icon">👤</div><div>لا يوجد أمناء</div></div>`;
  } else {
    for (const [uid, u] of amins) {
      const myBuildings = Object.entries(BUILDINGS_CACHE).filter(([_,b]) => b.aminId === uid);
      const mySupervisors = Object.entries(USERS_CACHE).filter(([_,x]) => x.role === 'supervisor' && x.aminId === uid);
      html += `<div class="mgmt-card" style="flex-direction:column;align-items:stretch;gap:10px">
        <div style="display:flex;align-items:center;gap:12px;width:100%">
          <div class="mgmt-card-avatar gold">${u.initial || u.name[0]}</div>
          <div class="mgmt-card-info">
            <div class="mgmt-card-name">${escapeHtml(u.name)}</div>
            <div class="mgmt-card-meta">${escapeHtml(u.email)} • ${myBuildings.length} عمائر • ${mySupervisors.length} مشرفين</div>
          </div>
          <div class="mgmt-card-actions">
            <button class="icon-btn edit" onclick="openAminBuildingsModal('${uid}')" title="تعديل العمائر">${iconEdit()}</button>
            <button class="icon-btn delete" onclick="deleteAmin('${uid}')" title="حذف الأمين">${iconTrash()}</button>
          </div>
        </div>
        ${mySupervisors.length > 0 ? `
          <div style="margin-right:12px;padding:10px 12px;background:var(--gray-50);border-radius:10px;border-right:3px solid var(--navy-light)">
            <div style="font-size:11px;font-weight:700;color:var(--gray-600);margin-bottom:8px">👷 مشرفي الطوابق تحت إشرافه:</div>
            ${mySupervisors.map(([sid, s]) => {
              const b = BUILDINGS_CACHE[s.building];
              return `<div style="display:flex;justify-content:space-between;align-items:center;padding:6px 0;border-bottom:1px solid var(--gray-100);font-size:12px">
                <div>
                  <b style="color:var(--navy-deep)">${escapeHtml(s.name)}</b>
                  <span style="color:var(--gray-600)"> • ${b ? escapeHtml(b.name) : '—'} • ط${s.floor}</span>
                </div>
                <button class="icon-btn delete" style="width:28px;height:28px" onclick="deleteSupervisor('${sid}')" title="حذف">${iconTrash()}</button>
              </div>`;
            }).join('')}
          </div>` : `
          <div style="margin-right:12px;padding:8px 12px;background:var(--gray-50);border-radius:10px;font-size:12px;color:var(--gray-400);text-align:center">
            لا يوجد مشرفي طوابق تحت إشرافه بعد
          </div>`}
      </div>`;
    }
  }
  document.getElementById('pageContent').innerHTML = html;
}

function openGeneralSupervisorModal() {
  editingItem = null;
  openModal(`<div class="modal-title">إضافة مشرف عام</div>
    <div style="background:#f3e8ff;padding:12px;border-radius:10px;font-size:12px;color:#7c3aed;margin-bottom:16px;line-height:1.7">
      <b>⚠️ هام:</b> المشرف العام راح يشوف كل شي تشوفه أنت ويقدر يحذف الأمناء ويضيف عمائر، لكن ما يقدر يضيف مشرفين عامين آخرين.
    </div>
    <div class="field"><label>الاسم الكامل</label><input type="text" id="gsName" placeholder="مثلاً: عبدالله"></div>
    <div class="field"><label>البريد الإلكتروني</label><input type="email" id="gsEmail" placeholder="مثلاً: abdullah@kfupm.edu.sa"></div>
    <div class="field"><label>كلمة المرور (6 أحرف على الأقل)</label><input type="text" id="gsPass" placeholder="مثلاً: 123456"></div>
    <div style="display:flex;gap:8px">
      <button class="btn btn-ghost" onclick="closeModal()">إلغاء</button>
      <button class="btn btn-primary" onclick="saveGeneralSupervisor()">إضافة</button>
    </div>`);
}

async function saveGeneralSupervisor() {
  const name = document.getElementById('gsName').value.trim();
  const email = document.getElementById('gsEmail').value.trim();
  const pass = document.getElementById('gsPass').value.trim();
  if (!name || !email || !pass) return toast('املأ كل البيانات', 'error');
  if (pass.length < 6) return toast('كلمة المرور يجب أن تكون 6 أحرف على الأقل', 'error');

  const adminUid = currentUser.uid;
  try {
    const cred = await fb.createUserWithEmailAndPassword(fb.auth, email, pass);
    await fb.setDoc(fb.doc(fb.db, 'users', cred.user.uid), {
      name, email, role: 'general_supervisor',
      initial: name[0],
      createdAt: new Date().toISOString(),
      createdBy: adminUid
    });

    try {
      await fb.addDoc(fb.collection(fb.db, 'notifications'), {
        type: 'general_supervisor_added',
        message: `إضافة مشرف عام جديد: ${name}`,
        data: { name, email },
        userId: adminUid,
        userName: currentUser?.name || '',
        userRole: 'admin',
        createdAt: new Date().toISOString(),
        read: false
      });
    } catch(logErr) { console.error(logErr); }

    const emailSent = await sendCredentialsEmail(name, email, pass, 'general_supervisor');

    await fb.signOut(fb.auth);
    closeModal();
    toast(emailSent ? `تم إنشاء المشرف العام وإرسال الإيميل ✉️` : 'تم إنشاء المشرف العام (فشل إرسال الإيميل)', 'success');
  } catch(e) {
    console.error(e);
    if (e.code === 'auth/email-already-in-use') toast('البريد مستخدم من قبل', 'error');
    else toast('خطأ: ' + e.message, 'error');
  }
}

async function deleteGeneralSupervisor(uid) {
  const gs = USERS_CACHE[uid];
  if (!gs) return;
  if (!confirm(`متأكد من حذف المشرف العام "${gs.name}"؟`)) return;
  try {
    await fb.deleteDoc(fb.doc(fb.db, 'users', uid));
    await logNotification('general_supervisor_deleted', `حذف المشرف العام: ${gs.name}`, { name: gs.name });
    await refreshCaches();
    toast('تم الحذف', 'success');
    renderManageAmins();
  } catch(e) { console.error(e); toast('خطأ في الحذف', 'error'); }
}

async function deleteAmin(uid) {
  const amin = USERS_CACHE[uid];
  if (!amin) return;
  if (!confirm(`متأكد من حذف الأمين "${amin.name}"؟\n\nملاحظة: سيتم إلغاء تعيين عمائره، وحسابه لن يقدر يستخدم النظام بعدها.`)) return;
  try {
    const unassigns = Object.entries(BUILDINGS_CACHE)
      .filter(([_,b]) => b.aminId === uid)
      .map(([bid]) => fb.updateDoc(fb.doc(fb.db, 'buildings', bid), { aminId: '' }));
    await Promise.all(unassigns);
    await fb.deleteDoc(fb.doc(fb.db, 'users', uid));
    await logNotification('amin_deleted', `تم حذف الأمين: ${amin.name}`, { name: amin.name });
    await refreshCaches();
    toast('تم حذف الأمين', 'success');
    renderManageAmins();
  } catch(e) { console.error(e); toast('خطأ في الحذف', 'error'); }
}

function openBuildingModal(id = null) {
  const amins = Object.entries(USERS_CACHE).filter(([_,u]) => u.role === 'amin');
  const b = id ? BUILDINGS_CACHE[id] : { name:'', aminId:'' };
  editingItem = id;

  openModal(`<div class="modal-title">${id ? 'تعديل عمارة' : 'إضافة عمارة جديدة'}</div>
    <div class="field"><label>اسم العمارة</label><input type="text" id="bName" value="${escapeHtml(b.name)}" placeholder="مثلاً: عمارة 818"></div>
    <div class="field"><label>تعيين أمين (اختياري)</label>
      <select id="bAmin"><option value="">— بدون أمين —</option>
        ${amins.map(([aid, a]) => `<option value="${aid}" ${b.aminId===aid?'selected':''}>${escapeHtml(a.name)}</option>`).join('')}
      </select>
    </div>
    <div style="display:flex;gap:8px">
      <button class="btn btn-ghost" onclick="closeModal()">إلغاء</button>
      <button class="btn btn-primary" onclick="saveBuilding()">حفظ</button>
    </div>`);
}

async function saveBuilding() {
  const name = document.getElementById('bName').value.trim();
  const aminId = document.getElementById('bAmin').value;
  if (!name) return toast('اكتب اسم العمارة', 'error');

  try {
    if (editingItem) {
      await fb.updateDoc(fb.doc(fb.db, 'buildings', editingItem), { name, aminId });
      await logNotification('building_added', `تعديل عمارة: ${name}`, { name });
    } else {
      const id = 'B' + Date.now();
      await fb.setDoc(fb.doc(fb.db, 'buildings', id), { name, aminId, createdAt: new Date().toISOString() });
      await logNotification('building_added', `إضافة عمارة جديدة: ${name}`, { name });
    }
    await refreshCaches();
    closeModal();
    toast('تم الحفظ', 'success');
    renderManageAmins();
  } catch(e) { console.error(e); toast('خطأ في الحفظ', 'error'); }
}

async function deleteBuilding(id) {
  const b = BUILDINGS_CACHE[id];
  if (!confirm(`متأكد من حذف العمارة "${b?.name}"؟`)) return;
  try {
    await fb.deleteDoc(fb.doc(fb.db, 'buildings', id));
    await logNotification('building_deleted', `حذف عمارة: ${b?.name || id}`, { name: b?.name });
    await refreshCaches();
    toast('تم الحذف', 'success');
    renderManageAmins();
  } catch(e) { console.error(e); toast('خطأ', 'error'); }
}

function openAminModal() {
  editingItem = null;
  openModal(`<div class="modal-title">إضافة أمين جديد</div>
    <div style="background:var(--blue-soft);padding:12px;border-radius:10px;font-size:12px;color:var(--blue);margin-bottom:16px;line-height:1.7">
      <b>⚠️ هام:</b> الأمين راح يسجل دخوله بالبريد وكلمة المرور اللي تحطها. شاركها معه بعد الإضافة.
    </div>
    <div class="field"><label>الاسم الكامل</label><input type="text" id="aName" placeholder="مثلاً: كميل"></div>
    <div class="field"><label>البريد الإلكتروني</label><input type="email" id="aEmail" placeholder="مثلاً: komil@kfupm.edu.sa"></div>
    <div class="field"><label>كلمة المرور (6 أحرف على الأقل)</label><input type="text" id="aPass" placeholder="مثلاً: 123456"></div>
    <div style="display:flex;gap:8px">
      <button class="btn btn-ghost" onclick="closeModal()">إلغاء</button>
      <button class="btn btn-primary" onclick="saveAmin()">إضافة</button>
    </div>`);
}

async function saveAmin() {
  const name = document.getElementById('aName').value.trim();
  const email = document.getElementById('aEmail').value.trim();
  const pass = document.getElementById('aPass').value.trim();
  if (!name || !email || !pass) return toast('املأ كل البيانات', 'error');
  if (pass.length < 6) return toast('كلمة المرور يجب أن تكون 6 أحرف على الأقل', 'error');

  const adminEmail = currentUser.email;
  const adminUid = currentUser.uid;

  try {
    // Create auth account for amin
    const cred = await fb.createUserWithEmailAndPassword(fb.auth, email, pass);
    const newUid = cred.user.uid;

    // Create user doc
    await fb.setDoc(fb.doc(fb.db, 'users', newUid), {
      name, email, role: 'amin',
      initial: name[0],
      createdAt: new Date().toISOString(),
      createdBy: adminUid
    });

    // Log before sign out (while we still have the admin context in Firestore)
    try {
      await fb.addDoc(fb.collection(fb.db, 'notifications'), {
        type: 'amin_added',
        message: `إضافة أمين جديد: ${name}`,
        data: { name, email },
        userId: adminUid,
        userName: currentUser?.name || '',
        userRole: 'admin',
        createdAt: new Date().toISOString(),
        read: false
      });
    } catch(logErr) { console.error(logErr); }

    // إرسال الإيميل
    const emailSent = await sendCredentialsEmail(name, email, pass, 'amin');

    await fb.signOut(fb.auth);
    closeModal();
    toast(emailSent ? `تم إنشاء الأمين وإرسال الإيميل ✉️` : 'تم إنشاء الأمين (فشل إرسال الإيميل)', 'success');
  } catch(e) {
    console.error(e);
    if (e.code === 'auth/email-already-in-use') toast('البريد مستخدم من قبل', 'error');
    else toast('خطأ: ' + e.message, 'error');
  }
}

function openAminBuildingsModal(aminId) {
  editingItem = aminId;
  const amin = USERS_CACHE[aminId];
  selectedBuildings = Object.entries(BUILDINGS_CACHE).filter(([_,b]) => b.aminId === aminId).map(([bid]) => bid);

  const buildingsHtml = Object.entries(BUILDINGS_CACHE).map(([bid, b]) => `
    <label class="check-item ${selectedBuildings.includes(bid)?'selected':''}" onclick="toggleBuilding('${bid}', this, event)">
      <input type="checkbox" ${selectedBuildings.includes(bid)?'checked':''} data-bid="${bid}" onclick="event.stopPropagation()">
      <span class="check-item-label">🏢 ${escapeHtml(b.name)}</span>
    </label>`).join('') || '<div style="color:var(--gray-400);font-size:13px;text-align:center;padding:14px">لا توجد عمائر — أضف عمائر أولاً</div>';

  openModal(`<div class="modal-title">عمائر ${escapeHtml(amin.name)}</div>
    <div class="field"><label>العمائر تحت إشرافه</label><div class="check-list">${buildingsHtml}</div></div>
    <div style="display:flex;gap:8px">
      <button class="btn btn-ghost" onclick="closeModal()">إلغاء</button>
      <button class="btn btn-primary" onclick="saveAminBuildings()">حفظ</button>
    </div>`);
}

function toggleBuilding(bid, el, ev) {
  const cb = el.querySelector('input');
  if (ev.target !== cb) cb.checked = !cb.checked;
  if (cb.checked) {
    if (!selectedBuildings.includes(bid)) selectedBuildings.push(bid);
    el.classList.add('selected');
  } else {
    selectedBuildings = selectedBuildings.filter(x => x !== bid);
    el.classList.remove('selected');
  }
}

async function saveAminBuildings() {
  try {
    // Unassign all buildings previously assigned to this amin
    const unassigns = Object.entries(BUILDINGS_CACHE)
      .filter(([_,b]) => b.aminId === editingItem)
      .map(([bid]) => fb.updateDoc(fb.doc(fb.db, 'buildings', bid), { aminId: '' }));
    await Promise.all(unassigns);

    // Assign selected buildings to this amin
    const assigns = selectedBuildings.map(bid =>
      fb.updateDoc(fb.doc(fb.db, 'buildings', bid), { aminId: editingItem })
    );
    await Promise.all(assigns);

    await refreshCaches();
    closeModal();
    toast('تم الحفظ', 'success');
    renderManageAmins();
  } catch(e) { console.error(e); toast('خطأ', 'error'); }
}

/* ==================== AMIN: MANAGE SUPERVISORS ==================== */
function renderManageSupervisors() {
  const buildings = getBuildingsForUser();
  const supervisors = getSupervisorsForAmin(currentUser.uid);

  let html = `<h1 class="page-title display-font">مشرفي الطوابق</h1>
    <p class="page-subtitle">أضف مشرفين وحدد لكل واحد عمارته وطابقه</p>
    <div class="section-title"><h2>المشرفين (${supervisors.length})</h2>
      <button class="add-btn" onclick="openSupervisorModal()">+ إضافة مشرف</button></div>`;

  if (Object.keys(buildings).length === 0) {
    html += `<div class="empty-state"><div class="empty-state-icon">⚠️</div><div>لم يتم تعيين عمائر لك<br>تواصل مع المشرف العام</div></div>`;
  } else if (supervisors.length === 0) {
    html += `<div class="empty-state"><div class="empty-state-icon">👥</div><div>لا يوجد مشرفين<br>اضغط "+ إضافة مشرف"</div></div>`;
  } else {
    supervisors.forEach(([uid, s]) => {
      const b = buildings[s.building];
      html += `<div class="mgmt-card">
        <div class="mgmt-card-avatar">${s.initial || s.name[0]}</div>
        <div class="mgmt-card-info">
          <div class="mgmt-card-name">${escapeHtml(s.name)}</div>
          <div class="mgmt-card-meta">${escapeHtml(s.email)} • 🏢 ${b ? escapeHtml(b.name) : '—'} • طابق ${s.floor}</div>
        </div>
        <div class="mgmt-card-actions">
          <button class="icon-btn delete" onclick="deleteSupervisor('${uid}')" title="حذف المشرف">${iconTrash()}</button>
        </div>
      </div>`;
    });
  }
  document.getElementById('pageContent').innerHTML = html;
}

async function deleteSupervisor(uid) {
  const sup = USERS_CACHE[uid];
  if (!sup) return;
  if (!confirm(`متأكد من حذف المشرف "${sup.name}"؟\n\nملاحظة: حسابه لن يقدر يستخدم النظام بعدها.`)) return;
  try {
    await fb.deleteDoc(fb.doc(fb.db, 'users', uid));
    await logNotification('supervisor_deleted', `حذف المشرف: ${sup.name}`, { name: sup.name, by: currentUser.name });
    await refreshCaches();
    toast('تم حذف المشرف', 'success');
    renderManageSupervisors();
  } catch(e) { console.error(e); toast('خطأ في الحذف', 'error'); }
}

function openSupervisorModal() {
  const buildings = getBuildingsForUser();
  openModal(`<div class="modal-title">إضافة مشرف طوابق</div>
    <div style="background:var(--blue-soft);padding:12px;border-radius:10px;font-size:12px;color:var(--blue);margin-bottom:16px;line-height:1.7">
      <b>⚠️ هام:</b> المشرف راح يسجل دخوله بالبريد وكلمة المرور. شاركها معه بعد الإضافة.
    </div>
    <div class="field"><label>الاسم الكامل</label><input type="text" id="sName" placeholder="مثلاً: خالد"></div>
    <div class="field"><label>البريد الإلكتروني</label><input type="email" id="sEmail" placeholder="مثلاً: khalid@kfupm.edu.sa"></div>
    <div class="field"><label>كلمة المرور (6 أحرف على الأقل)</label><input type="text" id="sPass" placeholder="مثلاً: 123456"></div>
    <div class="field"><label>العمارة</label>
      <select id="sBuilding"><option value="">— اختر عمارة —</option>
        ${Object.entries(buildings).map(([bid, b]) => `<option value="${bid}">${escapeHtml(b.name)}</option>`).join('')}
      </select>
    </div>
    <div class="field"><label>الطابق</label><input type="number" id="sFloor" value="1" min="0" max="50"></div>
    <div style="display:flex;gap:8px">
      <button class="btn btn-ghost" onclick="closeModal()">إلغاء</button>
      <button class="btn btn-primary" onclick="saveSupervisor()">إضافة</button>
    </div>`);
}

async function saveSupervisor() {
  const name = document.getElementById('sName').value.trim();
  const email = document.getElementById('sEmail').value.trim();
  const pass = document.getElementById('sPass').value.trim();
  const building = document.getElementById('sBuilding').value;
  const floor = parseInt(document.getElementById('sFloor').value);
  if (!name || !email || !pass || !building || !floor) return toast('املأ كل البيانات', 'error');
  if (pass.length < 6) return toast('كلمة المرور يجب أن تكون 6 أحرف على الأقل', 'error');

  const aminUid = currentUser.uid;
  try {
    const cred = await fb.createUserWithEmailAndPassword(fb.auth, email, pass);
    await fb.setDoc(fb.doc(fb.db, 'users', cred.user.uid), {
      name, email, role: 'supervisor',
      initial: name[0], building, floor,
      aminId: aminUid,
      createdAt: new Date().toISOString()
    });
    try {
      await fb.addDoc(fb.collection(fb.db, 'notifications'), {
        type: 'supervisor_added',
        message: `إضافة مشرف طوابق: ${name}`,
        data: { name, email, building, floor },
        userId: aminUid,
        userName: currentUser?.name || '',
        userRole: 'amin',
        createdAt: new Date().toISOString(),
        read: false
      });
    } catch(logErr) { console.error(logErr); }

    const emailSent = await sendCredentialsEmail(name, email, pass, 'supervisor');

    await fb.signOut(fb.auth);
    closeModal();
    toast(emailSent ? `تم إنشاء المشرف وإرسال الإيميل ✉️` : 'تم إنشاء المشرف (فشل إرسال الإيميل)', 'success');
  } catch(e) {
    console.error(e);
    if (e.code === 'auth/email-already-in-use') toast('البريد مستخدم من قبل', 'error');
    else toast('خطأ: ' + e.message, 'error');
  }
}

/* ==================== NEW REPORT ==================== */
function renderNewReport() {
  if (!currentUser.building) {
    document.getElementById('pageContent').innerHTML = `<h1 class="page-title display-font">تقرير جديد</h1>
      <div class="empty-state"><div class="empty-state-icon">⚠️</div><div>لم يتم تعيين عمارة لك<br>تواصل مع الأمين</div></div>`;
    return;
  }
  const buildingName = BUILDINGS_CACHE[currentUser.building]?.name || '—';
  newReportData = { type:null, severity:null, imageData:null };

  document.getElementById('pageContent').innerHTML = `
    <h1 class="page-title display-font">تقرير جديد</h1>
    <p class="page-subtitle">${buildingName} • الطابق ${currentUser.floor}</p>
    <div class="field"><label>نوع التقرير</label>
      <div class="type-grid" id="typeGrid">
        ${Object.entries(REPORT_TYPES).map(([k,v]) => `<button class="type-btn" data-type="${k}" onclick="selectType('${k}')"><div class="type-btn-icon">${v.icon}</div><div class="type-btn-label">${v.label}</div></button>`).join('')}
      </div>
    </div>
    <div class="field"><label>العنوان</label><input type="text" id="reportTitle" placeholder="مثلاً: تسريب ماء"></div>
    <div class="field"><label>الوصف التفصيلي</label><textarea id="reportDesc" rows="4" placeholder="اشرح المشكلة..."></textarea></div>
    <div class="field"><label>الموقع داخل الطابق</label><input type="text" id="reportLoc" placeholder="مثلاً: غرفة 305"></div>
    <div class="field"><label>صورة (اختياري)</label>
      <div class="image-uploader" id="imgBox" onclick="document.getElementById('imgInput').click()">
        <div class="image-uploader-icon">📷</div>
        <div class="image-uploader-text">اضغط لرفع صورة</div>
      </div>
      <input type="file" id="imgInput" accept="image/*" style="display:none" onchange="handleImage(event)">
    </div>
    <div class="field"><label>درجة الأولوية</label>
      <div class="severity-grid" id="sevGrid">
        <button class="sev-btn low" data-sev="low" onclick="selectSev('low')">منخفضة</button>
        <button class="sev-btn med" data-sev="med" onclick="selectSev('med')">متوسطة</button>
        <button class="sev-btn high" data-sev="high" onclick="selectSev('high')">عاجلة</button>
      </div>
    </div>
    <button class="btn btn-primary" id="submitBtn" onclick="submitReport()">إرسال التقرير</button>`;
}

function selectType(t) {
  newReportData.type = t;
  document.querySelectorAll('#typeGrid .type-btn').forEach(b => b.classList.toggle('selected', b.dataset.type===t));
}
function selectSev(s) {
  newReportData.severity = s;
  document.querySelectorAll('#sevGrid .sev-btn').forEach(b => b.classList.toggle('selected', b.dataset.sev===s));
}

function handleImage(e) {
  const file = e.target.files[0];
  if (!file) return;
  if (file.size > 4 * 1024 * 1024) return toast('الصورة كبيرة (الحد 4 ميجا)', 'error');
  const reader = new FileReader();
  reader.onload = ev => {
    const img = new Image();
    img.onload = () => {
      const canvas = document.createElement('canvas');
      const maxW = 800;
      let w = img.width, h = img.height;
      if (w > maxW) { h = h * maxW / w; w = maxW; }
      canvas.width = w; canvas.height = h;
      canvas.getContext('2d').drawImage(img, 0, 0, w, h);
      newReportData.imageData = canvas.toDataURL('image/jpeg', 0.7);
      const box = document.getElementById('imgBox');
      box.classList.add('has-image');
      box.innerHTML = `<img src="${newReportData.imageData}" alt="">`;
    };
    img.src = ev.target.result;
  };
  reader.readAsDataURL(file);
}

async function submitReport() {
  const title = document.getElementById('reportTitle').value.trim();
  const desc = document.getElementById('reportDesc').value.trim();
  const loc = document.getElementById('reportLoc').value.trim();
  if (!newReportData.type) return toast('اختر نوع التقرير', 'error');
  if (!title) return toast('اكتب العنوان', 'error');
  if (!desc) return toast('اكتب الوصف', 'error');
  if (!newReportData.severity) return toast('اختر درجة الأولوية', 'error');

  const btn = document.getElementById('submitBtn');
  btn.disabled = true;
  btn.textContent = 'جاري الإرسال...';

  try {
    const num = await nextReportNumber();
    await fb.addDoc(fb.collection(fb.db, 'reports'), {
      number: num,
      type: newReportData.type, title, description: desc, location: loc,
      severity: newReportData.severity, image: newReportData.imageData || '',
      status: 'pending',
      supervisorId: currentUser.uid, supervisorName: currentUser.name,
      building: currentUser.building, floor: currentUser.floor,
      aminId: currentUser.aminId,
      createdAt: new Date().toISOString(), updatedAt: new Date().toISOString(),
      note: ''
    });
    await logNotification('report_new', `تقرير جديد #${num}: ${title}`, { number: num, title, building: currentUser.building });
    toast(`تم إرسال التقرير رقم #${num}`, 'success');
    setTimeout(() => goTo('myReports'), 1000);
  } catch(e) {
    console.error(e);
    toast('خطأ في الإرسال', 'error');
    btn.disabled = false;
    btn.textContent = 'إرسال التقرير';
  }
}

/* ==================== SEARCH ==================== */
function renderSearchReport() {
  document.getElementById('pageContent').innerHTML = `<h1 class="page-title display-font">بحث عن تقرير</h1>
    <p class="page-subtitle">ابحث برقم الطلب أو العنوان</p>
    <div class="search-bar"><input type="text" id="searchInput" placeholder="مثلاً: 1001" autofocus><button onclick="doSearch()">بحث</button></div>
    <div id="searchResults"></div>`;
  document.getElementById('searchInput').addEventListener('keypress', e => { if (e.key === 'Enter') doSearch(); });
}

async function doSearch() {
  const q = document.getElementById('searchInput').value.trim().toLowerCase();
  if (!q) return;
  const allReports = await loadReports();
  const reports = filterReportsForUser(allReports);
  const found = reports.filter(r =>
    String(r.number).includes(q) ||
    r.title.toLowerCase().includes(q) ||
    r.description.toLowerCase().includes(q)
  );
  document.getElementById('searchResults').innerHTML = found.length
    ? found.map(r => renderReportCard(r, canManageReports())).join('')
    : `<div class="empty-state"><div class="empty-state-icon">🔍</div><div>لا توجد نتائج</div></div>`;
}

function filterReportsForUser(reports) {
  if (isAdminLevel()) return reports;
  if (currentUser.role === 'amin') {
    const buildings = getBuildingsForUser();
    const ids = Object.keys(buildings);
    return reports.filter(r => ids.includes(r.building));
  }
  return reports.filter(r => r.supervisorId === currentUser.uid);
}

function canManageReports() {
  return currentUser.role === 'amin' || isAdminLevel();
}

/* ==================== REPORTS LIST ==================== */
async function renderMyReports() {
  const reports = (await loadReports()).filter(r => r.supervisorId === currentUser.uid);
  renderReportsList(reports, 'تقاريري', false);
}
async function renderReviewReports() {
  const buildings = getBuildingsForUser();
  const ids = Object.keys(buildings);
  const reports = (await loadReports()).filter(r => ids.includes(r.building));
  renderReportsList(reports, 'تقارير المشرفين', true);
}
async function renderAllReports() {
  const reports = await loadReports();
  renderReportsList(reports, 'كل التقارير', true);
}

function renderReportsList(reports, title, canManage) {
  const filters = [
    { id:'all', label:'الكل' },
    { id:'overdue', label:'⚠️ المتأخرة' },
    { id:'pending', label:'قيد المراجعة' },
    { id:'progress', label:'جاري الحل' },
    { id:'done', label:'تم الحل' },
  ];
  let filtered;
  if (currentFilter === 'all') filtered = reports;
  else if (currentFilter === 'overdue') filtered = reports.filter(r => isOverdue(r));
  else filtered = reports.filter(r => r.status === currentFilter);

  let html = `<h1 class="page-title display-font">${title}</h1>
    <p class="page-subtitle">${reports.length} تقرير</p>
    <div class="filter-tabs">${filters.map(f => `<button class="filter-tab ${currentFilter===f.id?'active':''}" onclick="setFilter('${f.id}')">${f.label}</button>`).join('')}</div>`;
  html += filtered.length === 0
    ? `<div class="empty-state"><div class="empty-state-icon">📭</div><div>لا توجد تقارير</div></div>`
    : filtered.map(r => renderReportCard(r, canManage)).join('');
  document.getElementById('pageContent').innerHTML = html;
}

function setFilter(f) { currentFilter = f; goTo(currentPage); }

function renderReportCard(r, canManage) {
  const type = REPORT_TYPES[r.type];
  const status = STATUS_MAP[r.status];
  const date = new Date(r.createdAt).toLocaleDateString('ar-SA');
  const time = new Date(r.createdAt).toLocaleTimeString('ar-SA', { hour:'2-digit', minute:'2-digit' });
  const sevLabel = { low:'منخفضة', med:'متوسطة', high:'عاجلة' }[r.severity];
  const sevColor = { low:'var(--green)', med:'var(--orange)', high:'var(--red)' }[r.severity];
  const overdue = isOverdue(r);
  const daysAgo = Math.floor((new Date() - new Date(r.createdAt)) / (1000*60*60*24));

  return `<div class="report-card ${status.brd} ${overdue?'overdue':''}">
    ${overdue ? `<div class="overdue-alert">🚨 هذا الطلب لم يحل منذ ${daysAgo} أيام</div>` : ''}
    <div class="report-head">
      <span class="report-number">#${r.number}</span>
      <span class="report-type ${type.tag}">${type.icon} ${type.label}</span>
      <span class="status-badge ${status.cls}">${status.label}</span>
    </div>
    <div class="report-title">${escapeHtml(r.title)}</div>
    <div class="report-desc">${escapeHtml(r.description)}</div>
    ${r.image ? `<img class="report-image-preview" src="${r.image}" onclick="viewImage('${r.id}')" alt="">` : ''}
    <div class="report-meta">
      <span>👤 ${escapeHtml(r.supervisorName)}</span>
      <span>🏢 ${escapeHtml(BUILDINGS_CACHE[r.building]?.name || r.building)}</span>
      <span>📍 ط${r.floor}${r.location ? ' - ' + escapeHtml(r.location) : ''}</span>
      <span>📅 ${date} ${time}</span>
      <span style="color:${sevColor};font-weight:700">⚡ ${sevLabel}</span>
    </div>
    ${r.note ? `<div style="margin-top:10px;padding:10px;background:var(--gray-50);border-radius:8px;font-size:13px"><b>ملاحظة:</b> ${escapeHtml(r.note)}</div>` : ''}
    ${canManage && r.status !== 'done' ? `<div class="report-actions">
      ${r.status === 'pending' ? `<button class="mini-btn btn-primary" onclick="updateStatus('${r.id}','progress')">بدء الحل</button>` : ''}
      <button class="mini-btn btn-success" onclick="updateStatus('${r.id}','done')">إنهاء</button>
      <button class="mini-btn btn-ghost" onclick="openNote('${r.id}')">ملاحظة</button>
    </div>` : ''}
  </div>`;
}

async function viewImage(rid) {
  const reports = await loadReports();
  const r = reports.find(x => x.id === rid);
  if (!r || !r.image) return;
  openModal(`<div class="modal-title">صورة التقرير #${r.number}</div>
    <img src="${r.image}" style="width:100%;border-radius:12px" alt="">
    <button class="btn btn-ghost" style="margin-top:12px" onclick="closeModal()">إغلاق</button>`);
}

async function updateStatus(id, status) {
  try {
    await fb.updateDoc(fb.doc(fb.db, 'reports', id), {
      status, updatedAt: new Date().toISOString()
    });
    toast('تم التحديث', 'success');
    goTo(currentPage);
  } catch(e) { console.error(e); toast('خطأ', 'error'); }
}

function openNote(id) {
  openModal(`<div class="modal-title">إضافة ملاحظة</div>
    <div class="field"><textarea id="noteText" rows="4" placeholder="اكتب ملاحظتك..."></textarea></div>
    <div style="display:flex;gap:8px">
      <button class="btn btn-ghost" onclick="closeModal()">إلغاء</button>
      <button class="btn btn-primary" onclick="saveNote('${id}')">حفظ</button>
    </div>`);
}

async function saveNote(id) {
  const note = document.getElementById('noteText').value.trim();
  try {
    await fb.updateDoc(fb.doc(fb.db, 'reports', id), { note });
    closeModal();
    toast('تم الحفظ', 'success');
    goTo(currentPage);
  } catch(e) { console.error(e); toast('خطأ', 'error'); }
}

/* ==================== EXPORTS ==================== */
function renderExports() {
  const amins = Object.entries(USERS_CACHE).filter(([_,u]) => u.role === 'amin');
  const sups = Object.entries(USERS_CACHE).filter(([_,u]) => u.role === 'supervisor');

  let html = `<h1 class="page-title display-font">تصدير Excel</h1>
    <p class="page-subtitle">حمل التقارير حسب الفلتر</p>
    <div class="export-card" onclick="exportAll()">
      <div class="export-icon">📊</div>
      <div class="mgmt-card-info"><div class="mgmt-card-name">كل التقارير</div><div class="mgmt-card-meta">تصدير شامل</div></div>
      ${iconDownload()}
    </div>
    <div class="section-title"><h2>حسب الأمين</h2></div>
    ${amins.length === 0 ? '<div style="color:var(--gray-400);text-align:center;padding:14px;font-size:13px">لا يوجد أمناء</div>' : amins.map(([uid, a]) => `
      <div class="export-card" onclick="exportByAmin('${uid}')">
        <div class="export-icon" style="background:var(--gold-soft);color:var(--orange)">👤</div>
        <div class="mgmt-card-info"><div class="mgmt-card-name">${escapeHtml(a.name)}</div><div class="mgmt-card-meta">كل عمائره</div></div>
        ${iconDownload()}
      </div>`).join('')}
    <div class="section-title"><h2>حسب العمارة</h2></div>
    ${Object.keys(BUILDINGS_CACHE).length === 0 ? '<div style="color:var(--gray-400);text-align:center;padding:14px;font-size:13px">لا توجد عمائر</div>' : Object.entries(BUILDINGS_CACHE).map(([id, b]) => `
      <div class="export-card" onclick="exportByBuilding('${id}')">
        <div class="export-icon" style="background:var(--blue-soft);color:var(--blue)">🏢</div>
        <div class="mgmt-card-info"><div class="mgmt-card-name">${escapeHtml(b.name)}</div><div class="mgmt-card-meta">${b.aminId ? 'الأمين: ' + escapeHtml(USERS_CACHE[b.aminId]?.name || '—') : 'غير معينة'}</div></div>
        ${iconDownload()}
      </div>`).join('')}
    <div class="section-title"><h2>حسب مشرف الطوابق</h2></div>
    ${sups.length === 0 ? '<div style="color:var(--gray-400);text-align:center;padding:14px;font-size:13px">لا يوجد مشرفين</div>' : sups.map(([uid, s]) => `
      <div class="export-card" onclick="exportBySupervisor('${uid}')">
        <div class="export-icon" style="background:var(--navy-deep);color:white">👷</div>
        <div class="mgmt-card-info"><div class="mgmt-card-name">${escapeHtml(s.name)}</div><div class="mgmt-card-meta">${escapeHtml(BUILDINGS_CACHE[s.building]?.name || '—')} • طابق ${s.floor}</div></div>
        ${iconDownload()}
      </div>`).join('')}`;
  document.getElementById('pageContent').innerHTML = html;
}

function exportToExcel(reports, filename) {
  if (reports.length === 0) return toast('لا توجد تقارير', 'error');
  const rows = reports.map(r => ({
    'رقم الطلب': r.number,
    'النوع': REPORT_TYPES[r.type]?.label || r.type,
    'العنوان': r.title,
    'الوصف': r.description,
    'الموقع': r.location || '',
    'الأولوية': { low:'منخفضة', med:'متوسطة', high:'عاجلة' }[r.severity],
    'الحالة': STATUS_MAP[r.status]?.label || r.status,
    'متأخر؟': isOverdue(r) ? 'نعم' : 'لا',
    'مشرف الطابق': r.supervisorName,
    'العمارة': BUILDINGS_CACHE[r.building]?.name || r.building,
    'الطابق': r.floor,
    'الأمين': USERS_CACHE[r.aminId]?.name || '',
    'تاريخ الإنشاء': new Date(r.createdAt).toLocaleString('ar-SA'),
    'آخر تحديث': new Date(r.updatedAt).toLocaleString('ar-SA'),
    'الملاحظة': r.note || '',
    'يحتوي صورة؟': r.image ? 'نعم' : 'لا'
  }));
  const ws = XLSX.utils.json_to_sheet(rows);
  ws['!cols'] = Object.keys(rows[0]).map(() => ({ wch: 18 }));
  const wb = XLSX.utils.book_new();
  wb.Workbook = { Views: [{ RTL: true }] };
  XLSX.utils.book_append_sheet(wb, ws, 'التقارير');
  XLSX.writeFile(wb, filename + '.xlsx');
  toast(`تم تنزيل ${reports.length} تقرير`, 'success');
}

async function exportAll() {
  const reports = await loadReports();
  exportToExcel(reports, `كل_التقارير_${new Date().toISOString().slice(0,10)}`);
}
async function exportByAmin(aminId) {
  const reports = await loadReports();
  const ids = Object.entries(BUILDINGS_CACHE).filter(([_,b]) => b.aminId === aminId).map(([id]) => id);
  exportToExcel(reports.filter(r => ids.includes(r.building)), `تقارير_${USERS_CACHE[aminId]?.name || aminId}`);
}
async function exportByBuilding(bid) {
  const reports = await loadReports();
  exportToExcel(reports.filter(r => r.building === bid), `تقارير_${BUILDINGS_CACHE[bid]?.name || bid}`);
}
async function exportBySupervisor(uid) {
  const reports = await loadReports();
  exportToExcel(reports.filter(r => r.supervisorId === uid), `تقارير_${USERS_CACHE[uid]?.name || uid}`);
}

/* ==================== UTILITIES ==================== */
function escapeHtml(s) { return String(s||'').replace(/[&<>"']/g, m => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m])); }
function toast(msg, type='') { const t = document.getElementById('toast'); t.textContent = msg; t.className = 'toast show ' + type; setTimeout(() => t.classList.remove('show'), 2500); }
function openModal(html) { document.getElementById('modal').classList.add('active'); document.getElementById('modalContent').innerHTML = html; }
function closeModal() { document.getElementById('modal').classList.remove('active'); editingItem = null; selectedBuildings = []; }

function iconHome() { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 9L12 2L21 9V20C21 20.5 20.8 21 20.4 21.4C20 21.8 19.5 22 19 22H5C4.5 22 4 21.8 3.6 21.4C3.2 21 3 20.5 3 20V9Z"/><path d="M9 22V12H15V22"/></svg>`; }
function iconPlus() { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"><path d="M12 5V19M5 12H19"/></svg>`; }
function iconList() { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><path d="M8 6H21M8 12H21M8 18H21M3 6H3.01M3 12H3.01M3 18H3.01"/></svg>`; }
function iconCheck() { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>`; }
function iconSearch() { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>`; }
function iconUsers() { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 21V19C17 17.9 16.6 16.9 15.8 16.2C15 15.4 14 15 13 15H5C4 15 3 15.4 2.2 16.2C1.4 16.9 1 17.9 1 19V21"/><circle cx="9" cy="7" r="4"/></svg>`; }
function iconDownload() { return `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15V19C21 19.5 20.8 20 20.4 20.4C20 20.8 19.5 21 19 21H5C4.5 21 4 20.8 3.6 20.4C3.2 20 3 19.5 3 19V15"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>`; }
function iconArrow() { return `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="15 18 9 12 15 6"/></svg>`; }
function iconEdit() { return `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M11 4H4C3.5 4 3 4.2 2.6 4.6C2.2 5 2 5.5 2 6V20C2 20.5 2.2 21 2.6 21.4C3 21.8 3.5 22 4 22H18C18.5 22 19 21.8 19.4 21.4C19.8 21 20 20.5 20 20V13"/><path d="M18.5 2.5C18.9 2.1 19.4 1.9 19.9 1.9C20.4 1.9 20.9 2.1 21.3 2.5C21.7 2.9 21.9 3.4 21.9 3.9C21.9 4.4 21.7 4.9 21.3 5.3L12 14.6L8 15.6L9 11.6L18.5 2.5Z"/></svg>`; }
function iconTrash() { return `<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="3 6 5 6 21 6"/><path d="M19 6V20C19 20.5 18.8 21 18.4 21.4C18 21.8 17.5 22 17 22H7C6.5 22 6 21.8 5.6 21.4C5.2 21 5 20.5 5 20V6M8 6V4C8 3.5 8.2 3 8.6 2.6C9 2.2 9.5 2 10 2H14C14.5 2 15 2.2 15.4 2.6C15.8 3 16 3.5 16 4V6"/></svg>`; }
function iconBell() { return `<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 8A6 6 0 0 0 6 8C6 15 3 17 3 17H21C21 17 18 15 18 8Z"/><path d="M13.73 21C13.55 21.3 13.31 21.56 13.02 21.74C12.73 21.91 12.39 22 12.05 22C11.71 22 11.38 21.91 11.09 21.74C10.8 21.56 10.56 21.3 10.38 21"/></svg>`; }

document.getElementById('loginPass')?.addEventListener('keypress', e => { if (e.key === 'Enter') doLogin(); });
</script>
</body>
</html>
