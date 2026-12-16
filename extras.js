/* ============================================================================
   extras.js — إضافات منظومة العماد (بتتحمل بعد السكريبت الأساسي، ومبتغيرش فيه حاجة)
   1 إحصائيات | 2 تنبيهات | 3 ملخص واتساب | 4 سجل العمليات والنسخ الاحتياطي
   5 حالة الوصول | 6 تقرير شهري Excel | 7 زرار واتساب للسواق | 9 إدارة المستخدمين
   ============================================================================ */
(function () {
  "use strict";
  if (typeof show !== "function" || typeof records === "undefined") {
    console.error("extras.js: السكريبت الأساسي مش موجود");
    return;
  }

  /* ---------------------------------------------------------------- أدوات */
  const X = { page: "stats", range: 7, logs: [], logQ: "" };
  const isMgr = () => canManageDrivers();
  const isAdminUser = () => (store.get("session") || {}).role === "admin";
  const DIG = "٠١٢٣٤٥٦٧٨٩";
  const west = s => String(s == null ? "" : s).replace(/[٠-٩]/g, d => DIG.indexOf(d));
  const digits = s => west(s).replace(/\D/g, "");
  const norm = s => String(s == null ? "" : s).replace(/\s+/g, " ").trim().toLowerCase();
  const words = s => String(s || "").trim().split(/\s+/).filter(Boolean).length;
  const regIso = r => normalizeIsoDate(r.created_at);
  const booked = r => Boolean(String(r.ferry_name || "").trim() || String(r.manifest_date || "").trim());
  const arrived = r => Boolean(String(r.arrival_date || "").trim());
  const inRange = (iso, days) => !!iso && iso >= isoDateOffset(-(days - 1)) && iso <= isoDateOffset(0);
  const mIso = m => normalizeIsoDate(m.manifest_iso) || normalizeIsoDate(m.manifest_date);
  const fLabel = n => (String(n || "").trim() || "بدون اسم");
  const $q = (sel, root) => (root || document).querySelector(sel);

  function topCounts(list, keyFn, limit) {
    const m = {};
    list.forEach(r => { const k = String(keyFn(r) || "").trim() || "—"; m[k] = (m[k] || 0) + 1; });
    return Object.entries(m).sort((a, b) => b[1] - a[1]).slice(0, limit);
  }

  async function copyText(t) {
    try { await navigator.clipboard.writeText(t); }
    catch (e) {
      const ta = document.createElement("textarea");
      ta.value = t; ta.style.cssText = "position:fixed;opacity:0;top:0";
      document.body.appendChild(ta); ta.select();
      try { document.execCommand("copy"); } catch (e2) { /* ignore */ }
      ta.remove();
    }
    toast("تم نسخ النص، الصقه في الواتساب", "ok");
  }
  const openWa = t => window.open("https://wa.me/?text=" + encodeURIComponent(t), "_blank", "noopener");

  function waNumber(raw) {
    let d = west(raw).replace(/[^\d+]/g, "");
    if (!d) return "";
    if (d[0] === "+") d = d.slice(1);
    else if (d.startsWith("00")) d = d.slice(2);
    else if (d[0] === "0") d = "20" + d.slice(1);
    return /^\d{8,15}$/.test(d) ? d : "";
  }

  function download(buf, name) {
    const url = URL.createObjectURL(new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    const a = document.createElement("a");
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10000);
  }

  /* ------------------------------------------------------------------ CSS */
  const css = document.createElement("style");
  css.textContent = `
  .xpills{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px;align-items:center}
  .xpill{padding:6px 14px;border-radius:999px;border:1px solid var(--btn-sec-border,#999);background:rgba(255,255,255,.45);color:var(--ink);font-weight:700;font-size:13px;cursor:pointer;box-shadow:none}
  html[data-theme=dark] .xpill{background:rgba(255,255,255,.06)}
  .xpill.on{background:var(--btn-primary-bg);color:var(--btn-primary-ink);border-color:var(--btn-primary-bg)}
  .xcount{display:inline-block;min-width:20px;padding:0 6px;margin-inline-start:6px;border-radius:999px;background:var(--bad);color:#fff;font-size:11px;line-height:18px}
  .xgrid2{display:grid;grid-template-columns:repeat(auto-fit,minmax(280px,1fr));gap:14px}
  .xgrid2 .card{margin-bottom:0}
  .xbars{display:flex;align-items:flex-end;gap:4px;height:160px;padding-top:6px}
  .xbar{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:flex-end;min-width:0;height:100%}
  .xbar i{display:block;width:100%;max-width:28px;border-radius:6px 6px 0 0;background:linear-gradient(180deg,var(--accent-blue),var(--accent-purple));min-height:2px}
  .xbar b{font-size:10.5px;margin-bottom:2px}
  .xbar small{font-size:10px;color:var(--muted);margin-top:4px;white-space:nowrap}
  .xhrow{display:flex;align-items:center;gap:8px;margin:7px 0;font-size:13px}
  .xhrow .n{width:36%;min-width:90px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:700}
  .xhrow .t{flex:1;height:10px;background:rgba(11,18,32,.08);border-radius:999px;overflow:hidden}
  .xhrow .t i{display:block;height:100%;background:var(--accent-blue);border-radius:999px}
  .xhrow b{width:34px;text-align:end}
  .x-wa{display:inline-flex;align-items:center;justify-content:center;margin-inline-start:6px;padding:1px 7px;border-radius:999px;background:rgba(16,185,129,.16);border:1px solid rgba(16,185,129,.4);color:var(--good);font-size:12px;font-weight:700;text-decoration:none;font-family:inherit}
  .x-wa:hover{background:var(--good);color:#fff}
  .x-arr{display:inline-flex;align-items:center;gap:6px;flex-wrap:wrap}
  .x-arr button{padding:2px 9px;font-size:11.5px}
  .xalert-group{margin-bottom:12px}
  .xalert-group h4{margin:0 0 6px;font-size:14px;display:flex;align-items:center;gap:8px;flex-wrap:wrap}
  .xalert-row{display:flex;align-items:center;justify-content:space-between;gap:8px;padding:6px 10px;border:1px solid var(--line-subtle);border-radius:10px;margin-bottom:5px;background:rgba(255,255,255,.4);font-size:13px}
  html[data-theme=dark] .xalert-row{background:rgba(15,28,42,.45)}
  .xalert-row button{padding:3px 10px;font-size:12px}
  .xok{padding:18px;text-align:center;color:var(--good);font-weight:800}
  .xform{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:10px;align-items:end}
  .xmuted{color:var(--muted);font-size:12.5px}
  .xlog td{font-size:12.5px}
  `;
  document.head.appendChild(css);

  /* ---------------------------------------------------------- هيكل الصفحة */
  const nav = $("mainNav");
  const tab = document.createElement("button");
  tab.className = "nav-tab hidden";
  tab.id = "tabXtra";
  tab.dataset.view = "xtra";
  tab.textContent = "🛠️ التقارير والإدارة";
  nav.appendChild(tab);

  const sec = document.createElement("section");
  sec.id = "xtra";
  sec.className = "hidden view-anim";
  sec.innerHTML = `
  <div class="xpills" id="xPills">
    <button type="button" class="xpill on" data-xp="stats">📈 الإحصائيات</button>
    <button type="button" class="xpill" data-xp="alerts">⚠️ التنبيهات<span class="xcount hidden" id="xAlertCount">0</span></button>
    <button type="button" class="xpill" data-xp="reports">📥 تقرير شهري</button>
    <button type="button" class="xpill" data-xp="users" id="xpUsers">👥 المستخدمين</button>
    <button type="button" class="xpill" data-xp="logs">🧾 السجل والنسخ</button>
    <button type="button" class="ghost" id="xRefresh" style="margin-inline-start:auto">🔄 تحديث</button>
  </div>

  <div id="xp_stats">
    <div class="stats" id="xsKpis"></div>
    <div class="card">
      <div class="row" style="justify-content:space-between;margin-bottom:10px">
        <h3 style="margin:0">📊 التسجيل اليومي</h3>
        <div class="row">
          <select id="xsRange" style="width:auto"><option value="7">آخر 7 أيام</option><option value="14">آخر 14 يوم</option><option value="30">آخر 30 يوم</option></select>
          <button type="button" class="ghost" id="xsCopy">📋 نسخ ملخص اليوم</button>
          <button type="button" id="xsWa">📲 واتساب</button>
        </div>
      </div>
      <div class="xbars" id="xsBars"></div>
    </div>
    <div class="xgrid2">
      <div class="card"><h3 style="margin-top:0">🏢 أكتر الشركات</h3><div id="xsCo"></div></div>
      <div class="card"><h3 style="margin-top:0">📍 أكتر الوجهات</h3><div id="xsDest"></div></div>
      <div class="card"><h3 style="margin-top:0">🚢 السواقين على كل عبارة</h3><div id="xsFerry"></div></div>
    </div>
  </div>

  <div id="xp_alerts" class="hidden">
    <div class="card">
      <div class="row" style="margin-bottom:10px">
        <label for="xaRange" style="margin:0">فحص التسجيلات:</label>
        <select id="xaRange" style="width:auto"><option value="7">آخر 7 أيام</option><option value="30">آخر 30 يوم</option><option value="0">كل الأيام</option></select>
        <label for="xaDelay" style="margin:0">سواق مسجل ولسه مش محجوز بعد:</label>
        <select id="xaDelay" style="width:auto"><option value="1">يوم</option><option value="2" selected>يومين</option><option value="3">3 أيام</option><option value="5">5 أيام</option><option value="7">أسبوع</option></select>
      </div>
      <div id="xaBody"></div>
    </div>
  </div>

  <div id="xp_reports" class="hidden">
    <div class="card">
      <h3 style="margin-top:0">📥 تقرير شهري بالشركات (Excel)</h3>
      <p class="xmuted">بيطلع ملف فيه ورقة ملخص، وورقة لكل شركة فيها سواقين الشهر.</p>
      <div class="xform">
        <div><label for="xrMonth">الشهر</label><input type="month" id="xrMonth"></div>
        <div><label for="xrCo">الشركة</label><select id="xrCo"></select></div>
        <button type="button" id="xrGo">📥 تنزيل التقرير</button>
      </div>
      <div class="xmuted" id="xrInfo" style="margin-top:10px"></div>
    </div>
  </div>

  <div id="xp_users" class="hidden">
    <div class="card">
      <h3 style="margin-top:0">➕ إضافة مستخدم</h3>
      <div class="xform">
        <div><label for="xuName">اسم الدخول (إنجليزي بدون مسافات)</label><input id="xuName" autocomplete="off"></div>
        <div><label for="xuFull">الاسم الظاهر</label><input id="xuFull" autocomplete="off"></div>
        <div><label for="xuRole">الدور</label><select id="xuRole"><option value="employee">مكتب</option><option value="owner">مدير (زي الحوفي)</option><option value="admin">أدمن</option></select></div>
        <div><label for="xuPass">كلمة المرور (6 حروف على الأقل)</label><input id="xuPass" type="text" autocomplete="off"></div>
        <button type="button" id="xuAdd">➕ إضافة</button>
      </div>
      <p class="xmuted">اليوزر emp بيفضل للعرض فقط (ده متظبط بالاسم في الكود).</p>
    </div>
    <div class="card">
      <h3 style="margin-top:0">👥 المستخدمين</h3>
      <div class="tbl"><table><thead><tr><th>اسم الدخول</th><th>الاسم</th><th>الدور</th><th>الحالة</th><th>إجراءات</th></tr></thead><tbody id="xuList"></tbody></table></div>
    </div>
  </div>

  <div id="xp_logs" class="hidden">
    <div class="card" id="xbBox">
      <h3 style="margin-top:0">💾 النسخ الاحتياطي</h3>
      <div class="row" style="margin-bottom:8px"><button type="button" id="xbNow">💾 خد نسخة احتياطية دلوقتي</button><span class="xmuted">فيه نسخة تلقائية كل يوم الساعة 3 الفجر لو فعّلت setupDailyBackup. بنحتفظ بآخر 14 نسخة.</span></div>
      <div id="xbList" class="xmuted"></div>
    </div>
    <div class="card">
      <div class="row" style="justify-content:space-between;margin-bottom:10px">
        <h3 style="margin:0">🧾 سجل العمليات (آخر 400)</h3>
        <input id="xlQ" placeholder="ابحث باليوزر أو الاسم أو العملية…" style="max-width:320px">
      </div>
      <div class="tbl" style="max-height:60vh;overflow:auto"><table class="xlog"><thead><tr><th>الوقت</th><th>المستخدم</th><th>العملية</th><th>الهدف</th><th>التفاصيل</th><th>النتيجة</th></tr></thead><tbody id="xlBody"></tbody></table></div>
    </div>
  </div>`;
  $q("main").appendChild(sec);

  /* ------------------------------------- التحكم في التنقل (من غير ما نغير الأصلي) */
  const _show = show;
  show = function (view) {
    if (view !== "xtra") {
      sec.classList.add("hidden");
      _show(view);
      tab.classList.toggle("hidden", !isMgr());
      return;
    }
    if (!isMgr()) { _show("manifests"); tab.classList.add("hidden"); return; }
    _show("manifests");          // بيظبط الهيدر والأزرار
    $("manifests").classList.add("hidden");
    sec.classList.remove("hidden");
    sec.classList.remove("view-anim"); void sec.offsetWidth; sec.classList.add("view-anim");
    document.querySelectorAll(".nav-tab").forEach(b => b.classList.toggle("active", b === tab));
    tab.classList.remove("hidden");
    setPage(X.page);
  };

  const _load = loadAllData;
  loadAllData = async function (a) {
    await _load(a);
    if (!sec.classList.contains("hidden")) renderXtra();
  };

  $("xPills").addEventListener("click", e => {
    const b = e.target.closest(".xpill");
    if (b) setPage(b.dataset.xp);
  });
  $("xRefresh").onclick = () => busy($("xRefresh"), "جارِ التحديث", async () => {
    await loadAllData(false);
    if (X.page === "users") await loadUsers();
    if (X.page === "logs") await loadLogs();
  });

  function setPage(p) {
    if (p === "users" && !isAdminUser()) p = "stats";
    X.page = p;
    $("xpUsers").classList.toggle("hidden", !isAdminUser());
    document.querySelectorAll("#xPills .xpill").forEach(b => b.classList.toggle("on", b.dataset.xp === p));
    ["stats", "alerts", "reports", "users", "logs"].forEach(k => $("xp_" + k).classList.toggle("hidden", k !== p));
    renderXtra();
    if (p === "users") loadUsers().catch(err => toast(err.message, "err"));
    if (p === "logs") { loadLogs().catch(err => toast(err.message, "err")); loadBackups(); }
  }

  function renderXtra() {
    $("xpUsers").classList.toggle("hidden", !isAdminUser());
    const alerts = computeAlerts();
    const c = alerts.total;
    $("xAlertCount").textContent = c > 99 ? "99+" : c;
    $("xAlertCount").classList.toggle("hidden", !c);
    if (X.page === "stats") renderStats();
    if (X.page === "alerts") renderAlerts(alerts);
    if (X.page === "reports") renderReportInfo();
  }

  /* ============================================================ 1) إحصائيات */
  function kpi(cls, label, val, ico) {
    return `<div class="card stat ${cls}"><div class="stat-info"><span>${label}</span><strong>${val}</strong></div><div class="stat-ico">${ico}</div></div>`;
  }
  function barRows(pairs, empty) {
    if (!pairs.length) return `<div class="xmuted">${empty}</div>`;
    const max = Math.max(...pairs.map(p => p[1]), 1);
    return pairs.map(([n, v]) => `<div class="xhrow"><span class="n" title="${esc(n)}">${esc(n)}</span><span class="t"><i style="width:${Math.max(4, v / max * 100)}%"></i></span><b>${v}</b></div>`).join("");
  }
  function renderStats() {
    const days = X.range;
    const tIso = isoDateOffset(0), tDD = toDDMM(tIso);
    const nBooked = records.filter(booked).length;
    const nArrived = records.filter(arrived).length;
    const nWaiting = records.filter(r => booked(r) && !arrived(r)).length;
    const mToday = manifests.filter(m => toDDMM(m.manifest_date) === tDD);
    const drvToday = mToday.reduce((a, m) => a + (m.items || []).length, 0);
    $("xsKpis").innerHTML =
      kpi("kpi-coral", "مسجل النهاردة", records.filter(r => regIso(r) === tIso).length, "📅") +
      kpi("kpi-teal", "إجمالي السواقين", records.length, "📋") +
      kpi("kpi-violet", "محجوز على عبارة", nBooked, "🚢") +
      kpi("kpi-amber", "لسه مش محجوز", records.length - nBooked, "⏳") +
      kpi("kpi-violet", "وصل", nArrived, "✅") +
      kpi("kpi-amber", "محجوز ولسه موصلش", nWaiting, "🚚") +
      kpi("kpi-teal", "كشوفات النهاردة", mToday.length, "🧾") +
      kpi("kpi-coral", "سواقين في كشوفات النهاردة", drvToday, "👥");

    const perDay = {};
    records.forEach(r => { const d = regIso(r); if (d) perDay[d] = (perDay[d] || 0) + 1; });
    const cols = [];
    for (let i = days - 1; i >= 0; i--) { const d = isoDateOffset(-i); cols.push([d, perDay[d] || 0]); }
    const max = Math.max(...cols.map(c => c[1]), 1);
    const step = days > 14 ? 3 : 1;
    $("xsBars").innerHTML = cols.map(([d, v], i) =>
      `<div class="xbar" title="${esc(d)}: ${v}"><b>${v || ""}</b><i style="height:${v ? Math.max(4, v / max * 100) : 1}%"></i><small>${i % step === 0 || i === cols.length - 1 ? d.slice(8) + "/" + d.slice(5, 7) : "&nbsp;"}</small></div>`).join("");

    const rng = records.filter(r => inRange(regIso(r), days));
    $("xsCo").innerHTML = barRows(topCounts(rng, r => r.company || "بدون شركة", 8), "لا توجد تسجيلات في الفترة");
    $("xsDest").innerHTML = barRows(topCounts(rng.filter(r => String(r.destination || "").trim()), r => r.destination, 8), "لا توجد وجهات مسجلة في الفترة");
    const ferry = {};
    manifests.filter(m => inRange(mIso(m), days)).forEach(m => { const k = fLabel(m.ferry_name); ferry[k] = (ferry[k] || 0) + (m.items || []).length; });
    $("xsFerry").innerHTML = barRows(Object.entries(ferry).sort((a, b) => b[1] - a[1]).slice(0, 8), "لا توجد كشوفات في الفترة");
  }
  $("xsRange").onchange = () => { X.range = Number($("xsRange").value) || 7; renderStats(); };

  /* ====================================================== 3) ملخص الواتساب */
  function daySummaryText() {
    const tIso = isoDateOffset(0), tDD = toDDMM(tIso);
    const today = records.filter(r => regIso(r) === tIso);
    const mToday = manifests.filter(m => toDDMM(m.manifest_date) === tDD);
    const L = [];
    L.push(`📊 ملخص يوم ${tDD} — العماد للتخليص الجمركي`);
    L.push(`• مسجل النهاردة: ${today.length} سائق`);
    L.push(`• إجمالي المسجلين: ${records.length}`);
    L.push(`• محجوز: ${records.filter(booked).length} | غير محجوز: ${records.filter(r => !booked(r)).length}`);
    L.push(`• وصل: ${records.filter(arrived).length} | محجوز ولسه موصلش: ${records.filter(r => booked(r) && !arrived(r)).length}`);
    if (mToday.length) {
      L.push("", "🚢 كشوفات النهاردة:");
      mToday.forEach(m => L.push(`• ${fLabel(m.ferry_name)}: ${(m.items || []).length} سائق`));
    }
    const cos = topCounts(today, r => r.company || "بدون شركة", 10);
    if (cos.length) {
      L.push("", "🏢 تسجيل النهاردة حسب الشركة:");
      cos.forEach(([n, v]) => L.push(`• ${n}: ${v}`));
    }
    return L.join("\n");
  }
  function manifestText(dayKey) {
    const list = manifests.filter(m => (toDDMM(m.manifest_date) || "بدون-تاريخ") === dayKey);
    const L = [`🚢 كشف يوم ${dayKey} — العماد للتخليص الجمركي`];
    list.forEach(m => {
      const items = m.items || [];
      L.push("", `— ${fLabel(m.ferry_name)} (${items.length} سائق) —`);
      items.forEach((raw, i) => {
        const it = liveItem(raw);
        const parts = [it.full_name || "بدون اسم"];
        if (it.transport_license) parts.push("ر ن " + it.transport_license);
        if (it.trailer_license) parts.push("ر م " + it.trailer_license);
        if (it.company) parts.push(it.company);
        if (it.institution) parts.push(it.institution);
        L.push(`${i + 1}. ${parts.join(" | ")}`);
      });
    });
    L.push("", `الإجمالي: ${list.reduce((a, m) => a + (m.items || []).length, 0)} سائق`);
    return L.join("\n");
  }
  $("xsCopy").onclick = () => copyText(daySummaryText());
  $("xsWa").onclick = () => openWa(daySummaryText());

  /* ===================================================== 2) التنبيهات */
  function computeAlerts() {
    const range = Number(($("xaRange") || {}).value || 7);
    const delay = Number(($("xaDelay") || {}).value || 2);
    const list = range ? records.filter(r => inRange(regIso(r), range)) : records.slice();
    const groups = [];
    const add = (key, title, level, rows, extra) => { if (rows.length) groups.push({ key, title, level, rows, extra }); };

    // تكرار في نفس اليوم: نفس الاسم، أو نفس ر ن
    const dup = (kfn, title, key) => {
      const m = {};
      list.forEach(r => { const k = kfn(r); if (k) (m[k] = m[k] || []).push(r); });
      const rows = [];
      Object.values(m).forEach(g => { if (g.length > 1) g.forEach(r => rows.push(r)); });
      add(key, title, "bad", rows);
    };
    dup(r => regIso(r) && norm(r.full_name) ? regIso(r) + "|" + norm(r.full_name) : "", "🔁 نفس الاسم متسجل أكتر من مرة في نفس اليوم", "dupName");
    dup(r => regIso(r) && digits(r.transport_license) ? regIso(r) + "|" + digits(r.transport_license) : "", "🔁 نفس رخصة النقل (ر ن) متسجلة أكتر من مرة في نفس اليوم", "dupRn");

    add("short", "✍️ الاسم مش رباعي", "warn", list.filter(r => r.full_name && words(r.full_name) < 4));
    add("noName", "❓ بدون اسم", "bad", list.filter(r => !String(r.full_name || "").trim()));
    add("noRn", "🔢 بدون ر ن (رخصة النقل)", "warn", list.filter(r => !digits(r.transport_license)));
    add("noRm", "🔢 بدون ر م (رخصة المقطورة)", "warn", list.filter(r => !digits(r.trailer_license)));
    add("noCo", "🏢 بدون شركة", "warn", list.filter(r => !String(r.company || "").trim()));
    add("noDest", "📍 بدون وجهة", "warn", list.filter(r => !String(r.destination || "").trim()));
    add("noDocs", "📎 بدون مستندات محفوظة", "info", list.filter(r => !r.has_docs));

    const limit = isoDateOffset(-delay);
    add("late", `⏳ مسجل من ${delay} يوم أو أكتر ولسه مش محجوز`, "bad",
      list.filter(r => !booked(r) && regIso(r) && regIso(r) <= limit).sort((a, b) => regIso(a).localeCompare(regIso(b))));

    const total = groups.filter(g => g.level !== "info").reduce((a, g) => a + g.rows.length, 0);
    return { groups, total };
  }
  function renderAlerts(al) {
    const box = $("xaBody");
    const real = al.groups;
    if (!real.length) { box.innerHTML = `<div class="xok">✅ مفيش أي تنبيه، كل حاجة تمام</div>`; return; }
    const col = { bad: "var(--bad)", warn: "var(--amber)", info: "var(--muted)" };
    box.innerHTML = real.map(g => `
      <div class="xalert-group">
        <h4><span style="color:${col[g.level]}">${g.title}</span><span class="badge ${g.level === "bad" ? "unbooked" : "booked"}">${g.rows.length}</span></h4>
        ${g.rows.slice(0, 40).map(r => `<div class="xalert-row"><span><b>${esc(r.full_name || "بدون اسم")}</b> — ${esc(r.company || "بدون شركة")} — ${esc(toDDMM(r.created_at) || "")}</span><button type="button" class="ghost" data-open="${esc(r.full_name || "")}" data-rid="${esc(idOf(r))}">🔍 فتح</button></div>`).join("")}
        ${g.rows.length > 40 ? `<div class="xmuted">… و ${g.rows.length - 40} تانيين (ضيّق الفحص أو افتح البحث في السواقين)</div>` : ""}
      </div>`).join("");
  }
  ["xaRange", "xaDelay"].forEach(id => $(id).onchange = () => renderXtra());
  $("xaBody").addEventListener("click", e => {
    const b = e.target.closest("[data-open]");
    if (!b) return;
    openDriver(b.dataset.open);
  });
  function openDriver(name) {
    show("manifests");
    const pill = $q('.pill[data-sub="mDrivers"]');
    if (pill) pill.click();
    const reset = $("dReset");
    if (reset) reset.click();
    $("dQ").value = name;
    renderDriversLookup();
  }

  /* ================================================== 6) تقرير شهري Excel */
  function monthRecords() {
    const m = $("xrMonth").value;
    return m ? records.filter(r => regIso(r).startsWith(m)) : [];
  }
  function renderReportInfo() {
    if (!$("xrMonth").value) $("xrMonth").value = isoDateOffset(0).slice(0, 7);
    const cur = $("xrCo").value;
    const cos = [...new Set(records.map(r => r.company || "بدون شركة"))].sort();
    $("xrCo").innerHTML = `<option value="">كل الشركات (ورقة لكل شركة)</option>` + cos.map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join("");
    $("xrCo").value = cos.includes(cur) ? cur : "";
    const list = monthRecords();
    const co = $("xrCo").value;
    const n = co ? list.filter(r => (r.company || "بدون شركة") === co).length : list.length;
    $("xrInfo").textContent = `عدد السواقين في الشهر المختار: ${n}`;
  }
  ["xrMonth", "xrCo"].forEach(id => $(id).onchange = renderReportInfo);

  const RED = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF7474" } };
  const thin = { style: "thin", color: { argb: "FF000000" } };
  const BORDER = { top: thin, bottom: thin, left: thin, right: thin };
  const COLS = [["م", 6], ["تاريخ التسجيل", 14], ["الاسم", 34], ["رقم الفاتورة", 14], ["الوجهة", 16], ["التليفون", 16], ["الحمولة", 16],
    ["ر ن", 12], ["ر م", 12], ["المؤسسة", 20], ["العبارة", 14], ["تاريخ الكشف", 13], ["تاريخ الوصول", 13]];
  function safeSheetName(name, used) {
    let base = String(name || "شركة").replace(/[\\/?*[\]:]/g, "-").slice(0, 28) || "شركة";
    let n = base, i = 2;
    while (used.has(n.toLowerCase())) n = base.slice(0, 26) + "-" + i++;
    used.add(n.toLowerCase());
    return n;
  }
  function styleCell(c, o) {
    c.font = { name: "Arial", size: o.size || 12, bold: true, color: { argb: o.color || "FF000000" } };
    c.alignment = { horizontal: "center", vertical: "middle", wrapText: false, readingOrder: "rtl" };
    c.border = BORDER;
    if (o.fill) c.fill = RED;
  }
  async function exportMonthly() {
    if (typeof ExcelJS === "undefined") throw new Error("مكتبة الإكسيل لسه بتحمل، جرب تاني بعد ثواني");
    const month = $("xrMonth").value;
    if (!month) throw new Error("اختار الشهر");
    await loadAllData(false);
    const co = $("xrCo").value;
    let list = monthRecords();
    if (co) list = list.filter(r => (r.company || "بدون شركة") === co);
    if (!list.length) throw new Error("مفيش سواقين متسجلين في الشهر ده");
    const byCo = {};
    list.forEach(r => { const k = r.company || "بدون شركة"; (byCo[k] = byCo[k] || []).push(r); });
    const names = Object.keys(byCo).sort((a, b) => byCo[b].length - byCo[a].length);

    const wb = new ExcelJS.Workbook();
    const used = new Set();
    const sum = wb.addWorksheet(safeSheetName("ملخص", used), { views: [{ rightToLeft: true }] });
    sum.columns = [{ width: 34 }, { width: 14 }, { width: 14 }, { width: 14 }];
    const t = sum.addRow([`تقرير شهر ${month} — العماد للتخليص الجمركي`]);
    sum.mergeCells(1, 1, 1, 4); styleCell(t.getCell(1), { size: 14 }); t.height = 28;
    const h = sum.addRow(["الشركة", "عدد السواقين", "محجوز", "وصل"]);
    h.eachCell(c => styleCell(c, { fill: true }));
    names.forEach(n => {
      const g = byCo[n];
      const r = sum.addRow([n, g.length, g.filter(booked).length, g.filter(arrived).length]);
      r.eachCell(c => styleCell(c, {}));
    });
    const tot = sum.addRow(["الإجمالي", list.length, list.filter(booked).length, list.filter(arrived).length]);
    tot.eachCell(c => styleCell(c, { fill: true }));

    names.forEach(n => {
      const g = byCo[n].slice().sort((a, b) => regIso(a).localeCompare(regIso(b)));
      const ws = wb.addWorksheet(safeSheetName(n, used), { views: [{ rightToLeft: true, state: "frozen", ySplit: 2 }] });
      ws.columns = COLS.map(c => ({ width: c[1] }));
      const title = ws.addRow([`${n} — شهر ${month}`]);
      ws.mergeCells(1, 1, 1, COLS.length); styleCell(title.getCell(1), { size: 14 }); title.height = 28;
      const head = ws.addRow(COLS.map(c => c[0]));
      head.eachCell(c => styleCell(c, { fill: true }));
      g.forEach((r, i) => {
        const row = ws.addRow([i + 1, toDDMM(r.created_at), r.full_name || "", r.invoice_number || "", r.destination || "", String(r.phone || ""),
          r.cargo || "", r.transport_license || "", r.trailer_license || "", r.institution || "", r.ferry_name || "", r.manifest_date || "", toDDMM(r.arrival_date) || ""]);
        row.eachCell({ includeEmpty: true }, (c, col) => styleCell(c, { color: col === 7 ? "FFFF0000" : undefined }));
        row.getCell(6).numFmt = "@";
      });
      const total = ws.addRow(["الإجمالي", g.length]);
      total.eachCell(c => styleCell(c, { fill: true }));
    });

    const buf = await wb.xlsx.writeBuffer();
    download(buf, `تقرير_${co ? co.replace(/[\\/:*?"<>|]/g, "_") + "_" : ""}${month}.xlsx`);
    toast("تم تنزيل التقرير", "ok");
  }
  $("xrGo").onclick = () => busy($("xrGo"), "جارِ التجهيز", exportMonthly);

  /* ======================================== 7) واتساب + 5) حالة الوصول */
  function recName(id) { const r = records.find(x => idOf(x) === String(id)); return r ? r.full_name : undefined; }
  function arrivalHTML(txt, id) {
    const done = txt && txt !== "-";
    let h = done ? `<span class="badge booked">✓ وصل ${esc(txt)}</span>` : `<span class="badge unbooked">لسه</span>`;
    if (!done && id && isMgr()) h += `<button type="button" class="good-btn x-arr-btn" data-id="${esc(id)}">✓ وصل النهاردة</button>`;
    return `<span class="x-arr">${h}</span>`;
  }
  function idIn(el) {
    const b = el.querySelector(".d-edit-btn,.d-docs-btn[data-id]");
    return b ? b.dataset.id : "";
  }
  function decorateDrivers() {
    // زرار الواتساب
    document.querySelectorAll("#dTableBody .cell-phone, #dMobileCards .cell-phone").forEach(el => {
      if (el.querySelector("input") || el.querySelector(".x-wa")) return;
      const num = waNumber(el.textContent);
      if (!num) return;
      const a = document.createElement("a");
      a.className = "x-wa"; a.href = "https://wa.me/" + num; a.target = "_blank"; a.rel = "noopener";
      a.title = "افتح واتساب"; a.textContent = "💬 واتساب";
      el.appendChild(a);
    });
    // حالة الوصول (جدول)
    const ths = [...document.querySelectorAll("#mDrivers thead th")];
    const idx = ths.findIndex(t => t.textContent.trim() === "تاريخ الوصول");
    if (idx >= 0) {
      document.querySelectorAll("#dTableBody tr").forEach(tr => {
        if (tr.classList.contains("row-editing") || tr.children.length <= idx) return;
        const td = tr.children[idx];
        if (td.querySelector("input") || td.querySelector(".x-arr") || td.colSpan > 1) return;
        td.innerHTML = arrivalHTML(td.textContent.trim(), idIn(tr));
      });
    }
    // حالة الوصول (كروت الموبايل)
    document.querySelectorAll("#dMobileCards .drv-kv").forEach(kv => {
      const k = kv.querySelector(".drv-k");
      const v = kv.querySelector(".drv-v");
      if (!k || !v || k.textContent.trim() !== "تاريخ الوصول" || v.querySelector(".x-arr")) return;
      v.innerHTML = arrivalHTML(v.textContent.trim(), idIn(kv.closest(".drv-card")));
    });
  }
  const _rdl = renderDriversLookup;
  renderDriversLookup = function () { _rdl.apply(this, arguments); try { decorateDrivers(); } catch (e) { console.error(e); } };

  async function markArrived(id) {
    await api({ action: "updateRecord", id: String(id), record: { arrival_date: isoDateOffset(0) }, expect_name: recName(id) });
    toast("تم تسجيل الوصول", "ok");
    await loadAllData(false);
  }
  ["dTableBody", "dMobileCards"].forEach(id => $(id).addEventListener("click", e => {
    const b = e.target.closest(".x-arr-btn");
    if (!b) return;
    e.stopPropagation();
    busy(b, "…", () => markArrived(b.dataset.id));
  }));

  // فلتر الوصول في البحث في السواقين
  const dBk = $("dBk");
  if (dBk && !$("dArr")) {
    const sel = document.createElement("select");
    sel.id = "dArr"; sel.style.cssText = "flex:1;min-width:140px";
    sel.innerHTML = `<option value="">الوصول: الكل</option><option value="arrived">وصل</option><option value="waiting">لسه موصلش</option>`;
    dBk.insertAdjacentElement("afterend", sel);
    sel.onchange = () => renderDriversLookup();
    const rs = $("dReset");
    if (rs) rs.addEventListener("click", () => { sel.value = ""; renderDriversLookup(); });
  }
  const _fr = filterRecords;
  filterRecords = function (p) {
    let rows = _fr.apply(this, arguments);
    if (p === "d" && $("dArr")) {
      const v = $("dArr").value;
      if (v === "arrived") rows = rows.filter(arrived);
      else if (v === "waiting") rows = rows.filter(r => !arrived(r));
    }
    return rows;
  };

  // أزرار نسخ كشف الواتساب جنب تصدير Excel
  const _rmg = renderManifestsGallery;
  renderManifestsGallery = function () {
    _rmg.apply(this, arguments);
    try {
      document.querySelectorAll("#mManifestsContainer .m-export-xlsx").forEach(btn => {
        if (btn.parentElement.querySelector(".x-copy-m")) return;
        const day = btn.dataset.day;
        const c = document.createElement("button"); c.type = "button"; c.className = "ghost x-copy-m"; c.dataset.day = day; c.textContent = "📋 نسخ للواتساب";
        const w = document.createElement("button"); w.type = "button"; w.className = "ghost x-wa-m"; w.dataset.day = day; w.textContent = "📲 واتساب";
        btn.insertAdjacentElement("afterend", w);
        btn.insertAdjacentElement("afterend", c);
      });
    } catch (e) { console.error(e); }
  };
  $("mManifestsContainer").addEventListener("click", e => {
    const c = e.target.closest(".x-copy-m"), w = e.target.closest(".x-wa-m");
    if (c) copyText(manifestText(c.dataset.day));
    if (w) openWa(manifestText(w.dataset.day));
  });

  /* ============================================= 9) إدارة المستخدمين */
  const ROLE_LABEL = { employee: "مكتب", owner: "مدير", admin: "أدمن" };
  let USERS = [];
  async function loadUsers() {
    const d = await api({ action: "listUsers" });
    USERS = d.users || [];
    const me = String((store.get("session") || {}).username || "").toLowerCase();
    $("xuList").innerHTML = USERS.map(u => {
      const mine = String(u.username).toLowerCase() === me;
      return `<tr>
        <td><b>${esc(u.username)}</b>${mine ? " (أنت)" : ""}</td>
        <td>${esc(u.name || "-")}</td>
        <td><select data-role="${esc(u.username)}" style="width:auto" ${mine ? "disabled" : ""}>${["employee", "owner", "admin"].map(r => `<option value="${r}" ${r === u.role ? "selected" : ""}>${ROLE_LABEL[r]}</option>`).join("")}</select></td>
        <td>${u.active ? '<span class="badge booked">شغال</span>' : '<span class="badge unbooked">موقوف</span>'}</td>
        <td><div class="row" style="flex-wrap:nowrap;gap:5px">
          ${mine ? "" : `<button type="button" class="${u.active ? "danger" : "good-btn"}" data-toggle="${esc(u.username)}">${u.active ? "⛔ إيقاف" : "✅ تفعيل"}</button>`}
          <button type="button" class="amber" data-pass="${esc(u.username)}">🔑 باسورد جديد</button>
        </div></td></tr>`;
    }).join("") || `<tr><td colspan="5">لا يوجد مستخدمين</td></tr>`;
  }
  $("xuList").addEventListener("click", e => {
    const t = e.target.closest("[data-toggle]"), p = e.target.closest("[data-pass]");
    if (t) {
      const u = USERS.find(x => x.username === t.dataset.toggle);
      if (!u || !confirm(`${u.active ? "إيقاف" : "تفعيل"} المستخدم ${u.username}؟`)) return;
      busy(t, "…", async () => { await api({ action: "updateUser", username: u.username, active: !u.active }); toast("تم", "ok"); await loadUsers(); });
    }
    if (p) {
      const name = p.dataset.pass;
      const pw = prompt(`اكتب كلمة المرور الجديدة للمستخدم ${name} (6 حروف على الأقل):`);
      if (pw === null) return;
      if (pw.trim().length < 6) { toast("كلمة المرور لازم 6 حروف على الأقل", "err"); return; }
      busy(p, "…", async () => { await api({ action: "resetPassword", username: name, password: pw.trim() }); toast("تم تغيير الباسورد، المستخدم هيدخل بيه", "ok"); });
    }
  });
  $("xuList").addEventListener("change", e => {
    const s = e.target.closest("[data-role]");
    if (!s) return;
    if (!confirm(`تغيير دور ${s.dataset.role} إلى ${ROLE_LABEL[s.value]}؟`)) { loadUsers(); return; }
    api({ action: "updateUser", username: s.dataset.role, role: s.value })
      .then(() => { toast("تم تغيير الدور", "ok"); return loadUsers(); })
      .catch(err => { toast(err.message, "err"); loadUsers(); });
  });
  $("xuAdd").onclick = () => busy($("xuAdd"), "جارِ الإضافة", async () => {
    const username = $("xuName").value.trim().toLowerCase(), password = $("xuPass").value.trim();
    if (!/^[a-z0-9_.-]{3,32}$/.test(username)) throw new Error("اسم الدخول إنجليزي (حروف وأرقام) من 3 لـ 32 حرف");
    if (password.length < 6) throw new Error("كلمة المرور 6 حروف على الأقل");
    await api({ action: "addUser", username, name: $("xuFull").value.trim(), role: $("xuRole").value, password });
    ["xuName", "xuFull", "xuPass"].forEach(id => $(id).value = "");
    toast("تمت إضافة المستخدم", "ok");
    await loadUsers();
  });

  /* ================================= 4) سجل العمليات + النسخ الاحتياطي */
  async function loadLogs() {
    const d = await api({ action: "getAuditLog" });
    X.logs = d.logs || [];
    renderLogs();
  }
  function renderLogs() {
    const q = norm($("xlQ").value);
    const rows = X.logs.filter(l => !q || norm([l.user, l.action, l.target, l.details, l.result].join(" ")).includes(q));
    $("xlBody").innerHTML = rows.map(l => `<tr>
      <td>${esc(l.time)}</td><td><b>${esc(l.user)}</b></td><td>${esc(l.action)}</td><td>${esc(l.target)}</td>
      <td style="white-space:normal;min-width:180px">${esc(l.details)}</td>
      <td>${l.result === "نجح" ? '<span class="badge booked">نجح</span>' : '<span class="badge unbooked">' + esc(l.result) + "</span>"}</td></tr>`).join("")
      || `<tr><td colspan="6">لا يوجد سجل</td></tr>`;
  }
  $("xlQ").oninput = renderLogs;
  async function loadBackups() {
    $("xbBox").classList.toggle("hidden", !isAdminUser());
    if (!isAdminUser()) return;
    try {
      const d = await api({ action: "listBackups" });
      const l = d.backups || [];
      $("xbList").innerHTML = l.length ? "آخر النسخ:<br>" + l.map(b => "• " + esc(b.name) + " — " + esc(b.time)).join("<br>") : "لسه مفيش نسخ احتياطية.";
    } catch (err) { $("xbList").textContent = err.message; }
  }
  $("xbNow").onclick = () => busy($("xbNow"), "جارِ النسخ", async () => {
    const d = await api({ action: "backupNow" });
    toast("تم عمل نسخة احتياطية: " + d.name, "ok");
    await loadBackups();
  });

  /* --------------------------------------------------------- تحديث دوري */
  setInterval(() => {
    if (document.hidden || sec.classList.contains("hidden")) return;
    if (X.page === "stats" || X.page === "alerts") loadAllData(false);
  }, 60000);

  tab.classList.toggle("hidden", !isMgr());
  console.log("extras.js جاهز ✅");
})();
