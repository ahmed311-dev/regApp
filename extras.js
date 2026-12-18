(() => {
  const $ = id => document.getElementById(id);
  const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;" }[c]));
  const store = { get: k => { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } } };
  const isAdmin = () => (store.get("session") || {}).role === "admin";
  const fmtDate = iso => {
    if (!iso) return "";
    const m = String(iso).match(/(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[3]}-${m[2]}-${m[1]}` : String(iso);
  };

  const nav = $("mainNav");
  if (!nav || !$("admin")) return;
  const tab = document.createElement("button");
  tab.className = "nav-tab hidden"; tab.id = "tabExtras"; tab.dataset.view = "extras"; tab.textContent = "📜 السجل والنسخ";
  nav.appendChild(tab);

  const sec = document.createElement("section");
  sec.id = "extras"; sec.className = "hidden";
  sec.innerHTML = `
    <div class="card">
      <div class="row" style="justify-content:space-between;margin-bottom:10px">
        <h3 style="margin:0">💾 النسخ الاحتياطي (Google Drive)</h3>
        <button class="good-btn" id="exBackupBtn">💾 خد نسخة احتياطية دلوقتي</button>
      </div>
      <div id="exBackupStatus" style="font-size:13px;color:var(--muted)"></div>
    </div>
    <div class="card">
      <div class="row" style="justify-content:space-between;margin-bottom:10px">
        <h3 style="margin:0">📜 سجل الحركات</h3>
        <div class="row">
          <select id="exActFilter" style="width:auto"><option value="">كل العمليات</option><option value="create_record">إضافة</option><option value="update_record">تعديل</option><option value="delete_record">حذف</option><option value="create_manifest">إنشاء كشف</option><option value="update_manifest">تعديل كشف</option><option value="delete_manifest">حذف كشف</option></select>
          <input id="exUserFilter" placeholder="المستخدم…" style="width:130px">
          <button class="ghost" id="exReloadBtn">🔄 تحديث</button>
        </div>
      </div>
      <div class="tbl"><table><thead><tr><th>الوقت</th><th>المستخدم</th><th>العملية</th><th>التفاصيل</th></tr></thead><tbody id="exAuditBody"></tbody></table></div>
    </div>`;
  $("admin").after(sec);

  const ACT_LABELS = {
    create_record: "➕ إضافة سائق", update_record: "✏️ تعديل سائق", delete_record: "🗑️ حذف سائق",
    create_manifest: "🚢 إنشاء كشف", update_manifest: "✏️ تعديل كشف", delete_manifest: "🗑️ حذف كشف",
    remove_driver_from_manifest: "➖ إزالة من كشف", save_docs: "📎 رفع مستندات"
  };

  async function exApi(body) {
    if (typeof api === "function") return api(body);
    const r = await fetch(SCRIPT_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify({ ...body, token: (store.get("session") || {}).token }) });
    const d = await r.json();
    if (d.success === false || d.error) throw new Error(d.error || "فشل الطلب");
    return d;
  }

  async function loadAudit() {
    $("exAuditBody").innerHTML = `<tr><td colspan="4" style="text-align:center">جارِ التحميل…</td></tr>`;
    try {
      const d = await exApi({ action: "getAuditLog", act: $("exActFilter").value, actor: $("exUserFilter").value.trim(), limit: 150 });
      const rows = d.logs || [];
      $("exAuditBody").innerHTML = rows.length ? rows.map(r => `<tr>
        <td>${esc(fmtDate(r.at))}</td><td><b>${esc(r.actor)}</b></td><td>${esc(ACT_LABELS[r.act] || r.act)}</td>
        <td style="white-space:normal;max-width:420px">${esc(r.detail)}</td>
      </tr>`).join("") : `<tr><td colspan="4" style="text-align:center">لا توجد حركات مسجلة</td></tr>`;
    } catch (e) { $("exAuditBody").innerHTML = `<tr><td colspan="4" style="color:var(--bad)">${esc(e.message)}</td></tr>`; }
  }

  $("exBackupBtn").onclick = async () => {
    const btn = $("exBackupBtn"), old = btn.innerHTML;
    btn.disabled = true; btn.innerHTML = `<span class="spin"></span> جارِ النسخ…`;
    try {
      const d = await exApi({ action: "backupNow" });
      $("exBackupStatus").innerHTML = `✅ آخر نسخة: <b>${esc(d.name)}</b> — <a href="${esc(d.url)}" target="_blank">فتح في Drive</a>`;
      toast("تم أخذ نسخة احتياطية", "ok");
    } catch (e) { toast(e.message, "err"); } finally { btn.disabled = false; btn.innerHTML = old; }
  };
  $("exReloadBtn").onclick = loadAudit;
  $("exActFilter").onchange = loadAudit;
  $("exUserFilter").onkeydown = e => { if (e.key === "Enter") loadAudit(); };

  const origShow = window.show;
  if (typeof origShow === "function") {
    window.show = function (view) {
      const adminOk = isAdmin();
      tab.classList.toggle("hidden", !adminOk);
      if (view === "extras" && !adminOk) view = "manifests";
      origShow(view);
      $("extras").classList.toggle("hidden", view !== "extras");
      tab.classList.toggle("active", view === "extras");
      if (view === "extras") loadAudit();
    };
  }
  nav.addEventListener("click", e => { const b = e.target.closest("#tabExtras"); if (b && isAdmin()) show("extras"); });
})();
