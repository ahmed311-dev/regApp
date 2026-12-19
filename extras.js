(() => {
  const $ = id => document.getElementById(id);
  const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({ "&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;" }[c]));
  const store = { get: k => { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } } };
  const isAdmin = () => (store.get("session") || {}).role === "admin";

  const nav = $("mainNav");
  if (!nav || !$("admin")) return;
  const tab = document.createElement("button");
  tab.className = "nav-tab hidden"; tab.id = "tabExtras"; tab.dataset.view = "extras"; tab.textContent = "💾 النسخ الاحتياطي";
  nav.appendChild(tab);

  const sec = document.createElement("section");
  sec.id = "extras"; sec.className = "hidden";
  sec.innerHTML = `
    <div class="card">
      <div class="row" style="justify-content:space-between;margin-bottom:10px">
        <h3 style="margin:0">💾 النسخ الاحتياطي (Google Drive)</h3>
        <button class="good-btn" id="exBackupBtn">💾 خد نسخة احتياطية دلوقتي</button>
      </div>
      <div style="font-size:13px;color:var(--muted);margin-bottom:8px">
        ⏰ النسخ التلقائي: يومياً الساعة <b>3 الفجر</b> بتوقيت القاهرة — يُحفظ في فولدر <b>العماد - نسخ احتياطية للشيت</b> ويحتفظ بآخر <b>14 نسخة</b>.
      </div>
      <div id="exBackupStatus" style="font-size:13px;color:var(--muted)"></div>
    </div>`;
  $("admin").after(sec);

  async function exApi(body) {
    if (typeof api === "function") return api(body);
    const r = await fetch(SCRIPT_URL, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify({ ...body, token: (store.get("session") || {}).token }) });
    const d = await r.json();
    if (d.success === false || d.error) throw new Error(d.error || "فشل الطلب");
    return d;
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

  const origShow = window.show;
  if (typeof origShow === "function") {
    window.show = function (view) {
      const adminOk = isAdmin();
      tab.classList.toggle("hidden", !adminOk);
      if (view === "extras" && !adminOk) view = "manifests";
      origShow(view);
      $("extras").classList.toggle("hidden", view !== "extras");
      tab.classList.toggle("active", view === "extras");
    };
  }
  nav.addEventListener("click", e => { const b = e.target.closest("#tabExtras"); if (b && isAdmin()) show("extras"); });
})();
