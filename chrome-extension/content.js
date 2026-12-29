(() => {
  "use strict";
  const APP_URL = "https://hamgam-saz-ok.onrender.com/";
  const ROOT_ID = "hamgam-saz-ok-extension-entry";
  if (document.getElementById(ROOT_ID)) return;

  const style = document.createElement("style");
  style.textContent = `
    #${ROOT_ID}{position:fixed;z-index:2147483647;left:18px;bottom:22px;direction:rtl;font-family:Tahoma,Arial,sans-serif}
    #${ROOT_ID} .hg-launch{display:flex;align-items:center;gap:10px;border:0;border-radius:14px;padding:12px 17px;background:#167d70;color:#fff;box-shadow:0 8px 26px #102b3d40;font:700 13px Tahoma,Arial,sans-serif;cursor:pointer}
    #${ROOT_ID} .hg-launch:hover{background:#11685e;transform:translateY(-1px)}
    #${ROOT_ID} .hg-mark{display:grid;place-items:center;width:27px;height:27px;border-radius:8px;background:#ffffff25;font-weight:900}
    #${ROOT_ID} .hg-note{display:none;position:absolute;left:0;bottom:58px;width:275px;padding:13px 15px;border-radius:12px;background:#fff;color:#29425f;box-shadow:0 8px 30px #102b3d30;border:1px solid #e1e9f0;font:12px/1.9 Tahoma,Arial,sans-serif}
    #${ROOT_ID}:hover .hg-note{display:block}
    @media(max-width:600px){#${ROOT_ID}{left:10px;bottom:12px}#${ROOT_ID} .hg-launch{padding:10px 12px;font-size:12px}}
  `;
  document.documentElement.appendChild(style);

  const root = document.createElement("div");
  root.id = ROOT_ID;
  const note = document.createElement("div");
  note.className = "hg-note";
  note.textContent = "برای ساخت گزارش با همان قالب و محاسبات نسخه آنلاین، همگام ساز را باز کنید. پردازش فایل‌ها در سامانه همگام ساز انجام می‌شود.";
  const button = document.createElement("button");
  button.type = "button";
  button.className = "hg-launch";
  button.innerHTML = '<span class="hg-mark">OK</span><span>همگام ساز OK</span><span aria-hidden="true">↗</span>';
  button.addEventListener("click", () => {
    window.open(APP_URL, "_blank", "noopener,noreferrer");
  });
  root.append(note, button);
  document.documentElement.appendChild(root);
})();