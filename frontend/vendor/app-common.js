/* =========================================================
   SHARED UTILITIES — used by both index.html (public viewer)
   and admin.html (admin panel). Keep this file free of any
   admin-only or viewer-only logic.
   ========================================================= */

function escapeHtml(s){
  return String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

function fmtCurrency(n){
  const v = Number(n || 0);
  return v.toLocaleString('en-US', { style:'currency', currency:'USD', maximumFractionDigits:0 });
}

function fmtNumber(n){
  return Number(n || 0).toLocaleString('en-US');
}

async function api(path, opts={}){
  const res = await fetch(path, { credentials:'include', ...opts });
  let data = null;
  try { data = await res.json(); } catch(e) { /* non-json (file download) */ }
  if(!res.ok){
    const err = new Error((data && data.error) || 'Request failed');
    err.status = res.status;
    err.data = data;
    throw err;
  }
  return data;
}

function showToast(msg, kind){
  const box = document.getElementById('toast');
  const body = document.getElementById('toastBody');
  if(!box || !body) return;
  body.textContent = msg;
  body.style.color = kind === 'error' ? 'var(--danger)' : (kind === 'success' ? 'var(--success)' : 'var(--ink)');
  box.classList.remove('hidden');
  clearTimeout(window.__toastTimer);
  window.__toastTimer = setTimeout(()=> box.classList.add('hidden'), 3500);
}
