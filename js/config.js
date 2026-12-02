// ===================== GLOBAL CONFIGURATION & UTILITIES =====================
const API_BASE = '/api';

// Currency Formatter
function fmt(amount) {
  return `₹${Math.round(amount)}`;
}

// Toast Notification Engine
function showToast(msg) {
  let toastEl = document.getElementById('toast');
  if (!toastEl) {
    toastEl = document.createElement('div');
    toastEl.id = 'toast';
    toastEl.className = 'toast';
    document.body.appendChild(toastEl);
  }
  toastEl.textContent = msg;
  toastEl.classList.add('show');
  setTimeout(() => toastEl.classList.remove('show'), 3200);
}
