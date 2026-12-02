// ===================== AUTHENTICATION MODULE =====================

function getCurrentUser() {
  const data = localStorage.getItem('foody_user');
  return data ? JSON.parse(data) : null;
}

function setCurrentUser(user) {
  if (user) {
    localStorage.setItem('foody_user', JSON.stringify(user));
  } else {
    localStorage.removeItem('foody_user');
  }
  updateNavUserUI();
}

function logout() {
  setCurrentUser(null);
  if (typeof clearCart === 'function') clearCart();
  showToast('Logged out successfully');
  if (window.location.pathname.includes('orders.html') || window.location.pathname.includes('checkout.html')) {
    window.location.href = 'index.html';
  } else {
    window.location.reload();
  }
}

function updateNavUserUI() {
  const userSection = document.getElementById('userSection');
  if (!userSection) return;

  const user = getCurrentUser();
  const guestLockBanner = document.getElementById('guestLockBanner');

  if (user) {
    const roleTag = user.role === 'admin' 
      ? `<span class="role-tag admin">ADMIN</span>` 
      : `<span class="role-tag">CUSTOMER</span>`;
      
    userSection.innerHTML = `
      <div class="user-badge">
        <span>👤 ${user.name}</span>
        ${roleTag}
        <button id="logoutBtn" style="background:none; border:none; color:var(--flame); font-weight:800; cursor:pointer; margin-left:6px; font-size:12px;">Logout</button>
      </div>
    `;

    const logoutBtn = document.getElementById('logoutBtn');
    if (logoutBtn) logoutBtn.onclick = logout;

    const navAdmin = document.getElementById('navAdmin');
    if (navAdmin) navAdmin.style.display = user.role === 'admin' ? 'inline-block' : 'none';

    if (guestLockBanner) guestLockBanner.style.display = 'none';
  } else {
    userSection.innerHTML = `
      <a href="login.html" class="add-btn" style="background:transparent; border:1px solid var(--line-light); display:inline-block; text-decoration:none;">Sign In</a>
    `;
    const navAdmin = document.getElementById('navAdmin');
    if (navAdmin) navAdmin.style.display = 'none';

    if (guestLockBanner) guestLockBanner.style.display = 'flex';
  }
}
