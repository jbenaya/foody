// ===================== NAVIGATION MODULE =====================

function renderHeader(activePage) {
  const headerContainer = document.getElementById('mainHeader');
  if (!headerContainer) return;

  const user = getCurrentUser();
  const isAdmin = (user && user.role === 'admin');
  const showOrders = user ? 'inline-block' : 'none';

  headerContainer.innerHTML = `
    <div class="brand-logo-wrap" onclick="window.location.href='index.html'">
      <img src="/logo.png" alt="FOODY Premium Food Delivery" class="brand-logo-img">
    </div>

    <div class="nav-right">
      ${isAdmin ? `
        <a href="admin.html" class="nav-link ${activePage === 'admin' ? 'active' : ''}" style="color:var(--mustard); font-weight:800;">👑 Admin Console</a>
        <a href="index.html" class="nav-link ${activePage === 'menu' ? 'active' : ''}">Menu</a>
        <a href="restaurants.html" class="nav-link ${activePage === 'restaurants' ? 'active' : ''}">Tie-up Restaurants</a>
        <a href="orders.html" class="nav-link ${activePage === 'orders' ? 'active' : ''}">All Orders</a>
      ` : `
        <a href="index.html" class="nav-link ${activePage === 'menu' ? 'active' : ''}">Menu</a>
        <a href="restaurants.html" class="nav-link ${activePage === 'restaurants' ? 'active' : ''}">Tie-up Restaurants</a>
        <a href="orders.html" class="nav-link ${activePage === 'orders' ? 'active' : ''}" style="display:${showOrders};">My Orders</a>
      `}
      
      <div id="userSection"></div>

      ${user ? `<a href="checkout.html" class="cart-btn">CART <span class="cart-count" id="cartCount">0</span></a>` : `<a href="login.html" class="cart-btn" onclick="showToast('🔒 Please sign in to view cart & place orders')">CART <span class="cart-count" id="cartCount">0</span></a>`}
    </div>
  `;

  updateNavUserUI();
  if (typeof updateCartBadge === 'function') updateCartBadge();
}

window.addEventListener('scroll', () => {
  const header = document.getElementById('mainHeader');
  if (header) {
    if (window.scrollY > 20) header.classList.add('scrolled');
    else header.classList.remove('scrolled');
  }
});
