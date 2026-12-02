// ===================== CART MANAGEMENT MODULE =====================

function getCart() {
  const user = getCurrentUser();
  if (!user) return {};
  const data = localStorage.getItem('foody_cart');
  return data ? JSON.parse(data) : {};
}

function saveCart(cart) {
  localStorage.setItem('foody_cart', JSON.stringify(cart));
  updateCartBadge();
}

function addToCart(productId) {
  const user = getCurrentUser();
  if (!user) {
    showToast('🔒 Please sign in to add items and place orders');
    setTimeout(() => {
      window.location.href = 'login.html';
    }, 800);
    return;
  }
  if (typeof menuItems !== 'undefined' && Array.isArray(menuItems)) {
    const item = menuItems.find(i => i.id == productId);
    if (item && item.stock === 0) {
      showToast('❌ Item is currently out of stock! Please select an alternative dish.');
      return;
    }
  }
  const cart = getCart();
  cart[productId] = (cart[productId] || 0) + 1;
  saveCart(cart);
  showToast('Item added to cart!');
  if (typeof renderCartUI === 'function') renderCartUI();
  if (typeof renderMenuView === 'function') renderMenuView();
}

function removeFromCart(productId) {
  const cart = getCart();
  if (cart[productId]) {
    cart[productId] -= 1;
    if (cart[productId] <= 0) delete cart[productId];
  }
  saveCart(cart);
  if (typeof renderCartUI === 'function') renderCartUI();
  if (typeof renderMenuView === 'function') renderMenuView();
}

function clearCart() {
  localStorage.removeItem('foody_cart');
  localStorage.removeItem('foody_coupon');
  updateCartBadge();
}

function updateCartBadge() {
  const cart = getCart();
  const count = Object.values(cart).reduce((sum, qty) => sum + qty, 0);
  const badge = document.getElementById('cartCount');
  if (badge) badge.textContent = count;
}
