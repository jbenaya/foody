// ===================== ADMIN PANEL MODULE =====================

function openAdminModal() {
  const modal = document.getElementById('adminModal');
  if (modal) {
    modal.classList.add('open');
    loadAdminProducts();
  }
}

function closeAdminModal() {
  const modal = document.getElementById('adminModal');
  if (modal) modal.classList.remove('open');
}

async function loadAdminProducts() {
  const listEl = document.getElementById('adminProductList');
  if (!listEl) return;

  try {
    const res = await fetch(`${API_BASE}/menu`);
    const data = await res.json();
    const products = Array.isArray(data) ? data : (data.menuItems || data.products || []);

    listEl.innerHTML = products.map(p => `
      <div style="display:flex; justify-content:space-between; align-items:center; padding:10px 0; border-bottom:1px solid var(--line);">
        <div>
          <div style="font-weight:700; color:var(--ink); font-size:13px;">${p.name}</div>
          <div style="font-size:11px; color:var(--gray);">${p.restaurant} • ${p.category}</div>
        </div>
        <div style="font-weight:800; color:var(--gold);">${fmt(p.price)}</div>
      </div>
    `).join('');
  } catch (err) {
    console.error('Failed to load admin products:', err);
  }
}

function initAdminForm() {
  const form = document.getElementById('adminAddForm');
  if (!form) return;

  form.onsubmit = async (e) => {
    e.preventDefault();
    const name = document.getElementById('admName').value;
    const price = Number(document.getElementById('admPrice').value);
    const category = document.getElementById('admCategory').value;
    const restaurant = document.getElementById('admRestaurant').value;
    const image = document.getElementById('admImage').value;
    const description = document.getElementById('admDesc').value;

    try {
      const res = await fetch(`${API_BASE}/admin/menu`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name, price, category, restaurant, image, description })
      });
      const data = await res.json();
      if (data.success) {
        showToast('✓ New dish added to FOODY database!');
        form.reset();
        loadAdminProducts();
        if (typeof renderMenuView === 'function') renderMenuView();
      }
    } catch (err) {
      console.error(err);
    }
  };
}
