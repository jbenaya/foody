// ===================== ORDERS & LIVE TRACKING MODULE =====================

let orderPollTimer = null;

async function loadOrdersView() {
  const container = document.getElementById('ordersList');
  const countEl = document.getElementById('ordersCount');
  if (!container) return;

  const user = getCurrentUser();
  if (!user) {
    container.innerHTML = `
      <div style="text-align:center; padding:60px 20px; background:var(--bg-card); border-radius:18px; border:1px solid var(--line);">
        <h3>🔒 Please Sign In</h3>
        <p style="color:var(--ink-dim); margin-top:8px;">You must be signed in to view active orders and real-time tracking.</p>
        <a href="login.html" class="btn-primary" style="display:inline-block; width:auto; padding:12px 32px; margin-top:20px;">Sign In Now</a>
      </div>
    `;
    return;
  }

  try {
    const res = await fetch(`${API_BASE}/orders?email=${encodeURIComponent(user.email)}`);
    const data = await res.json();
    const orders = Array.isArray(data) ? data : (data.orders || []);

    if (countEl) countEl.textContent = `${orders.length} orders`;

    if (!orders || orders.length === 0) {
      container.innerHTML = `
        <div style="text-align:center; padding:60px 20px; background:var(--bg-card); border-radius:18px; border:1px solid var(--line);">
          <h3>🛍️ No Orders Placed Yet</h3>
          <p style="color:var(--ink-dim); margin-top:8px;">Browse our tie-up partner kitchens and place your first food order!</p>
          <a href="index.html" class="btn-primary" style="display:inline-block; width:auto; padding:12px 32px; margin-top:20px;">Browse Menu</a>
        </div>
      `;
      return;
    }

    container.innerHTML = orders.map(renderSingleOrderCard).join('');
    startLiveTrackingTimers(orders);

  } catch (err) {
    console.error('Failed to fetch orders:', err);
  }
}

function renderSingleOrderCard(order) {
  const stages = [
    { label: 'Order Placed', val: 1 },
    { label: 'Kitchen Preparing', val: 2 },
    { label: 'Out for Delivery', val: 3 },
    { label: 'Delivered', val: 4 }
  ];

  let currentStage = 1;
  const elapsedSec = Math.floor((Date.now() - new Date(order.createdAt).getTime()) / 1000);

  if (order.status === 'Delivered' || elapsedSec >= 120) currentStage = 4;
  else if (elapsedSec >= 60) currentStage = 3;
  else if (elapsedSec >= 25) currentStage = 2;

  const progressPercent = currentStage === 4 ? 100 : Math.min(100, Math.max(15, (currentStage - 1) * 33 + (elapsedSec % 30)));

  return `
    <div class="order-card" id="order-card-${order.id}">
      <div class="order-card-header">
        <div>
          <span class="order-id-badge">Order #${order.id}</span>
          <div style="font-size:12px; color:var(--gray); margin-top:4px;">Placed at ${new Date(order.createdAt).toLocaleTimeString([], {hour:'2-digit', minute:'2-digit'})} • Payment: ${order.paymentMethod}</div>
        </div>
        <span class="order-status-pill">${order.status === 'Delivered' ? '✅ Delivered' : '🚚 Live Tracking'}</span>
      </div>

      ${currentStage < 4 ? `
        <div class="live-timer-box">
          <span class="timer-text">🔥 Estimated Delivery Time:</span>
          <span class="timer-clock" id="timer-clock-${order.id}">Calculating...</span>
        </div>
      ` : ''}

      <div class="progress-track-bg">
        <div class="progress-track-fill" style="width: ${progressPercent}%;"></div>
      </div>

      <div class="order-timeline">
        ${stages.map(st => {
          let stepClass = 'ot-step';
          if (st.val < currentStage) stepClass += ' done';
          else if (st.val === currentStage) stepClass += ' active';

          return `
            <div class="${stepClass}">
              <div class="ot-dot">${st.val}</div>
              <div class="ot-label">${st.label}</div>
            </div>
          `;
        }).join('')}
      </div>

      <div class="order-items-list">
        <div style="font-weight:800; color:var(--ink); font-size:13px; margin-bottom:4px;">Dishes Ordered:</div>
        ${(order.items || []).map(item => {
          if (typeof item === 'string') {
            return `<div class="order-item-row"><span>${item}</span><span></span></div>`;
          }
          return `
            <div class="order-item-row">
              <span>${item.qty || 1}x ${item.name || 'Dish'}</span>
              <span>${fmt((item.price || 0) * (item.qty || 1))}</span>
            </div>
          `;
        }).join('')}
        <div class="order-item-row" style="margin-top:8px; padding-top:8px; border-top:1px dashed var(--line); font-weight:800; color:var(--gold); font-size:16px;">
          <span>Total Paid</span>
          <span>${fmt(order.finalAmount || order.totalAmount)}</span>
        </div>
      </div>
    </div>
  `;
}

function startLiveTrackingTimers(orders) {
  if (orderPollTimer) clearInterval(orderPollTimer);

  orderPollTimer = setInterval(() => {
    orders.forEach(order => {
      const timerEl = document.getElementById(`timer-clock-${order.id}`);
      if (!timerEl) return;

      const elapsedSec = Math.floor((Date.now() - new Date(order.createdAt).getTime()) / 1000);
      const totalSec = (order.etaMin || 15) * 60;
      const remainingSec = Math.max(0, totalSec - elapsedSec);

      if (remainingSec <= 0) {
        timerEl.textContent = 'Arriving Now!';
      } else {
        const m = Math.floor(remainingSec / 60);
        const s = remainingSec % 60;
        timerEl.textContent = `${m}m ${s < 10 ? '0' : ''}${s}s`;
      }
    });
  }, 1000);
}
