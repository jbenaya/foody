const express = require('express');
const cors = require('cors');
const path = require('path');
const fs = require('fs');
const QRCode = require('qrcode');
const db = require('./database_mongo');

const app = express();
const PORT = process.env.PORT || 5000;

app.use(cors());
app.use(express.json({ limit: '25mb' }));
app.use(express.urlencoded({ limit: '25mb', extended: true }));
app.use(express.static(__dirname));

// ===================== IMAGE UPLOAD API =====================
app.post('/api/upload', (req, res) => {
  try {
    const { imageBase64, filename } = req.body;
    if (!imageBase64) {
      return res.status(400).json({ success: false, message: 'No image data provided' });
    }

    let buffer;
    let ext = 'jpg';
    const matches = imageBase64.match(/^data:([A-Za-z-+\/]+);base64,(.+)$/);
    if (matches && matches.length === 3) {
      const mime = matches[1];
      if (mime.includes('png')) ext = 'png';
      else if (mime.includes('webp')) ext = 'webp';
      else if (mime.includes('jpeg') || mime.includes('jpg')) ext = 'jpg';
      buffer = Buffer.from(matches[2], 'base64');
    } else {
      buffer = Buffer.from(imageBase64, 'base64');
    }

    const uploadDir = path.join(__dirname, 'food_images');
    if (!fs.existsSync(uploadDir)) {
      fs.mkdirSync(uploadDir, { recursive: true });
    }

    const cleanName = filename ? filename.replace(/[^a-zA-Z0-9_\-]/g, '_').toLowerCase() : 'image';
    const finalFilename = `upload_${Date.now()}_${cleanName.slice(0, 20)}.${ext}`;
    const filePath = path.join(uploadDir, finalFilename);

    fs.writeFileSync(filePath, buffer);
    const publicUrl = `/food_images/${finalFilename}`;

    console.log('📸 Uploaded and saved image to:', filePath);
    res.json({ success: true, url: publicUrl, filename: finalFilename });
  } catch (err) {
    console.error('Upload error:', err);
    res.status(500).json({ success: false, message: err.message });
  }
});

// ===================== DYNAMIC UPI QR GENERATION API =====================
app.get('/api/qr', async (req, res) => {
  try {
    const amount = parseFloat(req.query.amount) || 0;
    const pa = req.query.pa || 'benayaseraya66-1@okhdfcbank';
    const pn = req.query.pn || 'FOODY Delivery';
    const tn = req.query.tn || 'Foody Order';

    // Standard NPCI UPI URI string format with exact amount embedded
    const upiUri = `upi://pay?pa=${pa}&pn=${encodeURIComponent(pn)}&am=${amount}&cu=INR&tn=${encodeURIComponent(tn)}`;

    const qrDataUrl = await QRCode.toDataURL(upiUri, {
      errorCorrectionLevel: 'M',
      margin: 2,
      width: 280,
      color: {
        dark: '#111111',
        light: '#ffffff'
      }
    });

    const base64Data = qrDataUrl.replace(/^data:image\/png;base64,/, '');
    const imgBuffer = Buffer.from(base64Data, 'base64');

    res.writeHead(200, {
      'Content-Type': 'image/png',
      'Content-Length': imgBuffer.length,
      'Cache-Control': 'no-cache'
    });
    res.end(imgBuffer);
  } catch (err) {
    console.error('QR code generation error:', err);
    res.status(500).json({ success: false, message: 'Failed to generate QR code' });
  }
});

// ===================== DATABASE STATS API =====================
app.get('/api/db/stats', async (req, res) => {
  try {
    const users = await db.getUsers();
    const restaurants = await db.getRestaurants();
    const products = await db.getProducts();
    const payments = await db.getPayments();
    const orders = await db.getOrders();
    const coupons = await db.getCoupons();

    res.json({
      success: true,
      databaseType: db.isMongo() ? 'MongoDB (Mongoose ODM)' : 'JSON Relational Persistent Store',
      tables: {
        users: users.length,
        restaurants: restaurants.length,
        products: products.length,
        payments: payments.length,
        orders: orders.length,
        coupons: coupons.length
      }
    });
  } catch (e) {
    res.status(500).json({ success: false, message: e.message });
  }
});

// ===================== AUTH APIS (USER DETAILS TABLE) =====================
app.post('/api/auth/login', async (req, res) => {
  const { email, password } = req.body;
  const user = await db.findUserByEmail(email);
  if (!user || user.password !== password) {
    return res.status(401).json({ success: false, message: 'Invalid email or password' });
  }
  const userObj = user.toObject ? user.toObject() : { ...user };
  delete userObj.password;
  res.json({ success: true, user: userObj });
});

app.post('/api/auth/register', async (req, res) => {
  const { name, email, password, phone } = req.body;
  if (!name || !email || !password) {
    return res.status(400).json({ success: false, message: 'Please provide name, email and password' });
  }
  const existing = await db.findUserByEmail(email);
  if (existing) {
    return res.status(400).json({ success: false, message: 'User with this email already exists' });
  }
  const allUsers = await db.getUsers();
  const newUser = {
    id: 'u' + (allUsers.length + 1),
    name,
    email,
    password,
    role: 'user',
    phone: phone || '',
    createdAt: new Date().toISOString()
  };
  await db.addUser(newUser);
  const { password: _, ...userInfo } = newUser;
  res.json({ success: true, user: userInfo });
});

// ===================== RESTAURANTS APIS =====================
app.get('/api/restaurants', async (req, res) => {
  const restaurants = await db.getRestaurants();
  res.json({ success: true, restaurants });
});

app.post('/api/restaurants', async (req, res) => {
  const { name, cuisines, address, rating, image, coverImage, dark } = req.body;
  if (!name) return res.status(400).json({ success: false, message: 'Restaurant name is required' });

  const restaurants = await db.getRestaurants();
  const newRest = {
    id: 'r' + (restaurants.length + 1),
    name,
    lat: 12.9700 + (Math.random() * 0.02 - 0.01),
    lng: 77.5900 + (Math.random() * 0.02 - 0.01),
    dark: Boolean(dark),
    rating: parseFloat(rating) || 4.5,
    reviewsCount: 1,
    cuisines: Array.isArray(cuisines) ? cuisines : (cuisines || 'Multi-Cuisine').split(',').map(s => s.trim()),
    image: image || 'https://images.unsplash.com/photo-1555396273-367ea4eb4db5?w=600',
    coverImage: coverImage || 'https://images.unsplash.com/photo-1517248135467-4c7edcad34c4?w=1200',
    address: address || 'City Center',
    tieUpPartner: true,
    status: 'Active'
  };

  await db.addRestaurant(newRest);
  res.json({ success: true, restaurant: newRest });
});

app.delete('/api/restaurants/:id', async (req, res) => {
  const { id } = req.params;
  await db.deleteRestaurant(id);
  res.json({ success: true, message: `Restaurant ${id} deleted` });
});

app.patch('/api/restaurants/:id', async (req, res) => {
  const { id } = req.params;
  const updated = await db.updateRestaurant(id, req.body);
  if (!updated) return res.status(404).json({ success: false, message: 'Restaurant not found' });
  res.json({ success: true, restaurant: updated });
});

// ===================== PRODUCTS APIS (MENU TABLE) =====================
app.get('/api/menu', async (req, res) => {
  const products = await db.getProducts();
  res.json({ success: true, menuItems: products });
});

app.post('/api/admin/menu', async (req, res) => {
  const { name, price, category, restaurant, image, description, restId, stock, prep, instant } = req.body;
  if (!name || !price) {
    return res.status(400).json({ success: false, message: 'Dish name and price are required' });
  }

  const products = await db.getProducts();
  const maxId = products.reduce((m, item) => Math.max(m, item.id || 0), 0);
  const newItem = {
    id: maxId + 1,
    restId: restId || 'r1',
    name,
    desc: description || 'Fresh chef preparation',
    price: parseFloat(price),
    instant: instant !== undefined ? Boolean(instant) : true,
    prep: prep ? parseInt(prep) : 15,
    stock: stock !== undefined && stock !== '' ? parseInt(stock) : 10,
    img: image || '/food_images/dish_1.jpg',
    bestseller: false,
    category: category || 'mains'
  };

  await db.addProduct(newItem);
  res.json({ success: true, product: newItem });
});

app.delete('/api/admin/menu/:id', async (req, res) => {
  const id = parseInt(req.params.id);
  await db.deleteProduct(id);
  res.json({ success: true, message: `Product ${id} deleted` });
});

app.patch('/api/admin/menu/:id', async (req, res) => {
  const id = parseInt(req.params.id);
  const updated = await db.updateProduct(id, req.body);
  if (!updated) return res.status(404).json({ success: false, message: 'Product not found' });
  res.json({ success: true, product: updated });
});

// ===================== COUPON API =====================
app.post('/api/coupons/apply', async (req, res) => {
  const { code, subtotal } = req.body;
  const coupons = await db.getCoupons();
  const coupon = coupons.find(c => c.code.toUpperCase() === (code || '').toUpperCase());
  if (!coupon) {
    return res.status(404).json({ success: false, message: 'Invalid coupon code' });
  }
  if (subtotal < coupon.minOrder) {
    return res.status(400).json({ success: false, message: `Minimum order value for ${coupon.code} is ₹${coupon.minOrder}` });
  }

  let discount = 0;
  if (coupon.type === 'percent') {
    discount = Math.min((subtotal * coupon.value) / 100, coupon.maxDiscount || Infinity);
  } else if (coupon.type === 'flat') {
    discount = coupon.value;
  }

  res.json({ success: true, code: coupon.code, discount: Math.round(discount) });
});

// ===================== PAYMENTS & ORDERS APIS =====================
app.post('/api/payment/process', async (req, res) => {
  const { paymentMethod, amount, userEmail, orderId } = req.body;
  if (!userEmail || userEmail === 'guest@foody.com') {
    return res.status(401).json({ success: false, message: 'Please sign in to process payment and place an order' });
  }
  if (!paymentMethod || !amount) {
    return res.status(400).json({ success: false, message: 'Payment method and amount required' });
  }
  
  const txnId = 'TXN_' + Math.random().toString(36).substring(2, 9).toUpperCase();
  
  const paymentRecord = {
    id: 'pay_' + Date.now(),
    orderId: orderId || null,
    userEmail: userEmail,
    amount: amount,
    paymentMethod: paymentMethod,
    transactionId: txnId,
    status: 'COMPLETED',
    createdAt: new Date().toISOString()
  };

  await db.addPayment(paymentRecord);

  res.json({
    success: true,
    status: 'COMPLETED',
    transactionId: txnId,
    payment: paymentRecord
  });
});

app.post('/api/orders', async (req, res) => {
  const { userEmail, userName, items, totalAmount, discount, finalAmount, paymentMethod, paymentTxn, etaMin } = req.body;
  if (!userEmail || userEmail === 'guest@foody.com') {
    return res.status(401).json({ success: false, message: 'Please sign in to place an order' });
  }
  if (!items || !items.length) {
    return res.status(400).json({ success: false, message: 'Order items are required' });
  }

  const orders = await db.getOrders();
  const maxOrderId = orders.reduce((m, o) => Math.max(m, o.id || 0), 1042);
  const newOrder = {
    id: maxOrderId + 1,
    userName: userName || 'Customer',
    userEmail: userEmail,
    items,
    totalAmount,
    discount: discount || 0,
    finalAmount: finalAmount || totalAmount,
    paymentMethod: paymentMethod || 'COD',
    paymentTxn: paymentTxn || 'TXN_COD',
    status: 'Order Placed',
    etaMin: etaMin || 15,
    createdAt: new Date().toISOString()
  };

  const products = await db.getProducts();
  for (const cartItem of items) {
    const product = products.find(p => p.id === cartItem.id);
    if (product && product.stock !== null) {
      await db.updateProduct(cartItem.id, { stock: Math.max(0, product.stock - cartItem.qty) });
    }
  }

  await db.addOrder(newOrder);
  res.json({ success: true, order: newOrder });
});

app.get('/api/orders', async (req, res) => {
  const { email } = req.query;
  const orders = await db.getOrders();
  if (email && email.toLowerCase() !== 'admin@foody.com') {
    const userOrders = orders.filter(o => o.userEmail.toLowerCase() === email.toLowerCase());
    return res.json({ success: true, orders: userOrders });
  }
  res.json({ success: true, orders });
});

app.patch('/api/orders/:id/status', async (req, res) => {
  const orderId = parseInt(req.params.id);
  const { status } = req.body;
  const updatedOrder = await db.updateOrderStatus(orderId, status);
  if (!updatedOrder) return res.status(404).json({ success: false, message: 'Order not found' });
  res.json({ success: true, order: updatedOrder });
});

// Start Server
const server = app.listen(PORT, () => {
  console.log(`🔥 FOODY Server running on http://localhost:${PORT}`);
  db.connectDB();
});

server.on('error', (err) => {
  if (err.code === 'EADDRINUSE') {
    console.error(`⚠️ Port ${PORT} is already in use by another process.`);
    console.error(`Please stop the existing process or run with another port, e.g. $env:PORT=5001; node server.js`);
  } else {
    console.error('Server error:', err);
  }
});
