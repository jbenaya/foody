const mongoose = require('mongoose');

const orderItemSchema = new mongoose.Schema({
  id: Number,
  name: String,
  price: Number,
  qty: Number
});

const orderSchema = new mongoose.Schema({
  id: { type: Number, required: true, unique: true },
  userName: { type: String, default: 'Guest User' },
  userEmail: { type: String, required: true },
  items: [orderItemSchema],
  totalAmount: { type: Number, required: true },
  discount: { type: Number, default: 0 },
  finalAmount: { type: Number, required: true },
  paymentMethod: { type: String, default: 'COD' },
  paymentTxn: { type: String, default: 'TXN_COD' },
  status: { type: String, default: 'Order Placed' },
  etaMin: { type: Number, default: 15 },
  createdAt: { type: Date, default: Date.now }
});

module.exports = mongoose.model('Order', orderSchema);
