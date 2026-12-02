const mongoose = require('mongoose');

const couponSchema = new mongoose.Schema({
  code: { type: String, required: true, unique: true },
  type: { type: String, enum: ['flat', 'percent'], default: 'flat' },
  value: { type: Number, required: true },
  maxDiscount: { type: Number, default: 999 },
  minOrder: { type: Number, default: 0 }
});

module.exports = mongoose.model('Coupon', couponSchema);
