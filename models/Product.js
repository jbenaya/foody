const mongoose = require('mongoose');

const productSchema = new mongoose.Schema({
  id: { type: Number, required: true, unique: true },
  restId: { type: String, required: true },
  name: { type: String, required: true },
  desc: { type: String, default: '' },
  price: { type: Number, required: true },
  instant: { type: Boolean, default: false },
  prep: { type: Number, default: 15 },
  stock: { type: Number, default: null },
  img: { type: String, required: true },
  bestseller: { type: Boolean, default: false },
  category: { type: String, required: true },
  calories: { type: Number, default: 350 }
});

module.exports = mongoose.model('Product', productSchema);
