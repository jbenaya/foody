const mongoose = require('mongoose');

const restaurantSchema = new mongoose.Schema({
  id: { type: String, required: true, unique: true },
  name: { type: String, required: true },
  lat: { type: Number, default: 12.97 },
  lng: { type: Number, default: 77.59 },
  dark: { type: Boolean, default: false },
  rating: { type: Number, default: 4.5 },
  reviewsCount: { type: Number, default: 100 },
  cuisines: [{ type: String }],
  image: { type: String, required: true },
  coverImage: { type: String, required: true },
  address: { type: String, default: 'City Center' },
  tieUpPartner: { type: Boolean, default: true },
  status: { type: String, default: 'Active' }
});

module.exports = mongoose.model('Restaurant', restaurantSchema);
