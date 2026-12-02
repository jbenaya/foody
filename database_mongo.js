const mongoose = require('mongoose');
const fs = require('fs');
const path = require('path');

const User = require('./models/User');
const Restaurant = require('./models/Restaurant');
const Product = require('./models/Product');
const Coupon = require('./models/Coupon');
const Payment = require('./models/Payment');
const Order = require('./models/Order');

const MONGO_URI = process.env.MONGO_URI || 'mongodb://127.0.0.1:27017/foody_db';

let isConnectedToMongo = false;
let fileFallbackDb = require('./database');

async function connectDB() {
  try {
    await mongoose.connect(MONGO_URI, {
      serverSelectionTimeoutMS: 1000
    });
    isConnectedToMongo = true;
    console.log('🍃 MongoDB Connected Successfully via Mongoose ODM to:', MONGO_URI);
    await seedMongoDB();
  } catch (err) {
    console.log('⚠️ Local MongoDB Service not active (or timeout). Using persistent JSON storage fallback.');
    isConnectedToMongo = false;
  }
}

async function seedMongoDB() {
  if (!isConnectedToMongo) return;
  try {
    const userCount = await User.countDocuments();
    if (userCount === 0) {
      const initialData = JSON.parse(fs.readFileSync(path.join(__dirname, 'foody_db.json'), 'utf-8'));
      await User.insertMany(initialData.users);
      await Restaurant.insertMany(initialData.restaurants);
      await Product.insertMany(initialData.products);
      await Coupon.insertMany(initialData.coupons);
      await Payment.insertMany(initialData.payments);
      await Order.insertMany(initialData.orders);
      console.log('🌱 MongoDB Collections Seeded Successfully with FOODY dataset!');
    }
  } catch (e) {
    console.error('MongoDB Seeding error:', e.message);
  }
}

// Data Access Abstraction Layer
module.exports = {
  connectDB,
  isMongo: () => isConnectedToMongo,
  
  getUsers: async () => isConnectedToMongo ? await User.find() : fileFallbackDb.getUsers(),
  findUserByEmail: async (email) => isConnectedToMongo ? await User.findOne({ email: new RegExp('^' + email + '$', 'i') }) : fileFallbackDb.findUserByEmail(email),
  addUser: async (userData) => {
    if (isConnectedToMongo) {
      const user = new User(userData);
      return await user.save();
    } else {
      return fileFallbackDb.addUser(userData);
    }
  },

  getRestaurants: async () => isConnectedToMongo ? await Restaurant.find() : fileFallbackDb.getRestaurants(),
  addRestaurant: async (restData) => {
    fileFallbackDb.addRestaurant(restData);
    if (isConnectedToMongo) {
      const rest = new Restaurant(restData);
      return await rest.save();
    }
    return restData;
  },
  updateRestaurant: async (id, updateData) => {
    fileFallbackDb.updateRestaurant(id, updateData);
    if (isConnectedToMongo) {
      return await Restaurant.findOneAndUpdate({ id: String(id) }, updateData, { new: true });
    }
    return updateData;
  },
  deleteRestaurant: async (id) => {
    fileFallbackDb.deleteRestaurant(id);
    if (isConnectedToMongo) {
      return await Restaurant.findOneAndDelete({ id: String(id) });
    }
    return true;
  },

  getProducts: async () => isConnectedToMongo ? await Product.find() : fileFallbackDb.getProducts(),
  addProduct: async (productData) => {
    fileFallbackDb.addProduct(productData);
    if (isConnectedToMongo) {
      const p = new Product(productData);
      return await p.save();
    }
    return productData;
  },
  updateProduct: async (id, updateData) => {
    fileFallbackDb.updateProduct(id, updateData);
    if (isConnectedToMongo) {
      return await Product.findOneAndUpdate({ id: Number(id) }, updateData, { new: true });
    }
    return updateData;
  },
  deleteProduct: async (id) => {
    fileFallbackDb.deleteProduct(id);
    if (isConnectedToMongo) {
      return await Product.findOneAndDelete({ id: Number(id) });
    }
    return true;
  },

  getCoupons: async () => isConnectedToMongo ? await Coupon.find() : fileFallbackDb.getCoupons(),

  getPayments: async () => isConnectedToMongo ? await Payment.find() : fileFallbackDb.getPayments(),
  addPayment: async (paymentData) => {
    if (isConnectedToMongo) {
      const pay = new Payment(paymentData);
      return await pay.save();
    } else {
      return fileFallbackDb.addPayment(paymentData);
    }
  },

  getOrders: async () => isConnectedToMongo ? await Order.find() : fileFallbackDb.getOrders(),
  addOrder: async (orderData) => {
    if (isConnectedToMongo) {
      const ord = new Order(orderData);
      return await ord.save();
    } else {
      return fileFallbackDb.addOrder(orderData);
    }
  },
  updateOrderStatus: async (id, status) => {
    if (isConnectedToMongo) {
      return await Order.findOneAndUpdate({ id: Number(id) }, { status }, { new: true });
    } else {
      return fileFallbackDb.updateOrderStatus(id, status);
    }
  }
};
