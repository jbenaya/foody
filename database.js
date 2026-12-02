const fs = require('fs');
const path = require('path');

const DB_PATH = path.join(__dirname, 'foody_db.json');

// Initial Relational Database Schema & High-Accuracy Food Data
const initialData = {
  users: [
    {
      id: "u1",
      name: "Demo Customer",
      email: "user@foody.com",
      password: "user123",
      role: "user",
      phone: "+91 9876543210",
      createdAt: "2026-09-01T10:00:00Z"
    },
    {
      id: "u2",
      name: "Super Admin",
      email: "admin@foody.com",
      password: "admin123",
      role: "admin",
      phone: "+91 9999988888",
      createdAt: "2026-09-01T10:00:00Z"
    }
  ],
  restaurants: [
    {
      id: "r1",
      name: "Blaze Kitchen",
      lat: 12.974,
      lng: 77.596,
      dark: true,
      rating: 4.8,
      reviewsCount: 342,
      cuisines: ["Fast Food", "Beverages", "Snacks"],
      image: "https://images.unsplash.com/photo-1555396273-367ea4eb4db5?w=600",
      coverImage: "https://images.unsplash.com/photo-1517248135467-4c7edcad34c4?w=1200",
      address: "MG Road, Cyber Hub",
      tieUpPartner: true,
      status: "Active"
    },
    {
      id: "r2",
      name: "Grandma's Table",
      lat: 12.99,
      lng: 77.61,
      dark: false,
      rating: 4.9,
      reviewsCount: 512,
      cuisines: ["North Indian", "Mughlai", "Biryani"],
      image: "https://images.unsplash.com/photo-1517248135467-4c7edcad34c4?w=600",
      coverImage: "https://images.unsplash.com/photo-1544025162-d76694265947?w=1200",
      address: "Indiranagar 100ft Road",
      tieUpPartner: true,
      status: "Active"
    },
    {
      id: "r3",
      name: "Wok Express",
      lat: 12.973,
      lng: 77.592,
      dark: true,
      rating: 4.7,
      reviewsCount: 289,
      cuisines: ["Chinese", "Asian", "Pan-Asian"],
      image: "https://images.unsplash.com/photo-1540189549336-e6e99c3679fe?w=600",
      coverImage: "https://images.unsplash.com/photo-1552611052-33e04de081de?w=1200",
      address: "Church Street Express Zone",
      tieUpPartner: true,
      status: "Active"
    },
    {
      id: "r4",
      name: "Tandoori Flame",
      lat: 12.968,
      lng: 77.6,
      dark: true,
      rating: 4.6,
      reviewsCount: 198,
      cuisines: ["Kebabs", "Tandoori", "North Indian"],
      image: "https://images.unsplash.com/photo-1599488615731-7e5c2823ff28?w=600",
      coverImage: "https://images.unsplash.com/photo-1585937421612-70a008356fbe?w=1200",
      address: "Koramangala 4th Block",
      tieUpPartner: true,
      status: "Active"
    },
    {
      id: "r5",
      name: "Burger & Co.",
      lat: 12.976,
      lng: 77.588,
      dark: false,
      rating: 4.5,
      reviewsCount: 420,
      cuisines: ["Burgers", "American", "Sides"],
      image: "https://images.unsplash.com/photo-1568901346375-23c9450c58cd?w=600",
      coverImage: "https://images.unsplash.com/photo-1586190848861-99aa4a171e90?w=1200",
      address: "Lavelle Road Bistro",
      tieUpPartner: true,
      status: "Active"
    },
    {
      id: "r6",
      name: "Sweet Spot",
      lat: 12.982,
      lng: 77.605,
      dark: false,
      rating: 4.8,
      reviewsCount: 630,
      cuisines: ["Desserts", "Bakery", "Ice Cream"],
      image: "https://images.unsplash.com/photo-1551024709-8f23befc6f87?w=600",
      coverImage: "https://images.unsplash.com/photo-1606313564200-e75d5e30476c?w=1200",
      address: "Ulsoor Lake View",
      tieUpPartner: true,
      status: "Active"
    }
  ],
  products: [
    { id: 1, restId: "r1", name: "Loaded Cheese Fries", desc: "Crispy golden fries smothered in melted cheddar cheese, jalapeños & secret dip", price: 129, instant: true, prep: 2, stock: 4, img: "/food_images/dish_1.jpg", bestseller: true, category: "snacks", calories: 420 },
    { id: 2, restId: "r1", name: "Classic Cold Brew", desc: "Slow-steeped iced coffee for 20hrs, notes of dark chocolate & caramel", price: 99, instant: true, prep: 1, stock: 9, img: "/food_images/dish_2.jpg", bestseller: false, category: "beverages", calories: 15 },
    { id: 3, restId: "r3", name: "Veg Spring Rolls", desc: "Crispy golden rolls stuffed with julienned veggies & glass noodles", price: 149, instant: true, prep: 2, stock: 0, img: "/food_images/dish_3.jpg", bestseller: false, category: "snacks", calories: 280 },
    { id: 4, restId: "r2", name: "Butter Chicken", desc: "Tandoori chicken in velvety tomato-butter gravy, simmered 6hrs", price: 289, instant: false, prep: 25, stock: null, img: "/food_images/dish_4.jpg", bestseller: true, category: "mains", calories: 520 },
    { id: 5, restId: "r2", name: "Paneer Tikka Masala", desc: "Charred cottage cheese in smoky makhani sauce, fenugreek finish", price: 259, instant: false, prep: 22, stock: null, img: "/food_images/dish_5.jpg", bestseller: false, category: "mains", calories: 460 },
    { id: 6, restId: "r3", name: "Hakka Noodles", desc: "Wok-tossed noodles with soy, sesame, spring onion & szechuan pepper", price: 199, instant: false, prep: 18, stock: null, img: "/food_images/dish_6.jpg", bestseller: true, category: "mains", calories: 410 },
    { id: 7, restId: "r1", name: "Grab-Go Sandwich", desc: "Sourdough, smoked turkey, aged cheddar, arugula & dijon mustard", price: 119, instant: true, prep: 1, stock: 2, img: "/food_images/dish_7.jpg", bestseller: false, category: "mains", calories: 380 },
    { id: 8, restId: "r3", name: "Mango Lassi", desc: "Alphonso mango, cardamom, saffron & thick chilled yogurt", price: 79, instant: true, prep: 1, stock: 6, img: "/food_images/dish_8.jpg", bestseller: true, category: "beverages", calories: 180 },
    { id: 9, restId: "r4", name: "Tandoori Chicken Wings", desc: "24hr marinated wings, clay-oven charred, mint-coriander chutney", price: 219, instant: false, prep: 20, stock: null, img: "/food_images/dish_9.jpg", bestseller: true, category: "snacks", calories: 350, new: true },
    { id: 10, restId: "r4", name: "Dal Makhani", desc: "Black lentils slow-cooked 12hrs with cream, butter & kasoori methi", price: 199, instant: false, prep: 28, stock: null, img: "/food_images/dish_10.jpg", bestseller: false, category: "mains", calories: 380, new: true },
    { id: 11, restId: "r5", name: "Smash Burger", desc: "Double patty, caramelized onions, american cheese, brioche bun", price: 249, instant: false, prep: 15, stock: null, img: "/food_images/dish_11.jpg", bestseller: true, category: "mains", calories: 680 },
    { id: 12, restId: "r5", name: "Truffle Fries", desc: "Hand-cut french fries, parmesan dusted, white truffle oil, rosemary", price: 179, instant: true, prep: 3, stock: 5, img: "/food_images/dish_12.jpg", bestseller: false, category: "snacks", calories: 340 },
    { id: 13, restId: "r5", name: "BBQ Bacon Burger", desc: "Angus beef, crispy bacon, bourbon BBQ sauce, onion rings, brioche", price: 299, instant: false, prep: 18, stock: null, img: "/food_images/dish_13.jpg", bestseller: false, category: "mains", calories: 720, new: true },
    { id: 14, restId: "r6", name: "Chocolate Lava Cake", desc: "70% dark chocolate molten center, vanilla bean ice cream", price: 189, instant: true, prep: 2, stock: 3, img: "/food_images/dish_14.jpg", bestseller: true, category: "desserts", calories: 420 },
    { id: 15, restId: "r6", name: "Tiramisu Jar", desc: "Espresso-soaked ladyfingers, mascarpone cream, cocoa dust", price: 159, instant: true, prep: 1, stock: 7, img: "/food_images/dish_15.jpg", bestseller: false, category: "desserts", calories: 310 },
    { id: 16, restId: "r3", name: "Dim Sum Platter", desc: "Steamed har gow, siu mai, char siu bao dumplings — 8 pieces", price: 229, instant: false, prep: 20, stock: null, img: "/food_images/dish_16.jpg", bestseller: false, category: "snacks", calories: 290, new: true },
    { id: 17, restId: "r1", name: "Avocado Toast", desc: "Sourdough toast, smashed avocado, poached egg, chili flakes & microgreens", price: 169, instant: true, prep: 2, stock: 4, img: "/food_images/dish_17.jpg", bestseller: false, category: "mains", calories: 320 },
    { id: 18, restId: "r2", name: "Biryani Bowl", desc: "Basmati rice, saffron, slow-braised lamb, raita & salan", price: 349, instant: false, prep: 30, stock: null, img: "/food_images/dish_18.jpg", bestseller: true, category: "mains", calories: 580 },
    { id: 19, restId: "r4", name: "Garlic Naan (2pc)", desc: "Tandoor-baked flatbread, garlic butter, fresh coriander", price: 89, instant: true, prep: 3, stock: 12, img: "/food_images/dish_19.jpg", bestseller: false, category: "sides", calories: 220 },
    { id: 20, restId: "r5", name: "Loaded Nachos", desc: "Tortilla chips, queso cheese, jalapeños, pico de gallo, sour cream", price: 179, instant: true, prep: 3, stock: 6, img: "/food_images/dish_20.jpg", bestseller: false, category: "snacks", calories: 450 },
    { id: 21, restId: "r6", name: "Berry Smoothie Bowl", desc: "Açaí berry blend, mixed fresh berries, granola, coconut flakes, chia", price: 199, instant: true, prep: 2, stock: 5, img: "/food_images/dish_21.jpg", bestseller: false, category: "desserts", calories: 240 },
    { id: 22, restId: "r3", name: "Kung Pao Chicken", desc: "Wok-fried chicken, peanuts, dried red chili, sichuan peppercorn sauce", price: 249, instant: false, prep: 20, stock: null, img: "/food_images/dish_22.jpg", bestseller: false, category: "mains", calories: 430 },
    { id: 23, restId: "r1", name: "Matcha Latte", desc: "Ceremonial grade Japanese matcha, oat milk, raw honey", price: 139, instant: true, prep: 2, stock: 8, img: "/food_images/dish_23.jpg", bestseller: false, category: "beverages", calories: 120 },
    { id: 24, restId: "r2", name: "Gulab Jamun (3pc)", desc: "Soft milk-solid dumplings in warm cardamom sugar syrup & pistachio", price: 99, instant: true, prep: 1, stock: 10, img: "/food_images/dish_24.jpg", bestseller: true, category: "desserts", calories: 280 }
  ],
  payments: [
    {
      id: "pay_101",
      orderId: 1041,
      userEmail: "user@foody.com",
      amount: 228,
      paymentMethod: "UPI (GPay)",
      transactionId: "TXN_UPI_98741",
      status: "COMPLETED",
      createdAt: "2026-09-04T10:30:00Z"
    }
  ],
  orders: [
    {
      id: 1041,
      userName: "Demo Customer",
      userEmail: "user@foody.com",
      items: [
        { id: 1, name: "Loaded Cheese Fries", price: 129, qty: 1 },
        { id: 2, name: "Classic Cold Brew", price: 99, qty: 1 }
      ],
      totalAmount: 228,
      discount: 0,
      finalAmount: 228,
      paymentMethod: "UPI (GPay)",
      paymentTxn: "TXN_UPI_98741",
      status: "Delivered",
      etaMin: 10,
      createdAt: "2026-09-04T10:30:00Z"
    }
  ],
  coupons: [
    { code: "FOODY50", type: "percent", value: 50, maxDiscount: 150, minOrder: 199 },
    { code: "FIRST100", type: "flat", value: 100, minOrder: 299 },
    { code: "FREESHIP", type: "flat", value: 40, minOrder: 149 }
  ]
};

// Database Storage Controller
class FoodyDatabase {
  constructor() {
    this.init();
  }

  init() {
    // Always sync database file to ensure new food images and schema updates
    this.save(initialData);
    console.log('Database initialized with accurate food images & seed data at:', DB_PATH);
  }

  load() {
    try {
      const raw = fs.readFileSync(DB_PATH, 'utf8');
      return JSON.parse(raw);
    } catch (err) {
      console.error('Error reading database file:', err);
      return initialData;
    }
  }

  save(data) {
    try {
      fs.writeFileSync(DB_PATH, JSON.stringify(data, null, 2), 'utf8');
    } catch (err) {
      console.error('Error saving database:', err);
    }
  }

  // --- USER TABLE QUERIES ---
  getUsers() { return this.load().users || []; }
  findUserByEmail(email) {
    return this.getUsers().find(u => u.email.toLowerCase() === (email || '').toLowerCase());
  }
  addUser(user) {
    const db = this.load();
    db.users.push(user);
    this.save(db);
    return user;
  }

  // --- RESTAURANT TABLE QUERIES ---
  getRestaurants() { return this.load().restaurants || []; }
  addRestaurant(restaurant) {
    const db = this.load();
    db.restaurants.push(restaurant);
    this.save(db);
    return restaurant;
  }
  updateRestaurant(id, updates) {
    const db = this.load();
    const idx = db.restaurants.findIndex(r => r.id === id);
    if (idx !== -1) {
      db.restaurants[idx] = { ...db.restaurants[idx], ...updates };
      this.save(db);
      return db.restaurants[idx];
    }
    return null;
  }
  deleteRestaurant(id) {
    const db = this.load();
    db.restaurants = db.restaurants.filter(r => r.id !== id);
    this.save(db);
    return true;
  }

  // --- PRODUCT (MENU) TABLE QUERIES ---
  getProducts() { return this.load().products || []; }
  addProduct(product) {
    const db = this.load();
    db.products.push(product);
    this.save(db);
    return product;
  }
  updateProduct(id, updates) {
    const db = this.load();
    const idx = db.products.findIndex(p => p.id === id);
    if (idx !== -1) {
      db.products[idx] = { ...db.products[idx], ...updates };
      this.save(db);
      return db.products[idx];
    }
    return null;
  }
  deleteProduct(id) {
    const db = this.load();
    db.products = db.products.filter(p => p.id !== id);
    this.save(db);
    return true;
  }

  // --- PAYMENT TABLE QUERIES ---
  getPayments() { return this.load().payments || []; }
  addPayment(payment) {
    const db = this.load();
    db.payments.push(payment);
    this.save(db);
    return payment;
  }

  // --- ORDER TABLE QUERIES ---
  getOrders() { return this.load().orders || []; }
  addOrder(order) {
    const db = this.load();
    db.orders.unshift(order);
    this.save(db);
    return order;
  }
  updateOrderStatus(orderId, status) {
    const db = this.load();
    const order = db.orders.find(o => o.id === orderId);
    if (order) {
      order.status = status;
      this.save(db);
      return order;
    }
    return null;
  }

  // --- COUPON QUERIES ---
  getCoupons() { return this.load().coupons || []; }
}

module.exports = new FoodyDatabase();
