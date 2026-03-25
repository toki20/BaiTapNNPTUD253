const express = require('express');
const mongoose = require('mongoose');

const app = express();
app.use(express.json());

// --- MODELS ---
const inventorySchema = new mongoose.Schema({
  product: {
    type: mongoose.Schema.Types.ObjectId,
    ref: 'Product',
    required: true,
    unique: true
  },
  stock:     { type: Number, min: 0, default: 0 },
  reserved:  { type: Number, min: 0, default: 0 },
  soldCount: { type: Number, min: 0, default: 0 }
}, { timestamps: true });

const Inventory = mongoose.model('Inventory', inventorySchema);

const productSchema = new mongoose.Schema({
  name:        { type: String, required: true },
  description: { type: String }
}, { timestamps: true });

// Auto-create Inventory whenever a Product is saved for the first time
productSchema.post('save', async function(doc, next) {
  try {
    const existing = await Inventory.findOne({ product: doc._id });
    if (!existing) {
      await Inventory.create({ product: doc._id });
    }
    next();
  } catch (err) {
    next(err);
  }
});

const Product = mongoose.model('Product', productSchema);

// --- ROUTES ---

// Create a product  (auto-creates linked inventory)
app.post('/product', async (req, res) => {
  try {
    const { name, description } = req.body;
    const product = new Product({ name, description });
    await product.save();
    res.status(201).json({ message: 'Product created (Inventory auto-created)', product });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

// Get all inventories (join with product)
app.get('/inventory', async (req, res) => {
  try {
    const inventories = await Inventory.find().populate('product');
    res.status(200).json(inventories);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Get inventory by ID (join with product)
app.get('/inventory/:id', async (req, res) => {
  try {
    const inv = await Inventory.findById(req.params.id).populate('product');
    if (!inv) return res.status(404).json({ message: 'Inventory not found' });
    res.status(200).json(inv);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Add stock  POST { product, quantity }
app.post('/inventory/add_stock', async (req, res) => {
  try {
    const { product, quantity } = req.body;
    if (!quantity || quantity <= 0) return res.status(400).json({ error: 'quantity must be > 0' });

    const inv = await Inventory.findOneAndUpdate(
      { product },
      { $inc: { stock: quantity } },
      { new: true, runValidators: true }
    );
    if (!inv) return res.status(404).json({ error: 'Inventory not found for this product' });
    res.status(200).json({ message: 'Stock added successfully', inventory: inv });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

// Remove stock  POST { product, quantity }
app.post('/inventory/remove_stock', async (req, res) => {
  try {
    const { product, quantity } = req.body;
    if (!quantity || quantity <= 0) return res.status(400).json({ error: 'quantity must be > 0' });

    const inv = await Inventory.findOne({ product });
    if (!inv) return res.status(404).json({ error: 'Inventory not found' });
    if (inv.stock < quantity) return res.status(400).json({ error: 'Not enough stock available' });

    inv.stock -= quantity;
    await inv.save();
    res.status(200).json({ message: 'Stock removed successfully', inventory: inv });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

// Reservation  POST { product, quantity }  — decrease stock, increase reserved
app.post('/inventory/reservation', async (req, res) => {
  try {
    const { product, quantity } = req.body;
    if (!quantity || quantity <= 0) return res.status(400).json({ error: 'quantity must be > 0' });

    const inv = await Inventory.findOne({ product });
    if (!inv) return res.status(404).json({ error: 'Inventory not found' });
    if (inv.stock < quantity) return res.status(400).json({ error: 'Not enough stock to reserve' });

    inv.stock    -= quantity;
    inv.reserved += quantity;
    await inv.save();
    res.status(200).json({ message: 'Stock reserved successfully', inventory: inv });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

// Sold  POST { product, quantity }  — decrease reserved, increase soldCount
app.post('/inventory/sold', async (req, res) => {
  try {
    const { product, quantity } = req.body;
    if (!quantity || quantity <= 0) return res.status(400).json({ error: 'quantity must be > 0' });

    const inv = await Inventory.findOne({ product });
    if (!inv) return res.status(404).json({ error: 'Inventory not found' });
    if (inv.reserved < quantity) return res.status(400).json({ error: 'Not enough reserved stock to confirm sale' });

    inv.reserved  -= quantity;
    inv.soldCount += quantity;
    await inv.save();
    res.status(200).json({ message: 'Sale confirmed successfully', inventory: inv });
  } catch (err) {
    res.status(400).json({ error: err.message });
  }
});

// Export for programmatic use (tests / report generation)
module.exports = { app, Inventory, Product };

// Only connect & listen when run directly
if (require.main === module) {
  const MONGO_URI = process.env.MONGO_URI || 'mongodb://localhost:27017/inventory_db';
  mongoose.connect(MONGO_URI)
    .then(() => {
      console.log(`Connected to MongoDB: ${MONGO_URI}`);
      app.listen(3000, () => console.log('Server running on http://localhost:3000'));
    })
    .catch(err => console.error('MongoDB connection error:', err));
}
