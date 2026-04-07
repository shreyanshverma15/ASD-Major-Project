import Order from "../models/Order.js";
import User from "../models/User.js";
import Notification from "../models/Notification.js";

// Get cart
export const getCart = async (req, res) => {
  const user = await User.findById(req.user._id);
  res.json(user.cart || []);
};

// Add to cart
export const addToCart = async (req, res) => {
  const { name, price, quantity } = req.body;
  const user = await User.findById(req.user._id);

  user.cart.push({ name, price, quantity });
  await user.save();

  res.status(201).json(user.cart);
};

// Place order
export const placeOrder = async (req, res) => {
  const user = await User.findById(req.user._id);

  if (!user.cart.length) {
    return res.status(400).json({ message: "Cart is empty" });
  }

  const totalAmount = user.cart.reduce(
    (sum, item) => sum + item.price * item.quantity,
    0
  );

  const order = await Order.create({
    user: user._id,
    items: user.cart,
    totalAmount,
    paymentMethod: "COD",
    paymentStatus: "pending"
  });

  user.cart = [];
  await user.save();

  await Notification.create({
    user: user._id,
    title: "Order Placed",
    message: "Your medical order has been placed with Cash on Delivery."
  });

  res.status(201).json(order);
};

// Get orders
export const getOrders = async (req, res) => {
  const { search = "" } = req.query;

  const baseQuery = req.user.role === "admin" ? {} : { user: req.user._id };
  const orders = await Order.find(baseQuery)
    .populate("user", "name email")
    .sort({ createdAt: -1 });

  const filtered = orders.filter(
    (order) =>
      order.user?.name?.toLowerCase().includes(search.toLowerCase()) ||
      order.items.some((item) =>
        item.name.toLowerCase().includes(search.toLowerCase())
      )
  );

  res.json(filtered);
};

// Update order
export const updateOrder = async (req, res) => {
  const order = await Order.findById(req.params.id);

  if (!order) {
    return res.status(404).json({ message: "Order not found" });
  }

  order.orderStatus = req.body.orderStatus || order.orderStatus;
  order.paymentStatus = req.body.paymentStatus || order.paymentStatus;
  const updated = await order.save();

  await Notification.create({
    user: updated.user,
    title: "Order Updated",
    message: `Order status is now ${updated.orderStatus}.`
  });

  res.json(updated);
};
