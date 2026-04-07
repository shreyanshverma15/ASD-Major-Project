import express from "express";
import {
  addToCart,
  getCart,
  getOrders,
  placeOrder,
  updateOrder
} from "../controllers/orderController.js";
import { adminOnly, protect } from "../middleware/authMiddleware.js";

const router = express.Router();

router.get("/cart", protect, getCart);
router.post("/cart", protect, addToCart);
router.post("/place", protect, placeOrder);
router.get("/", protect, getOrders);
router.put("/:id", protect, adminOnly, updateOrder);

export default router;
