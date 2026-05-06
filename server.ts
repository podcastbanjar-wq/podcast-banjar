import express from "express";
import { createServer as createViteServer } from "vite";
import path from "path";
import fs from "fs";
import { v4 as uuidv4 } from "uuid";
import { fileURLToPath } from "url";
import { User, Report, Payment, PackageType, PaymentStatus, ReportCategory } from "./src/types.ts";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const DB_PATH = path.join(__dirname, "db.json");

// Initial data if DB doesn't exist
const initialData = {
  users: [],
  reports: [],
  payments: []
};

// Database helper
const getStore = () => {
  if (!fs.existsSync(DB_PATH)) {
    fs.writeFileSync(DB_PATH, JSON.stringify(initialData, null, 2));
  }
  return JSON.parse(fs.readFileSync(DB_PATH, "utf8"));
};

const saveStore = (data: any) => {
  fs.writeFileSync(DB_PATH, JSON.stringify(data, null, 2));
};

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: "50mb" }));
  app.use(express.urlencoded({ limit: "50mb", extended: true }));

  // API Routes
  app.get("/api/users", (req, res) => {
    const store = getStore();
    res.json(store.users);
  });

  app.get("/api/users/:id", (req, res) => {
    const store = getStore();
    const user = store.users.find((u: User) => u.id === req.params.id);
    if (user) res.json(user);
    else res.status(404).json({ error: "User not found" });
  });

  app.post("/api/users", (req, res) => {
    const userData = req.body;
    const store = getStore();
    const newUser: User = {
      ...userData,
      id: uuidv4(),
      balance: Number(userData.balance) || 0,
      price: Number(userData.price) || Number(userData.balance) || 0
    };
    store.users.push(newUser);
    saveStore(store);
    res.json(newUser);
  });

  app.post("/api/reports", (req, res) => {
    const { userId, userName, category, description } = req.body;
    const store = getStore();
    const newReport: Report = {
      id: uuidv4(),
      userId,
      userName,
      category,
      description,
      createdAt: new Date().toISOString(),
      status: "pending"
    };
    store.reports.push(newReport);
    saveStore(store);
    res.json(newReport);
  });

  app.get("/api/reports", (req, res) => {
    const store = getStore();
    res.json(store.reports);
  });

  app.post("/api/payments", (req, res) => {
    const { userId, amount, unitCode, danaNumber } = req.body;
    const store = getStore();
    const newPayment: Payment = {
      id: uuidv4(),
      userId,
      amount,
      unitCode,
      danaNumber,
      status: PaymentStatus.WAITING,
      createdAt: new Date().toISOString()
    };
    store.payments.push(newPayment);
    saveStore(store);
    res.json(newPayment);
  });

  app.post("/api/admin/bulk-users", (req, res) => {
    const { users } = req.body;
    if (!Array.isArray(users)) {
      return res.status(400).json({ error: "Invalid data format" });
    }
    const store = getStore();
    const newUsers = users.map(u => ({
      ...u,
      id: u.id || uuidv4(),
      balance: Number(u.balance) || 0
    }));
    // To avoid duplicates, maybe we should check unitCode? 
    // For now, let's just append.
    store.users = [...store.users, ...newUsers];
    saveStore(store);
    res.json({ message: "Import success", count: newUsers.length });
  });

  app.post("/api/admin/clear-users", (req, res) => {
    const store = getStore();
    store.users = [];
    store.reports = [];
    store.payments = [];
    saveStore(store);
    res.json({ message: "Store cleared" });
  });

  app.put("/api/users/:id", (req, res) => {
    const store = getStore();
    const userId = req.params.id;
    const updateData = req.body;
    
    const userIndex = store.users.findIndex(u => u.id === userId);
    if (userIndex !== -1) {
      store.users[userIndex] = {
        ...store.users[userIndex],
        ...updateData,
        balance: Number(updateData.balance) || store.users[userIndex].balance,
        price: Number(updateData.price) || store.users[userIndex].price
      };
      saveStore(store);
      res.json(store.users[userIndex]);
    } else {
      res.status(404).json({ error: "User not found" });
    }
  });

  app.delete("/api/users", (req, res) => {
    saveStore({ users: [], reports: [], payments: [] });
    res.json({ message: "All data cleared successfully" });
  });

  app.delete("/api/admin/users/:id", (req, res) => {
    const store = getStore();
    const userId = req.params.id;
    store.users = store.users.filter(u => u.id !== userId);
    saveStore(store);
    res.json({ message: "User deleted" });
  });

  app.get("/api/payments", (req, res) => {
    const store = getStore();
    res.json(store.payments);
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
