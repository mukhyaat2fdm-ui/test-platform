// 1️⃣ Firebase Admin SDK
const admin = require("firebase-admin");
const serviceAccount = require("./firebase-key.json");

admin.initializeApp({
  credential: admin.credential.cert(serviceAccount),
});

const db = admin.firestore();

// 2️⃣ Express сервер
const express = require("express");
const cors = require("cors");

const app = express();
app.use(cors());
app.use(express.json());

// ✅ МІНЕ ЕҢ МАҢЫЗДЫ ЖОЛ (UI үшін)
// public папкадағы index.html‑ды браузерге береді
app.use(express.static("public/html"));

// 3️⃣ Health check (сервер тексеру)
app.get("/health", (req, res) => {
  res.json({ status: "OK", server: "running" });
});

// 4️⃣ Firestore‑дан сұрақтарды алу
app.get("/questions", async (req, res) => {
  try {
    const snapshot = await db.collection("questions").get();
    const questions = snapshot.docs.map(doc => ({
      id: doc.id,
      ...doc.data(),
    }));
    res.json(questions);
  } catch (error) {
    console.error(error);
    res.status(500).json({ error: "Failed to fetch questions" });
  }
});

// 5️⃣ Серверді іске қосу (ӘРҚАШАН СОҢЫНДА)
app.listen(3000, () => {
  console.log("Server running at http://localhost:3000");
});