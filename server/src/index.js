import "dotenv/config";
import express from "express";
import cors from "cors";
import { authRouter } from "./authRoutes.js";
import { studentsRouter } from "./students.js";

const app = express();
const PORT = process.env.PORT || 4000;

app.use(
  cors({
    origin: true,
    credentials: true,
  })
);
app.use(express.json({ limit: "2mb" }));

app.get("/api/health", (_req, res) => res.json({ ok: true }));

app.use("/api/auth", authRouter);
app.use("/api/students", studentsRouter);

app.use((err, _req, res, _next) => {
  console.error(err);
  res.status(500).json({ error: "Error interno" });
});

app.listen(PORT, "0.0.0.0", () => {
  console.log(`Servidor registro educativo en http://0.0.0.0:${PORT}`);
});
