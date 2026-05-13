import { Router } from "express";
import multer from "multer";
import { PrismaClient } from "@prisma/client";
import { authMiddleware, requireAdmin } from "./auth.js";
import { buildStudentsWorkbook, parseImportWorkbook } from "./excel.js";

const prisma = new PrismaClient();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 15 * 1024 * 1024 } });

export const studentsRouter = Router();
studentsRouter.use(authMiddleware);

async function nextNumero(tx) {
  const agg = await tx.student.aggregate({ _max: { numero: true } });
  return (agg._max.numero ?? 0) + 1;
}

studentsRouter.get("/", async (req, res) => {
  const list = await prisma.student.findMany({
    orderBy: { numero: "asc" },
    include: { createdBy: { select: { username: true } } },
  });
  res.json(list);
});

studentsRouter.post("/", async (req, res) => {
  const {
    nombre,
    carnet,
    celular,
    carrera,
    fecha,
    pago,
    mesQuePago,
    mesQueDebe,
    observacion,
    beca,
  } = req.body;
  if (!nombre || String(nombre).trim() === "")
    return res.status(400).json({ error: "El nombre es obligatorio" });

  const created = await prisma.$transaction(async (tx) => {
    const numero = await nextNumero(tx);
    return tx.student.create({
      data: {
        numero,
        nombre: String(nombre).trim(),
        carnet: String(carnet ?? "").trim(),
        celular: String(celular ?? "").trim(),
        carrera: String(carrera ?? "").trim(),
        fecha: fecha ? new Date(fecha) : null,
        pago: String(pago ?? "").trim(),
        mesQuePago: String(mesQuePago ?? "").trim(),
        mesQueDebe: String(mesQueDebe ?? "").trim(),
        observacion: String(observacion ?? "").trim(),
        beca: String(beca ?? "").trim(),
        createdById: req.user.sub,
      },
    });
  });
  res.status(201).json(created);
});

studentsRouter.patch("/:id", async (req, res) => {
  const id = parseInt(req.params.id, 10);
  if (isNaN(id)) return res.status(400).json({ error: "ID inválido" });

  const existing = await prisma.student.findUnique({ where: { id } });
  if (!existing) return res.status(404).json({ error: "No encontrado" });

  const {
    nombre,
    carnet,
    celular,
    carrera,
    fecha,
    pago,
    mesQuePago,
    mesQueDebe,
    observacion,
    beca,
    numero,
  } = req.body;

  const data = {};
  if (nombre != null) data.nombre = String(nombre).trim();
  if (carnet != null) data.carnet = String(carnet).trim();
  if (celular != null) data.celular = String(celular).trim();
  if (carrera != null) data.carrera = String(carrera).trim();
  if (fecha !== undefined) data.fecha = fecha ? new Date(fecha) : null;
  if (pago != null) data.pago = String(pago).trim();
  if (mesQuePago != null) data.mesQuePago = String(mesQuePago).trim();
  if (mesQueDebe != null) data.mesQueDebe = String(mesQueDebe).trim();
  if (observacion != null) data.observacion = String(observacion).trim();
  if (beca != null) data.beca = String(beca).trim();

  if (numero != null) {
    if (req.user.role !== "ADMIN")
      return res.status(403).json({ error: "Solo el administrador puede cambiar el número de registro" });
    const n = parseInt(numero, 10);
    if (!isNaN(n)) {
      const clash = await prisma.student.findFirst({ where: { numero: n, NOT: { id } } });
      if (clash) return res.status(400).json({ error: "Ese número ya está en uso" });
      data.numero = n;
    }
  }

  if (Object.keys(data).length === 0)
    return res.status(400).json({ error: "No hay cambios para guardar" });

  const updated = await prisma.student.update({ where: { id }, data });
  res.json(updated);
});

studentsRouter.delete("/:id", requireAdmin, async (req, res) => {
  const id = parseInt(req.params.id, 10);
  if (isNaN(id)) return res.status(400).json({ error: "ID inválido" });
  try {
    await prisma.student.delete({ where: { id } });
    res.json({ ok: true });
  } catch {
    res.status(404).json({ error: "No encontrado" });
  }
});

studentsRouter.get("/export.xlsx", async (_req, res) => {
  const list = await prisma.student.findMany({ orderBy: { numero: "asc" } });
  const buf = await buildStudentsWorkbook(list, null);
  res.setHeader(
    "Content-Type",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  );
  res.setHeader("Content-Disposition", "attachment; filename=estudiantes.xlsx");
  res.send(buf);
});

studentsRouter.post("/import", upload.single("file"), async (req, res) => {
  if (!req.file?.buffer) return res.status(400).json({ error: "Archivo requerido" });
  let parsed;
  try {
    parsed = await parseImportWorkbook(req.file.buffer);
  } catch (e) {
    return res.status(400).json({ error: e.message || "Excel inválido" });
  }

  const { rows } = parsed;
  if (!rows.length) return res.status(400).json({ error: "No hay filas para importar" });

  let created = 0;
  const errors = [];

  await prisma.$transaction(async (tx) => {
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      try {
        let numero = r.numero;
        if (numero == null) numero = await nextNumero(tx);
        else {
          const exists = await tx.student.findUnique({ where: { numero } });
          if (exists) {
            numero = await nextNumero(tx);
          }
        }
        await tx.student.create({
          data: {
            numero,
            nombre: r.nombre,
            carnet: r.carnet,
            celular: r.celular,
            carrera: r.carrera,
            fecha: r.fecha,
            pago: r.pago,
            mesQuePago: r.mesQuePago,
            mesQueDebe: r.mesQueDebe,
            observacion: r.observacion,
            beca: r.beca,
            createdById: req.user.sub,
          },
        });
        created++;
      } catch (e) {
        errors.push(`Fila ${i + 2}: ${e.message || "error"}`);
      }
    }
  });

  res.json({ created, errors, total: rows.length });
});

studentsRouter.post("/export-styled", upload.single("template"), async (req, res) => {
  const list = await prisma.student.findMany({ orderBy: { numero: "asc" } });
  const buf = await buildStudentsWorkbook(list, req.file?.buffer ?? null);
  res.setHeader(
    "Content-Type",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  );
  res.setHeader("Content-Disposition", "attachment; filename=estudiantes_estilos.xlsx");
  res.send(buf);
});
