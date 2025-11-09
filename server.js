import express from "express";
import cors from "cors";
import fs from "fs";
import ExcelJS from "exceljs";

const app = express();
app.use(cors());
app.use(express.json());

const PORT = 4000;
const REGISTROS_FILE = "./registros.json"; // aquí se guardarán los registros

// Crear archivo si no existe
if (!fs.existsSync(REGISTROS_FILE)) {
  fs.writeFileSync(REGISTROS_FILE, JSON.stringify([]));
}

// ✅ Ruta para registrar asistencia
app.post("/api/registrar", (req, res) => {
  const { numeroNomina, nombre, diasSeleccionados } = req.body;

  if (!numeroNomina || !nombre || !diasSeleccionados?.length) {
    return res.status(400).json({ error: "Datos incompletos" });
  }

  const registro = {
    numeroNomina,
    nombre,
    diasSeleccionados,
    fechaHora: new Date().toLocaleString("es-MX", { timeZone: "America/Mexico_City" }),
  };

  const registros = JSON.parse(fs.readFileSync(REGISTROS_FILE));
  registros.push(registro);
  fs.writeFileSync(REGISTROS_FILE, JSON.stringify(registros, null, 2));

  res.json({ message: "Registro guardado correctamente" });
});

// ✅ Ruta para descargar registros en Excel
app.get("/api/descargar-excel", async (req, res) => {
  const registros = JSON.parse(fs.readFileSync(REGISTROS_FILE));

  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Registros Comedor");

  worksheet.columns = [
    { header: "Número de Nómina", key: "numeroNomina", width: 20 },
    { header: "Nombre", key: "nombre", width: 30 },
    { header: "Días Seleccionados", key: "diasSeleccionados", width: 40 },
    { header: "Fecha y Hora", key: "fechaHora", width: 25 },
  ];

  registros.forEach((r) => {
    worksheet.addRow({
      numeroNomina: r.numeroNomina,
      nombre: r.nombre,
      diasSeleccionados: r.diasSeleccionados.join(", "),
      fechaHora: r.fechaHora,
    });
  });

  const filePath = "./registros_comedor.xlsx";
  await workbook.xlsx.writeFile(filePath);

  res.download(filePath);
});

app.listen(PORT, () => {
  console.log(`🚀 Servidor corriendo en http://localhost:${PORT}`);
});
