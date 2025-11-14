const express = require("express");
const fileUpload = require("express-fileupload");
const fs = require("fs");
const path = require("path");
const ExcelJS = require("exceljs");
const bodyParser = require("body-parser");
const cron = require("node-cron");

const app = express();
app.use(express.json());
app.use(bodyParser.urlencoded({ extended: true }));
app.use(fileUpload());
app.use(express.static(path.join(__dirname, "public")));

const PORT = 3000;
const DATA_DIR = path.join(__dirname, "data");
const LEGAJOS_JSON = path.join(DATA_DIR, "legajos.json");
const LEGAJOS_XLSX = path.join(DATA_DIR, "legajos.xlsx");
const REGISTROS_JSON = path.join(DATA_DIR, "registros.json");
const TICKETS_XLSX = path.join(DATA_DIR, "tickets_comedor.xlsx");
const ADMIN_PASSWORD = "Grimoldi25";

if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR);
if (!fs.existsSync(LEGAJOS_JSON)) fs.writeFileSync(LEGAJOS_JSON, "[]", "utf8");
if (!fs.existsSync(REGISTROS_JSON)) fs.writeFileSync(REGISTROS_JSON, "[]", "utf8");

// Weekly reset: every Monday at 00:00 overwrite the Excel (keep JSON)
cron.schedule("0 0 * * 1", () => {
  try {
    if (fs.existsSync(TICKETS_XLSX)) {
      fs.unlinkSync(TICKETS_XLSX);
      console.log("✅ tickets_comedor.xlsx reset on Monday");
    }
  } catch (e) { console.error("Error resetting weekly excel:", e); }
});

function leerLegajos() {
  try {
    if (fs.existsSync(LEGAJOS_JSON)) {
      const txt = fs.readFileSync(LEGAJOS_JSON, "utf8");
      return JSON.parse(txt || "[]");
    } else if (fs.existsSync(LEGAJOS_XLSX)) {
      // lazy read via ExcelJS
      const workbook = new ExcelJS.Workbook();
      const data = [];
      return data; // caller should upload XLSX via admin
    } else {
      return [];
    }
  } catch (err) {
    console.error("Error reading legajos:", err);
    return [];
  }
}

async function asegurarExcelActualizado() {
  try {
    const registros = JSON.parse(fs.readFileSync(REGISTROS_JSON, "utf8") || "[]");
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("Tickets");
    sheet.addRow(["Legajo", "Nombre", "Apellido", "Empresa", "Franja", "FechaHora"]);
    registros.forEach(r => sheet.addRow([r.legajo, r.nombre, r.apellido, r.empresa, r.franja, r.fechaHora]));
    await workbook.xlsx.writeFile(TICKETS_XLSX);
  } catch (err) { console.error("Error writing excel:", err); }
}

// Upload legajos.xlsx (first sheet columns: legajo, nombre, apellido, empresa)
app.post("/upload-legajos", async (req, res) => {
  try {
    if (!req.files || !req.files.file) return res.status(400).send("No file uploaded");
    const file = req.files.file;
    const tempPath = path.join(DATA_DIR, file.name);
    await file.mv(tempPath);
    // convert to JSON using ExcelJS
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(tempPath);
    const sheet = workbook.worksheets[0];
    const rows = [];
    sheet.eachRow((row, idx) => {
      if (idx === 1) return;
      const vals = row.values.slice(1);
      const [legajo, nombre, apellido, empresa] = vals;
      rows.push({ legajo: String(legajo), nombre: String(nombre), apellido: String(apellido), empresa: String(empresa) });
    });
    fs.writeFileSync(LEGAJOS_JSON, JSON.stringify(rows, null, 2), "utf8");
    fs.unlinkSync(tempPath);
    res.send("OK");
  } catch (err) {
    console.error(err);
    res.status(500).send("Error processing file");
  }
});

app.post("/registrar", async (req, res) => {
  try {
    const { legajo } = req.body;
    if (!legajo) return res.status(400).send("Falta legajo");
    const legajos = leerLegajos();
    const persona = legajos.find(l => String(l.legajo || l.Legajo) === String(legajo));
    if (!persona) return res.status(404).send("Legajo no encontrado");
    const now = new Date();
    const h = now.getHours();
    let franja = "Fuera de horario";
    if (h >= 7 && h < 12) franja = "Desayuno";
    else if (h >= 12 && h < 15) franja = "Almuerzo";
    else if (h >= 15 && h < 20) franja = "Merienda";
    const registros = JSON.parse(fs.readFileSync(REGISTROS_JSON, "utf8") || "[]");
    const fechaHora = now.toLocaleString("es-AR");
    const nuevo = {
      legajo: String(legajo),
      nombre: persona.nombre || persona.Nombre || "",
      apellido: persona.apellido || persona.Apellido || "",
      empresa: persona.empresa || persona.Empresa || "",
      franja,
      fechaHora
    };
    registros.push(nuevo);
    fs.writeFileSync(REGISTROS_JSON, JSON.stringify(registros, null, 2), "utf8");
    await asegurarExcelActualizado();
    res.json({ ok: true, persona: { nombre: nuevo.nombre, apellido: nuevo.apellido, empresa: nuevo.empresa }, franja });
  } catch (err) {
    console.error(err); res.status(500).send("Error al registrar");
  }
});

app.post("/admin/download", async (req, res) => {
  try {
    const { password } = req.body;
    if (password !== ADMIN_PASSWORD) return res.status(401).send("Contraseña incorrecta");
    if (!fs.existsSync(TICKETS_XLSX)) await asegurarExcelActualizado();
    res.download(TICKETS_XLSX, "tickets_comedor.xlsx");
  } catch (err) {
    console.error(err); res.status(500).send("Error generating excel");
  }
});

app.get("/admin", (req, res) => res.sendFile(path.join(__dirname, "public", "admin.html")));
app.get("/ping", (req, res) => res.send("pong"));
app.listen(PORT, () => console.log(`Servidor corriendo en http://localhost:${PORT}`));
