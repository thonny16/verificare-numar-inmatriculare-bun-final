import express from "express";
import puppeteer from "puppeteer";
import ExcelJS from "exceljs";
import cors from "cors";

const app = express();

// Middleware
app.use(cors());
app.use(express.json());
app.use(express.static("public")); // serve frontend din folderul public

// Parola site (schimbă dacă vrei)
const PASSWORD = "Antonio123";

// URL DRPCIV actualizat
const DRPCIV = "https://dgpci.mai.gov.ro/drpciv-forms/plate-number";

// Număr de worker paralel
const CONCURRENT = 10;

// Obiect progres
let progress = {
  total: 0,
  current: 0,
  results: []
};

// Autentificare simplă
app.use((req, res, next) => {
  if (req.path === "/login") return next();
  const auth = req.headers.authorization;
  if (auth !== PASSWORD) return res.status(401).send("Unauthorized");
  next();
});

// Endpoint login
app.post("/login", (req, res) => {
  const { password } = req.body;
  if (password === PASSWORD) res.json({ success: true });
  else res.json({ success: false });
});

// Generează lista de numere pentru un pattern: ex: CTxxxELN
function generate(pattern) {
  let list = [];
  for (let i = 1; i <= 999; i++) {
    list.push(pattern.replace("xxx", i.toString().padStart(3, "0")));
  }
  return list;
}

// Verifică un număr pe site
async function check(page, fullPlate) {
  await page.goto(DRPCIV, { waitUntil: "networkidle2" });
  await page.waitForSelector("input[type='text']"); // unicul input
  await page.type("input[type='text']", fullPlate);
  await page.click("button[type='submit']");
  await page.waitForTimeout(1500); // așteaptă rezultatul

  const text = await page.evaluate(() => document.body.innerText);
  return text.toLowerCase().includes("disponibil");
}

// Porneste verificarea
app.post("/start", async (req, res) => {
  const { pattern } = req.body;

  progress.results = [];
  progress.current = 0;
  const plates = generate(pattern);
  progress.total = plates.length;

  const browser = await puppeteer.launch({
    headless: true,
    args: ["--no-sandbox"]
  });

  const pages = await Promise.all(
    Array(CONCURRENT).fill().map(() => browser.newPage())
  );

  let index = 0;
  async function worker(page) {
    while (index < plates.length) {
      let i = index++;
      let plate = plates[i];
      let available = await check(page, plate);
      progress.results.push({ plate, available });
      progress.current++;
    }
  }

  await Promise.all(pages.map(p => worker(p)));
  await browser.close();

  res.json({ started: true });
});

// Endpoint progres
app.get("/progress", (req, res) => {
  res.json(progress);
});

// Export Excel
app.post("/export", async (req, res) => {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("plates");
  sheet.columns = [
    { header: "Plate", key: "plate" },
    { header: "Available", key: "available" }
  ];

  progress.results.forEach(r => sheet.addRow(r));

  res.setHeader(
    "Content-Type",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  );

  await workbook.xlsx.write(res);
  res.end();
});

// Start server
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Running on ${PORT}`));
