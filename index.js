const express = require("express");
const jwt = require("jsonwebtoken");
const cors = require("cors");
const axios = require("axios");
const ExcelJS = require("exceljs");
const fs = require("fs");
const path = require("path");

const app = express();
app.use(express.json());
app.use(cors());
app.use("/files", express.static("files"));

const BASE_URL = "http://172.16.111.80:3001";
const PORT = 3001;
const SECRET = "mysecret";

/**
 * Buat session file dari template master.
 * Inject dropdown validasi ke cell H6.
 */
const createSessionFile = async (docId) => {
  const templatePath = "./files/template/master.xlsx";
  const sessionPath = `./files/session/session_${docId}.xlsx`;

  if (!fs.existsSync(templatePath)) {
    throw new Error(`Template tidak ditemukan: ${templatePath}`);
  }

  fs.copyFileSync(templatePath, sessionPath);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(sessionPath);

  const sheet = workbook.getWorksheet("Appendix 3 (Master)");
  if (!sheet)
    throw new Error('Sheet "Appendix 3 (Master)" tidak ditemukan di template');

  sheet.getCell("H6").dataValidation = {
    type: "list",
    allowBlank: true,
    formulae: ['"Machine Error,Overheat,Power Failure"'],
  };

  await workbook.xlsx.writeFile(sessionPath);
  console.log(`✅ Session file dibuat: ${sessionPath}`);
};

const readExcelData = async (filePath = "./files/template/master.xlsx") => {
  if (!fs.existsSync(filePath))
    throw new Error(`File tidak ditemukan: ${filePath}`);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const sheet = workbook.getWorksheet("Data");
  if (!sheet) throw new Error('Sheet "Data" tidak ditemukan');

  const data = [];
  sheet.eachRow((row, rowNumber) => {
    data.push({ row: rowNumber, values: row.values.slice(1) });
  });

  return data;
};

// ─── Lock Mechanism ──────────────────────────────────────────────────────────

const locks = new Set();

const acquireLock = (id) => {
  if (locks.has(id)) return false;
  locks.add(id);
  return true;
};

const releaseLock = (id) => locks.delete(id);

const sanitizeKey = (str) => str.replace(/[^a-zA-Z0-9-_]/g, "_").slice(0, 100);

// ─── Routes ──────────────────────────────────────────────────────────────────
app.get("/editor-config/:docId", async (req, res) => {
  const { docId } = req.params;

  const sessionPath = path.join(
    __dirname,
    "files",
    "session",
    `session_${docId}.xlsx`,
  );
  const keyFormatted = sanitizeKey(docId);

  try {
    // ✅ pastikan file ada dulu
    if (!fs.existsSync(sessionPath)) {
      await createSessionFile(docId);
    }

    // ✅ baru ambil stat
    const stat = fs.statSync(sessionPath);

    const config = {
      document: {
        fileType: "xlsx",
        key: `${keyFormatted}_${stat.mtimeMs}`,
        title: "Abnormal Report",
        url: `${BASE_URL}/files/session/session_${docId}.xlsx?v=${stat.mtimeMs}`,
      },
      documentType: "cell",
      editorConfig: {
        mode: "edit",
        customization: {
          forcesave: true,
        },
        callbackUrl: `${BASE_URL}/callback/${docId}`,
        coEditing: {
          mode: "fast",
          change: true,
        },
        user: { id: "1", name: "Budi" },
      },
    };

    const token = jwt.sign(config, SECRET);
    res.json({
      ...config,
      token,
    });
  } catch (err) {
    console.error("❌ editor-config error:", err.message);
    res.status(500).json({ error: err.message });
  }
});

app.post("/callback/:docId", async (req, res) => {
  const { docId } = req.params;
  const { status, url } = req.body;

  if (status !== 2 && status !== 6) {
    return res.json({ error: 0 });
  }

  if (!url) {
    console.error("❌ Callback tidak menyertakan URL file");
    return res.status(400).json({ error: 1 });
  }

  if (!acquireLock(docId)) {
    console.warn(`⚠️ Lock aktif untuk docId: ${docId}, skip.`);
    return res.json({ error: 0 });
  }

  const sessionPath = `./files/session/session_${docId}.xlsx`;
  const tempPath = `${sessionPath}.tmp`;

  try {
    const response = await axios({
      method: "GET",
      url,
      responseType: "stream",
    });

    await new Promise((resolve, reject) => {
      const writer = fs.createWriteStream(tempPath);
      response.data.pipe(writer);
      writer.on("finish", resolve);
      writer.on("error", reject);
    });

    const { size } = fs.statSync(tempPath);
    if (size < 1000)
      throw new Error(
        `File terlalu kecil (${size} bytes), kemungkinan corrupt`,
      );

    fs.renameSync(tempPath, sessionPath);
    console.log(`✅ Session ${docId} berhasil diperbarui (${size} bytes)`);

    try {
      const data = await readExcelData(sessionPath);
      const results = data.map((item) => item.values[1]?.result);

      console.log(results);
    } catch (readErr) {
      console.warn("⚠️ Gagal baca sheet Data:", readErr.message);
    }
  } catch (err) {
    console.error("❌ Callback error:", err.message);

    if (fs.existsSync(tempPath)) fs.unlinkSync(tempPath);

    return res.status(500).json({ error: 1 });
  } finally {
    releaseLock(docId);
  }

  res.json({ error: 0 });
});

app.listen(PORT, () => console.log(`⚡️ Server running at ${BASE_URL}`));
