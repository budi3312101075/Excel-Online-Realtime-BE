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

const BASE_URL = process.env.BASE_URL || "http://172.16.111.80:3001";
const PORT = process.env.PORT || 3001;
const SECRET = "mysecret";
// ─── Helpers ────────────────────────────────────────────────────────────────

/**
 * Pastikan direktori ada, buat jika belum.
 */
const ensureDirs = () => {
  ["./files/session", "./files/output"].forEach((dir) => {
    if (!fs.existsSync(dir)) fs.mkdirSync(dir, { recursive: true });
  });
};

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

/**
 * Baca data dari sheet "Data" pada file master.
 * Mengembalikan array of row values (skip header jika perlu).
 */
const readExcelData = async (filePath = "./files/template/master.xlsx") => {
  if (!fs.existsSync(filePath))
    throw new Error(`File tidak ditemukan: ${filePath}`);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);

  const sheet = workbook.getWorksheet("Data");
  if (!sheet) throw new Error('Sheet "Data" tidak ditemukan');

  const data = [];
  sheet.eachRow((row, rowNumber) => {
    // row.values[0] selalu null (ExcelJS 1-indexed), slice dari index 1
    data.push({ row: rowNumber, values: row.values.slice(1) });
  });

  return data;
};

/**
 * Export session file ke output final.
 * Mengembalikan path file output.
 */
const exportFinal = async (docId) => {
  const sessionPath = `./files/session/session_${docId}.xlsx`;
  const finalPath = `./files/output/final_${docId}.xlsx`;

  if (!fs.existsSync(sessionPath)) {
    throw new Error(`Session file tidak ditemukan: ${sessionPath}`);
  }

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(sessionPath);

  // ExcelJS tidak support ws.model langsung — lewati conditional formatting
  // dengan cara yang aman: tulis ulang apa adanya
  await workbook.xlsx.writeFile(finalPath);

  console.log(`✅ Final export: ${finalPath}`);
  return finalPath;
};

// ─── Lock Mechanism ──────────────────────────────────────────────────────────

const locks = new Set();

const acquireLock = (id) => {
  if (locks.has(id)) return false;
  locks.add(id);
  return true;
};

const releaseLock = (id) => locks.delete(id);

// ─── Routes ──────────────────────────────────────────────────────────────────

/**
 * GET /editor-config/:docId
 * Buat session jika belum ada, kembalikan config untuk ONLYOFFICE editor.
 */
app.get("/editor-config/:docId", async (req, res) => {
  const { docId } = req.params;
  const sessionPath = `./files/session/session_${docId}.xlsx`;

  try {
    // Buat session file jika belum ada
    if (!fs.existsSync(sessionPath)) {
      await createSessionFile(docId);
    }

    const config = {
      document: {
        fileType: "xlsx",
        // Key harus unik per sesi edit — gunakan kombinasi docId + timestamp
        key: `${docId}-${Date.now()}`,
        title: "Abnormal Report",
        url: `${BASE_URL}/files/session/session_${docId}.xlsx`,
      },
      documentType: "cell",
      editorConfig: {
        mode: "edit",
        callbackUrl: `${BASE_URL}/callback/${docId}`,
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

/**
 * POST /callback/:docId
 * Callback dari ONLYOFFICE setelah dokumen disimpan.
 * Status 2 = dokumen siap diunduh.
 */
app.post("/callback/:docId", async (req, res) => {
  const { docId } = req.params;
  const { status, url } = req.body;

  // ONLYOFFICE hanya kirim file baru saat status = 2 (MustSave) atau 6 (Corrupted)
  // Status lain (1 = editing, 4 = closed without changes, dll) tidak perlu diproses
  if (status !== 2 && status !== 6) {
    return res.json({ error: 0 });
  }

  if (!url) {
    console.error("❌ Callback tidak menyertakan URL file");
    return res.status(400).json({ error: 1 });
  }

  // Cegah race condition jika callback diterima lebih dari sekali
  if (!acquireLock(docId)) {
    console.warn(`⚠️ Lock aktif untuk docId: ${docId}, skip.`);
    return res.json({ error: 0 });
  }

  const sessionPath = `./files/session/session_${docId}.xlsx`;
  const tempPath = `${sessionPath}.tmp`;

  try {
    // Unduh file dari ONLYOFFICE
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

    // Validasi ukuran file — tolak jika mencurigakan
    const { size } = fs.statSync(tempPath);
    if (size < 1000)
      throw new Error(
        `File terlalu kecil (${size} bytes), kemungkinan corrupt`,
      );

    // Atomic replace: rename lebih aman dari copy
    fs.renameSync(tempPath, sessionPath);
    console.log(`✅ Session ${docId} berhasil diperbarui (${size} bytes)`);
  } catch (err) {
    console.error("❌ Callback error:", err.message);

    // Bersihkan temp file jika ada
    if (fs.existsSync(tempPath)) fs.unlinkSync(tempPath);

    return res.status(500).json({ error: 1 });
  } finally {
    releaseLock(docId);
  }

  res.json({ error: 0 });
});

/**
 * POST /export/:docId
 * Export session ke file final yang bisa diunduh.
 */
app.post("/export/:docId", async (req, res) => {
  const { docId } = req.params;

  try {
    const finalPath = await exportFinal(docId);
    const fileName = path.basename(finalPath);
    res.download(finalPath, fileName);
  } catch (err) {
    console.error("❌ Export error:", err.message);
    res.status(500).json({ error: err.message });
  }
});

/**
 * GET /data
 * Baca data dari sheet Data (opsional, untuk keperluan debug/preview).
 */
app.get("/data", async (req, res) => {
  try {
    const data = await readExcelData();
    res.json({ data });
  } catch (err) {
    console.error("❌ Read data error:", err.message);
    res.status(500).json({ error: err.message });
  }
});

// ─── Start ───────────────────────────────────────────────────────────────────

ensureDirs();
app.listen(PORT, () => console.log(`⚡️ Server running at ${BASE_URL}`));
