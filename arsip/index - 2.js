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

const SECRET = "mysecret";

const injectDropdown = async () => {
  const workbook = new ExcelJS.Workbook();
  const filePath = "./files/Master Form Abnormal Report.xlsx";
  const tempPath = "./files/temp.xlsx";

  const sheet = workbook.getWorksheet("Appendix 3 (Master)");
  if (!sheet) {
    console.log("❌ Sheet tidak ditemukan");
    return;
  }

  const problems = ["Machine Error", "Overheat", "Power Failure"];

  sheet.getCell("H6").dataValidation = {
    type: "list",
    allowBlank: true,
    formulae: [`"${problems.join(",")}"`],
  };

  await workbook.xlsx.writeFile(tempPath);

  const fs = require("fs");
  fs.renameSync(tempPath, filePath);
};

const readExcelData = async () => {
  const workbook = new ExcelJS.Workbook();

  await workbook.xlsx.readFile(`./files/Master Form Abnormal Report.xlsx`);

  const sheet = workbook.getWorksheet("Data");

  if (!sheet) {
    console.log("❌ Sheet Data tidak ditemukan");
    return;
  }

  const data = [];

  sheet.eachRow((row) => {
    data.push(row.values);
  });

  console.log("📊 Data Excel:", data);
};

app.get("/editor-config", async (req, res) => {
  await injectDropdown();

  const config = {
    document: {
      fileType: "xlsx",
      key: "file-" + Date.now(),
      title: "Master Form Abnormal Report.xlsx",
      url: "http://172.16.111.80:3001/files/Master Form Abnormal Report.xlsx",
    },
    documentType: "cell",
    editorConfig: {
      mode: "edit",
      callbackUrl: "http://172.16.111.80:3001/callback",
      customization: {
        autosave: true,
        forcesave: true,
      },
      user: {
        id: "1",
        name: "Budi",
      },
    },
  };

  //   return JSON
  const token = jwt.sign(config, SECRET);
  res.json({
    ...config,
    token,
  });
});

app.post("/callback", async (req, res) => {
  const data = req.body;

  if (data.status === 2 || data.status === 6) {
    try {
      console.log("📥 Download dari ONLYOFFICE...");

      const response = await axios({
        method: "GET",
        url: data.url,
        responseType: "stream",
      });

      const writer = fs.createWriteStream(
        `./files/Master Form Abnormal Report.xlsx`,
      );

      // tunggu selesai write
      await new Promise((resolve, reject) => {
        response.data.pipe(writer);
        writer.on("finish", resolve);
        writer.on("error", reject);
      });

      console.log("✅ File berhasil disimpan");

      // 🔥 baca pakai ExcelJS
      await readExcelData();
    } catch (err) {
      console.error("❌ Error callback:", err);
    }
  }

  res.json({ error: 0 });
});

app.listen(3001, () =>
  console.log(`⚡️Server is running at http://localhost:3001`),
);
