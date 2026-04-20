const express = require("express");
const jwt = require("jsonwebtoken");
const cors = require("cors");
const axios = require("axios");
const XLSX = require("xlsx");

const app = express();
app.use(express.json());
app.use(cors());

app.use("/files", express.static("files"));
const SECRET = "mysecret";

app.get("/editor-config", (req, res) => {
  const config = {
    document: {
      fileType: "xlsx",
      key: "file-" + Date.now(),
      title: "sample.xlsx",
      url: "http://172.16.111.80:3001/files/sample.xlsx",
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

  // return JSON
  const token = jwt.sign(config, SECRET);
  res.json({
    ...config,
    token,
  });
});

app.post("/callback", async (req, res) => {
  const data = req.body;

  if (data.status === 2 || data.status === 6) {
    const fileUrl = data.url;
    const fs = require("fs");
    const path = require("path");
    const axios = require("axios");

    const filePath = path.join(__dirname, "files", "sample.xlsx");

    const response = await axios({
      method: "GET",
      url: fileUrl,
      responseType: "stream",
    });

    const writer = fs.createWriteStream(filePath);
    response.data.pipe(writer);

    writer.on("finish", () => {
      console.log("✅ File berhasil disimpan");

      const workbook = XLSX.readFile(filePath);
      const sheetName = "Data";
      const sheet = workbook.Sheets[sheetName];

      const dataExcel = XLSX.utils.sheet_to_json(sheet, {
        header: 1,
      });

      console.log("📊 Data Excel:", dataExcel);
    });

    writer.on("error", (err) => {
      console.error("❌ Error save:", err);
    });
  }

  res.json({ error: 0 });
});

app.listen(3001, () =>
  console.log(`⚡️Server is running at http://localhost:3001`),
);
