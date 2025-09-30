// server.js
const express = require("express");
const xlsx = require("xlsx");
const path = require("path");
const fs = require("fs");
const SFTPClient = require("ssh2-sftp-client");
const cors = require("cors");

const app = express();
app.use(cors());
const PORT = 5000;

// Konfigurasi SFTP
const sftpConfig = {
  host: "your-server.com",
  port: 22,
  username: "your-username",
  password: "your-password",
};

const remoteDir = "/data/";
const localTempDir = path.join(__dirname, "temp");
if (!fs.existsSync(localTempDir)) fs.mkdirSync(localTempDir);

// 📌 Ambil daftar file Excel
app.get("/api/files", async (req, res) => {
  const sftp = new SFTPClient();
  try {
    await sftp.connect(sftpConfig);
    const fileList = await sftp.list(remoteDir);
    await sftp.end();

    const excelFiles = fileList
      .filter((f) => f.name.endsWith(".xlsx"))
      .map((f) => f.name);

    res.json(excelFiles);
  } catch (err) {
    console.error("Error:", err);
    res.status(500).json({ error: "Gagal ambil daftar file" });
  }
});

// 📌 Ambil daftar sheet dari file
app.get("/api/sheets/:filename", async (req, res) => {
  const sftp = new SFTPClient();
  const filename = req.params.filename;
  const remotePath = path.join(remoteDir, filename);
  const localPath = path.join(localTempDir, filename);

  try {
    await sftp.connect(sftpConfig);
    await sftp.fastGet(remotePath, localPath);
    await sftp.end();

    const workbook = xlsx.readFile(localPath);
    const sheetNames = workbook.SheetNames;

    res.json(sheetNames);
  } catch (err) {
    console.error("Error:", err);
    res.status(500).json({ error: "Gagal ambil daftar sheet" });
  } finally {
    if (fs.existsSync(localPath)) fs.unlinkSync(localPath);
  }
});

// 📌 Ambil data dari sheet tertentu
app.get("/api/data/:filename/:sheet", async (req, res) => {
  const sftp = new SFTPClient();
  const { filename, sheet } = req.params;
  const remotePath = path.join(remoteDir, filename);
  const localPath = path.join(localTempDir, filename);

  try {
    await sftp.connect(sftpConfig);
    await sftp.fastGet(remotePath, localPath);
    await sftp.end();

    const workbook = xlsx.readFile(localPath);
    const sheetData = xlsx.utils.sheet_to_json(workbook.Sheets[sheet]);

    const hasil = sheetData.map((row) => {
      const samples = Object.values(row).slice(2).map(Number); // anggap data setelah kolom 2 = angka

      return {
        nama_das: row.nama_das || row.wilayah,
        luas_das: row.luas_das || null,
        hari1: samples.slice(0, 4).reduce((a, b) => a + b, 0),
        hari2: samples.slice(4, 12).reduce((a, b) => a + b, 0),
        hari3: samples.slice(12, 20).reduce((a, b) => a + b, 0),
        hari4: samples.slice(20, 28).reduce((a, b) => a + b, 0),
        hari5: samples.slice(28, 36).reduce((a, b) => a + b, 0),
        hari6: samples.slice(36, 44).reduce((a, b) => a + b, 0),
        hari7: samples.slice(44, 48).reduce((a, b) => a + b, 0),
      };
    });

    res.json(hasil);
  } catch (err) {
    console.error("Error:", err);
    res.status(500).json({ error: "Gagal ambil data sheet" });
  } finally {
    if (fs.existsSync(localPath)) fs.unlinkSync(localPath);
  }
});

app.listen(PORT, () => {
  console.log(`✅ Server jalan di http://localhost:${PORT}`);
});
