const express = require('express');
const ExcelJS = require('exceljs');
const cors = require('cors');
const fs = require('fs');

const app = express();
app.use(express.json());
app.use(cors());

const EXCEL_FILE = 'log_http_polling.xlsx';
const MAX_SAMPLES = 300; // Target maksimal data
let totalSampelMasuk = 0;

let workbook;
let worksheet;

// --- INISIALISASI EXCEL ---
async function initExcel() {
    workbook = new ExcelJS.Workbook();
    if (fs.existsSync(EXCEL_FILE)) {
        await workbook.xlsx.readFile(EXCEL_FILE);
        worksheet = workbook.getWorksheet('HTTP Polling Log');
        totalSampelMasuk = Math.max(0, worksheet.rowCount - 1);
    } else {
        worksheet = workbook.addWorksheet('HTTP Polling Log');
        worksheet.columns = [
            { header: 'Waktu Server', key: 'waktu_server', width: 25 },
            { header: 'Protokol', key: 'protokol', width: 15 },
            { header: 'Suhu (°C)', key: 'suhu', width: 15 },
            { header: 'Client Start Time (t_start)', key: 't_start', width: 25 },
            { header: 'Server End Time (t_end)', key: 't_end', width: 25 },
            { header: 'Latensi (ms)', key: 'latensi', width: 15 }
        ];
        await workbook.xlsx.writeFile(EXCEL_FILE);
    }
    console.log(`📊 File Excel siap. Progress saat ini: ${totalSampelMasuk}/${MAX_SAMPLES} sampel.`);
}
initExcel();

// --- ENDPOINT PENERIMA DATA ---
app.post('/api/polling', async (req, res) => {
    // Kunci pintu jika sudah 300 data
    if (totalSampelMasuk >= MAX_SAMPLES) {
        return res.status(423).json({ status: 'locked', message: 'Eksperimen selesai.' });
    }

    const { suhu, t_start } = req.body;
    if (!suhu || !t_start) return res.status(400).json({ error: 'Payload tidak lengkap' });

    const t_end = Date.now();
    // OTOMATIS MENGUBAH ANGKA NEGATIF JADI POSITIF MUTLAK (ABS)
    const latensi = Math.abs(t_end - parseInt(t_start)); 
    const waktuServer = new Date().toLocaleString('id-ID');

    try {
        worksheet.addRow({
            waktu_server: waktuServer,
            protokol: 'HTTP Polling',
            suhu: suhu,
            t_start: t_start,
            t_end: t_end,
            latensi: latensi
        });
        await workbook.xlsx.writeFile(EXCEL_FILE);

        totalSampelMasuk++;
        console.log(`[HTTP Polling] Sampel ke-${totalSampelMasuk}/${MAX_SAMPLES} Masuk! Latensi: ${latensi} ms.`);

        // MATIKAN SERVER OTOMATIS JIKA SUDAH 300
        if (totalSampelMasuk >= MAX_SAMPLES) {
            console.log('\n🟩 300 Data Terpenuhi! Mengamankan file Excel...');
            console.log('🛑 Mematikan server dengan aman dalam 2 detik...\n');
            res.status(200).json({ status: 'finished' });
            
            // Memberi waktu agar file tersimpan sempurna sebelum mati
            setTimeout(() => {
                process.exit(0);
            }, 2000); 
            return;
        }

        res.status(200).json({ status: 'success', latensi });
    } catch (error) {
        console.error('Error saat menulis Excel:', error.message);
        res.status(500).json({ error: 'Gagal menulis log' });
    }
});

app.listen(3000, () => {
    console.log('🚀 Server Backend Pengujian berjalan di port 3000');
});