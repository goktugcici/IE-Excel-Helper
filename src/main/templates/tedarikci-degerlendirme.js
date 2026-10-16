const {
    ExcelJS,
    headerFill,
    headerFont,
    headerFillDark,
    headerFillTeal,
    summaryFill,
    summaryFont,
    defaultFont,
    borderThin,
    doubleBottomBorder,
    applySheetStyles,
    autoFitWidths
} = require('./base');

module.exports = async (filePath) => {
        const wb = new ExcelJS.Workbook();
        const ws = wb.addWorksheet('Tedarikçi Performansı');

        ws.mergeCells('A1:J1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'TEDARİKÇİ KALİTE VE TESLİMAT PERFORMANS DEĞERLENDİRME MATRİSİ';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF404040' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Tedarikçi Adı', 'Sipariş No', 'Sipariş Tarihi', 'Termin Tarihi', 'Gerçek Teslimat', 
            'Sipariş Adeti', 'Kabul Edilen', 'Hata Oranı %', 'Teslimat Durumu', 'Ağırlıklı Skor (100)'
        ];

        ws.addRow(headers);
        const headerRow = ws.getRow(2);
        headerRow.height = 25;
        headerRow.eachCell((cell) => {
            cell.fill = headerFillDark;
            cell.font = headerFont;
            cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        });

        const data = [
            ['Uzman Metal A.Ş.', 'PO-5001', '2026-05-01', '2026-05-10', '2026-05-09', 5000, 4950],
            ['Beta Plastik Ltd.', 'PO-5002', '2026-05-02', '2026-05-12', '2026-05-15', 2000, 1980],
            ['Krom Vida Sanayi', 'PO-5003', '2026-05-05', '2026-05-15', '2026-05-14', 10000, 10000],
            ['Uzman Metal A.Ş.', 'PO-5004', '2026-05-08', '2026-05-18', '2026-05-18', 4000, 3900],
            ['Sigma Kimya', 'PO-5005', '2026-05-10', '2026-05-20', '2026-05-19', 1500, 1500]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6],
                { formula: `=IF(F${rowNum}>0, (F${rowNum}-G${rowNum})/F${rowNum}, 0)` },
                { formula: `=IF(E${rowNum}<=D${rowNum}, "ZAMANINDA", "GECİKMELİ")` },
                { formula: `=IF(F${rowNum}>0, ((G${rowNum}/F${rowNum})*50), 0) + IF(E${rowNum}<=D${rowNum}, 50, 20)` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'left' };
            r.getCell(2).alignment = { horizontal: 'center' };
            r.getCell(3).alignment = { horizontal: 'center' };
            r.getCell(4).alignment = { horizontal: 'center' };
            r.getCell(5).alignment = { horizontal: 'center' };
            r.getCell(8).numFmt = '0.0%';
            r.getCell(9).alignment = { horizontal: 'center' };
            r.getCell(9).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(10).numFmt = '0.0';
            r.getCell(10).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
