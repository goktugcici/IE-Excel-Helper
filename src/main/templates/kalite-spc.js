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
        const ws = wb.addWorksheet('Kalite Ölçümleri');

        ws.mergeCells('A1:K1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'İSTATİSTİKSEL SÜREÇ KONTROLÜ (SPC) - ÖLÇÜM VERİ FORMU';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Örnek No', 'Tarih / Saat', 'Ölçüm 1', 'Ölçüm 2', 'Ölçüm 3', 'Ölçüm 4', 'Ölçüm 5', 
            'X-Bar (Ortalama)', 'R (Genişlik)', 'Nominal Değer', 'Sapma'
        ];

        ws.addRow(headers);
        const headerRow = ws.getRow(2);
        headerRow.height = 25;
        headerRow.eachCell((cell) => {
            cell.fill = headerFill;
            cell.font = headerFont;
            cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        });

        const data = [
            [1, '2026-06-01 09:00', 10.02, 9.98, 10.01, 10.03, 9.99],
            [2, '2026-06-01 11:00', 10.04, 10.01, 9.97, 10.00, 10.02],
            [3, '2026-06-01 13:00', 9.98, 9.99, 10.02, 10.01, 9.97],
            [4, '2026-06-01 15:00', 10.01, 10.03, 10.05, 9.99, 10.02],
            [5, '2026-06-02 09:00', 9.99, 9.97, 10.00, 10.01, 10.03],
            [6, '2026-06-02 11:00', 10.02, 10.04, 9.98, 10.00, 10.01],
            [7, '2026-06-02 13:00', 10.05, 10.02, 10.01, 10.03, 9.99],
            [8, '2026-06-02 15:00', 9.97, 9.99, 9.96, 10.01, 10.00],
            [9, '2026-06-03 09:00', 10.01, 10.00, 10.02, 9.98, 10.03],
            [10, '2026-06-03 11:00', 10.03, 10.02, 10.04, 10.01, 9.99]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6],
                { formula: `=AVERAGE(C${rowNum}:G${rowNum})` },
                { formula: `=MAX(C${rowNum}:G${rowNum})-MIN(C${rowNum}:G${rowNum})` },
                10.00,
                { formula: `=H${rowNum}-J${rowNum}` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(2).alignment = { horizontal: 'center' };
            for (let c = 3; c <= 11; c++) {
                r.getCell(c).numFmt = '0.000';
            }
        });

        applySheetStyles(ws);
        autoFitWidths(ws);

        const ws2 = wb.addWorksheet('Kontrol Limitleri Hesaplama');
        ws2.views = [{ showGridLines: true }];

        ws2.mergeCells('A1:B1');
        const scCell = ws2.getCell('A1');
        scCell.value = 'SPC KONTROL LİMİTLERİ (n=5)';
        scCell.font = { name: 'Segoe UI', size: 12, bold: true, color: { argb: 'FF1F497D' } };
        scCell.alignment = { horizontal: 'center' };

        ws2.addRow(['Parametre', 'Değer']);
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; });

        ws2.addRow(['Genel Ortalama (X-Double-Bar)', { formula: `=AVERAGE('Kalite Ölçümleri'!H3:H12)` }]);
        ws2.addRow(['Ortalama Genişlik (R-Bar)', { formula: `=AVERAGE('Kalite Ölçümleri'!I3:I12)` }]);
        ws2.addRow(['A2 Çarpan Katsayısı', 0.577]);
        ws2.addRow(['D3 Çarpan Katsayısı', 0.000]);
        ws2.addRow(['D4 Çarpan Katsayısı', 2.114]);
        ws2.addRow(['', '']);
        ws2.addRow(['X-Bar Üst Kontrol Limiti (UCL)', { formula: `=B3+(B5*B4)` }]);
        ws2.addRow(['X-Bar Alt Kontrol Limiti (LCL)', { formula: `=B3-(B5*B4)` }]);
        ws2.addRow(['R-Grafiği Üst Kontrol Limiti (UCL_R)', { formula: `=B7*B4` }]);
        ws2.addRow(['R-Grafiği Alt Kontrol Limiti (LCL_R)', { formula: `=B6*B4` }]);

        for (let rn = 9; rn <= 12; rn++) {
            ws2.getRow(rn).getCell(1).font = { bold: true };
        }
        ws2.getColumn(1).width = 35;
        ws2.getColumn(2).width = 15;
        ws2.getColumn(2).numFmt = '0.000';

        ws2.eachRow((row, rn) => {
            if (rn > 1) {
                row.getCell(1).border = borderThin;
                row.getCell(2).border = borderThin;
            }
        });

        await wb.xlsx.writeFile(filePath);
    };
