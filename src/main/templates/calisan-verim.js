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
        const ws = wb.addWorksheet('Çalışan Verimlilik Takibi');

        ws.mergeCells('A1:K1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'İŞ GÜCÜ (ÇALIŞAN) AKTİVİTE VE VERİMLİLİK TAKİBİ';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Tarih', 'Çalışan Adı Soyadı', 'Departman', 'Vardiya', 'Brüt Süre (Saat)', 
            'Kayıp/Boş Zaman (Saat)', 'Standart Süre (Saat)', 'Net Çalışma Süresi (Saat)', 
            'İş Verimliliği %', 'Kullanım Oranı %', 'Kayıp Süre Oranı %'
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
            ['2026-06-01', 'Ahmet Yılmaz', 'Montaj', 'Vardiya-1', 8.0, 0.5, 7.0],
            ['2026-06-01', 'Mehmet Demir', 'Montaj', 'Vardiya-1', 8.0, 0.8, 6.8],
            ['2026-06-01', 'Canan Kaya', 'Paketleme', 'Vardiya-1', 8.0, 0.2, 7.5],
            ['2026-06-01', 'Elif Şahin', 'Kalite Kontrol', 'Vardiya-1', 8.0, 0.4, 7.2],
            ['2026-06-02', 'Ahmet Yılmaz', 'Montaj', 'Vardiya-2', 8.0, 0.3, 7.2],
            ['2026-06-02', 'Mehmet Demir', 'Montaj', 'Vardiya-2', 8.0, 1.2, 6.0],
            ['2026-06-02', 'Canan Kaya', 'Paketleme', 'Vardiya-2', 8.0, 0.5, 7.0],
            ['2026-06-02', 'Elif Şahin', 'Kalite Kontrol', 'Vardiya-2', 8.0, 0.2, 7.6]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6],
                { formula: `=E${rowNum}-F${rowNum}` },
                { formula: `=IF(H${rowNum}>0, G${rowNum}/H${rowNum}, 0)` },
                { formula: `=IF(E${rowNum}>0, H${rowNum}/E${rowNum}, 0)` },
                { formula: `=IF(E${rowNum}>0, F${rowNum}/E${rowNum}, 0)` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).alignment = { horizontal: 'center' };
            r.getCell(4).alignment = { horizontal: 'center' };
            r.getCell(9).numFmt = '0.0%';
            r.getCell(10).numFmt = '0.0%';
            r.getCell(11).numFmt = '0.0%';
        });

        const sumRowNum = 3 + data.length;
        ws.addRow([
            'Ortalama / Toplam', '', '', '',
            { formula: `=SUM(E3:E${sumRowNum-1})` },
            { formula: `=SUM(F3:F${sumRowNum-1})` },
            { formula: `=SUM(G3:G${sumRowNum-1})` },
            { formula: `=SUM(H3:H${sumRowNum-1})` },
            { formula: `=AVERAGE(I3:I${sumRowNum-1})` },
            { formula: `=AVERAGE(J3:J${sumRowNum-1})` },
            { formula: `=AVERAGE(K3:K${sumRowNum-1})` }
        ]);

        const sumRow = ws.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 9) cell.numFmt = '0.0%';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
