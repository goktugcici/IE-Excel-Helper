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
        const ws = wb.addWorksheet('ABC Envanter Analizi');

        ws.mergeCells('A1:I1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'DEPO STOK ANALİZİ VE ABC ENVANTER SINIFLANDIRMA SİHİRBAZI';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF404040' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Malzeme Kodu', 'Malzeme Tanımı', 'Birim Fiyat (TL)', 'Yıllık Tüketim (Adet)', 
            'Yıllık Toplam Hacim (TL)', 'Kümülatif Toplam (TL)', 'Kümülatif %', 'Sınıflandırma (ABC)', 'Güvenli Stok (Adet)'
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
            ['RM-201', 'Bakır Bobin Kablo L-3', 1200.00, 800],
            ['RM-202', 'Elektronik Anakart A-2', 450.00, 1500],
            ['RM-203', 'Alüminyum Kasa Levha', 180.00, 2000],
            ['RM-204', 'DC Motor 24V', 350.00, 400],
            ['RM-205', 'Lityum Pil Hücresi', 85.00, 1200],
            ['RM-206', 'Güç Kaynağı Ünitesi', 150.00, 500],
            ['RM-207', 'Montaj Vidaları M4', 0.25, 80000],
            ['RM-208', 'Klemens & Bağlantı Seti', 4.50, 4000],
            ['RM-209', 'Lojistik Paketleme Kartonu', 12.00, 1200],
            ['RM-210', 'Endüstriyel Etiket & Barkod', 0.15, 30000]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            const cumFormula = i === 0 ? `=E3` : `=F${rowNum-1}+E${rowNum}`;
            ws.addRow([
                row[0], row[1], row[2], row[3],
                { formula: `=C${rowNum}*D${rowNum}` },
                { formula: cumFormula },
                { formula: `=IF($F$13>0, F${rowNum}/$F$13, 0)` },
                { formula: `=IF(G${rowNum}<=0.8, "A Sınıfı (Yüksek)", IF(G${rowNum}<=0.95, "B Sınıfı (Orta)", "C Sınıfı (Düşük)"))` },
                { formula: `=IF(H${rowNum}="A Sınıfı (Yüksek)", ROUND(D${rowNum}*0.05,0), ROUND(D${rowNum}*0.12,0))` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).numFmt = '#,##0.00 TL';
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '#,##0.00 TL';
            r.getCell(6).numFmt = '#,##0.00 TL';
            r.getCell(7).numFmt = '0.0%';
            r.getCell(8).alignment = { horizontal: 'center' };
            r.getCell(8).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(9).numFmt = '#,##0';
        });

        const sumRowNum = 13;
        ws.addRow([
            'Genel Toplam', '', '', '',
            { formula: `=SUM(E3:E12)` },
            { formula: `=E12+F12` },
            '100%', '', ''
        ]);

        const sumRow = ws.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx === 5 || colIdx === 6) cell.numFmt = '#,##0.00 TL';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
