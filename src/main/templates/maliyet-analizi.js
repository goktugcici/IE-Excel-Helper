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
        const ws = wb.addWorksheet('Ürün Maliyetlendirme');

        ws.mergeCells('A1:I1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'MAMUL BİRİM MALİYET ANALİZİ VE FİYATLANDIRMA MODELİ';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF366092' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Ürün Kodu', 'Ürün Tanımı', 'Malzeme Maliyeti (BOM - TL)', 'Direkt İşçilik Maliyeti (TL)', 
            'Genel Üretim Gider Oranı % (MOH)', 'Hesaplanan Genel Gider (TL)', 'Fabrika Maliyeti (TL)', 'Hedef Kâr Marjı %', 'Tavsiye Edilen Satış Fiyatı (TL)'
        ];

        ws.addRow(headers);
        const headerRow = ws.getRow(2);
        headerRow.height = 25;
        headerRow.eachCell((cell) => {
            cell.fill = headerFillTeal;
            cell.font = headerFont;
            cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        });

        const data = [
            ['P-101', 'Metal Şasi T-1', 450.00, 80.00, 0.45, 0.15],
            ['P-102', 'Akıllı Sensör S-5', 280.00, 50.00, 0.35, 0.25],
            ['P-103', 'Rulman Yatak Ünitesi', 190.00, 35.00, 0.40, 0.20],
            ['P-104', 'Kablo Konnektör Seti', 85.00, 15.00, 0.30, 0.15],
            ['P-105', 'Komple Montaj Kiti-M', 750.00, 150.00, 0.50, 0.18]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4],
                { formula: `=D${rowNum}*E${rowNum}` },
                { formula: `=C${rowNum}+D${rowNum}+F${rowNum}` },
                row[5],
                { formula: `=IF(H${rowNum}<1, G${rowNum}/(1-H${rowNum}), 0)` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).numFmt = '#,##0.00 TL';
            r.getCell(4).numFmt = '#,##0.00 TL';
            r.getCell(5).numFmt = '0.0%';
            r.getCell(6).numFmt = '#,##0.00 TL';
            r.getCell(7).numFmt = '#,##0.00 TL';
            r.getCell(8).numFmt = '0.0%';
            r.getCell(9).numFmt = '#,##0.00 TL';
            r.getCell(9).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
