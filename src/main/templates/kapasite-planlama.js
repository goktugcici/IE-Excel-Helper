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
        const ws = wb.addWorksheet('Makine Kapasite Yükleme');

        ws.mergeCells('A1:I1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'MAKİNE KAPASİTE VE KAYNAK YÜKLEME PLANLAMA MATRİSİ';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF366092' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Makine / İstasyon', 'Kullanılabilir Kapasite (Saat)', 'Ürün Kodu', 'Üretim Talebi (Adet)', 
            'Birim İşlem Süresi (Saat/Ad)', 'Gerekli Kapasite (Saat)', 'Kapasite Yükleme Oranı %', 'Kalan Kapasite (Saat)', 'Kapasite Durumu'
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
            ['CNC Torna - 01', 120, 'P-101', 800, 0.12],
            ['CNC Torna - 02', 120, 'P-102', 1200, 0.08],
            ['Lazer Kesim - L1', 160, 'P-103', 500, 0.35],
            ['Abkant Pres - A1', 80, 'P-104', 400, 0.15],
            ['Manuel Montaj - M1', 240, 'P-105', 1500, 0.14],
            ['Boya Ünitesi - B1', 160, 'P-106', 900, 0.16]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4],
                { formula: `=D${rowNum}*E${rowNum}` },
                { formula: `=IF(B${rowNum}>0, F${rowNum}/B${rowNum}, 0)` },
                { formula: `=B${rowNum}-F${rowNum}` },
                { formula: `=IF(G${rowNum}>1, "AŞIRI YÜKLENME (DARBOĞAZ)", IF(G${rowNum}>0.85, "KRİTİK YÜKLEME", "KAPASİTE UYGUN"))` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(2).numFmt = '#,##0.0';
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '0.000';
            r.getCell(6).numFmt = '#,##0.0';
            r.getCell(7).numFmt = '0.0%';
            r.getCell(8).numFmt = '#,##0.0';
            r.getCell(9).alignment = { horizontal: 'center' };
            r.getCell(9).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
