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
        const ws = wb.addWorksheet('Montaj Hattı Dengeleme');

        ws.mergeCells('A1:I1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'MONTAJ HATTI DENGELEME VE TAKT ZAMANI ANALİZ SİHİRBAZI';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF366092' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'İstasyon No', 'İstasyon Tanımı / Görev', 'İstasyon Süresi (sn)', 'Takt Zamanı (sn)', 
            'Boş Zaman (sn)', 'Vardiya Süresi (dk)', 'Planlı Duruşlar (dk)', 'Müşteri Talebi (Adet/Vardiya)', 'İstasyon Denge Durumu'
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
            ['İstasyon-1', 'Gövde Birleştirme', 42, 480, 45, 500],
            ['İstasyon-2', 'Elektronik Kablaj', 38, 480, 45, 500],
            ['İstasyon-3', 'Kart Entegrasyonu', 49, 480, 45, 500],
            ['İstasyon-4', 'Mekanik Montaj', 35, 480, 45, 500],
            ['İstasyon-5', 'Dış Kapak Kapama', 28, 480, 45, 500],
            ['İstasyon-6', 'Fonksiyonel Test', 47, 480, 45, 500]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2],
                { formula: `=IF(H${rowNum}>0, ((F${rowNum}-G${rowNum})*60)/H${rowNum}, 0)` },
                { formula: `=D${rowNum}-C${rowNum}` },
                row[3], row[4], row[5],
                { formula: `=IF(C${rowNum}>D${rowNum}, "DARBOĞAZ (TAKT SÜRESİ AŞILDI)", "KAPASİTE UYGUN")` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0.0';
            r.getCell(5).numFmt = '#,##0.0';
            r.getCell(6).numFmt = '#,##0';
            r.getCell(7).numFmt = '#,##0';
            r.getCell(8).numFmt = '#,##0';
            r.getCell(9).alignment = { horizontal: 'center' };
            r.getCell(9).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
