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
        const ws = wb.addWorksheet('Bakım Planı ve MTTR-MTBF');

        ws.mergeCells('A1:I1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'PLANLI BAKIM TAKVİMİ VE BAKIM KPI (MTBF & MTTR) RAPORU';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF366092' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Ekipman No', 'Ekipman Adı', 'Son Bakım Tarihi', 'Periyot (Gün)', 
            'Gelecek Bakım Tarihi', 'Toplam Çalışma (Saat)', 'Arıza Sayısı', 'Toplam Duruş (Saat)', 'MTTR (Saat)'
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
            ['EQ-101', 'CNC Freze Tezgahı', '2026-05-10', 30, 720, 3, 12],
            ['EQ-102', 'Lazer Kesici L-1', '2026-05-15', 60, 720, 2, 8],
            ['EQ-103', 'Hidrolik Pres H-2', '2026-04-20', 90, 720, 4, 18],
            ['EQ-104', 'Konveyör Bandı K-1', '2026-05-25', 15, 720, 1, 3],
            ['EQ-105', 'Endüstriyel Robot E-5', '2026-05-01', 45, 720, 5, 24]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], 
                new Date(row[2]), 
                row[3],
                { formula: `=C${rowNum}+D${rowNum}` },
                row[4], row[5], row[6],
                { formula: `=IF(G${rowNum}>0, H${rowNum}/G${rowNum}, 0)` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).numFmt = 'yyyy-mm-dd';
            r.getCell(5).numFmt = 'yyyy-mm-dd';
            r.getCell(6).numFmt = '#,##0';
            r.getCell(7).numFmt = '#,##0';
            r.getCell(8).numFmt = '#,##0.0';
            r.getCell(9).numFmt = '#,##0.0';
        });

        ws.addRow([]);
        ws.addRow([]);

        const m = 3 + data.length + 2;
        ws.mergeCells(`A${m}:C${m}`);
        const summaryHeader = ws.getCell(`A${m}`);
        summaryHeader.value = 'ARIZALAR ARASI ORTALAMA SÜRE (MTBF) HESAPLAMA';
        summaryHeader.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        summaryHeader.fill = headerFillTeal;
        summaryHeader.alignment = { horizontal: 'center' };

        ws.addRow(['Ekipman Adı', 'Arızasız Toplam Süre (Saat)', 'Hesaplanan MTBF (Saat)']);
        ws.getRow(m+1).eachCell(cell => { cell.fill = summaryFill; cell.font = summaryFont; });

        data.forEach((row, idx) => {
            const rowNum = 3 + idx;
            const targetRowNum = m + 2 + idx;
            ws.addRow([
                row[1],
                { formula: `=F${rowNum}-H${rowNum}` },
                { formula: `=IF(G${rowNum}>0, (F${rowNum}-H${rowNum})/G${rowNum}, F${rowNum})` }
            ]);
            ws.getRow(targetRowNum).getCell(2).numFmt = '#,##0.0';
            ws.getRow(targetRowNum).getCell(3).numFmt = '#,##0.0';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
