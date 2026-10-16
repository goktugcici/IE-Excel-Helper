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
        const ws = wb.addWorksheet('Üretim ve OEE Günlüğü');

        ws.mergeCells('A1:M1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'ÜRETİM TAKİP VE TOPLAM EKİPMAN ETKİNLİĞİ (OEE) GÜNLÜĞÜ';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Tarih', 'Hat / Makine', 'Vardiya', 'Toplam Süre (dk)', 'Planlı Duruşlar (dk)', 
            'Plansız Duruşlar (dk)', 'Çevrim Süresi (sn/ad)', 'Toplam Üretim (ad)', 
            'Hatalı Ürün (ad)', 'Kullanılabilirlik %', 'Performans %', 'Kalite %', 'OEE %'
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
            ['2026-06-01', 'CNC-01', 'Vardiya-1', 480, 45, 20, 30, 800, 10],
            ['2026-06-01', 'CNC-02', 'Vardiya-1', 480, 45, 60, 45, 500, 15],
            ['2026-06-01', 'CNC-01', 'Vardiya-2', 480, 45, 10, 30, 840, 8],
            ['2026-06-02', 'CNC-01', 'Vardiya-1', 480, 45, 15, 30, 810, 12],
            ['2026-06-02', 'CNC-02', 'Vardiya-1', 480, 45, 30, 45, 520, 5],
            ['2026-06-02', 'CNC-01', 'Vardiya-2', 480, 45, 0, 30, 860, 4],
            ['2026-06-03', 'CNC-01', 'Vardiya-1', 480, 45, 40, 30, 750, 20],
            ['2026-06-03', 'CNC-02', 'Vardiya-1', 480, 45, 120, 45, 410, 8]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8],
                { formula: `=IF((D${rowNum}-E${rowNum})>0, (D${rowNum}-E${rowNum}-F${rowNum})/(D${rowNum}-E${rowNum}), 0)` },
                { formula: `=IF((D${rowNum}-E${rowNum}-F${rowNum})>0, (H${rowNum}*(G${rowNum}/60))/(D${rowNum}-E${rowNum}-F${rowNum}), 0)` },
                { formula: `=IF(H${rowNum}>0, (H${rowNum}-I${rowNum})/H${rowNum}, 0)` },
                { formula: `=J${rowNum}*K${rowNum}*L${rowNum}` }
            ]);
            
            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(2).alignment = { horizontal: 'center' };
            r.getCell(3).alignment = { horizontal: 'center' };
            r.getCell(10).numFmt = '0.0%';
            r.getCell(11).numFmt = '0.0%';
            r.getCell(12).numFmt = '0.0%';
            r.getCell(13).numFmt = '0.0%';
        });

        const sumRowNum = 3 + data.length;
        ws.addRow([
            'Ortalama / Toplam', '', '', 
            { formula: `=SUM(D3:D${sumRowNum-1})` },
            { formula: `=SUM(E3:E${sumRowNum-1})` },
            { formula: `=SUM(F3:F${sumRowNum-1})` },
            { formula: `=AVERAGE(G3:G${sumRowNum-1})` },
            { formula: `=SUM(H3:H${sumRowNum-1})` },
            { formula: `=SUM(I3:I${sumRowNum-1})` },
            { formula: `=AVERAGE(J3:J${sumRowNum-1})` },
            { formula: `=AVERAGE(K3:K${sumRowNum-1})` },
            { formula: `=AVERAGE(L3:L${sumRowNum-1})` },
            { formula: `=AVERAGE(M3:M${sumRowNum-1})` }
        ]);

        const sumRow = ws.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 10) cell.numFmt = '0.0%';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
