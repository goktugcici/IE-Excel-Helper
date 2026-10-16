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
        const ws = wb.addWorksheet('Johnson Sıralama');
        
        ws.mergeCells('A1:I1');
        const tCell = ws.getCell('A1');
        tCell.value = 'JOHNSON ALGORİTMASI 2 MAKİNELİ İŞ SIRALAMA VE AKIŞ ÇİZELGESİ';
        tCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        tCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'İş Kodu / No', 'Makine 1 Süre (saat)', 'Makine 2 Süre (saat)', 'Optimum Sıralama No', 
            'Makine 1 Başlangıç', 'Makine 1 Bitiş', 'Makine 2 Başlangıç', 'Makine 2 Bitiş', 'Makine 2 Bekleme (Idle)'
        ];
        ws.addRow(headers);
        ws.getRow(2).height = 25;
        ws.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['İş E (En kısa M1)', 2.0, 5.0, 1],
            ['İş B', 4.0, 7.0, 2],
            ['İş C', 6.0, 4.0, 3],
            ['İş D', 8.0, 3.0, 4],
            ['İş A (En kısa M2)', 3.0, 1.5, 5]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            const m1Start = i === 0 ? 0 : { formula: `=F${rowNum-1}` };
            const m2Start = i === 0 ? { formula: `=F3` } : { formula: `=MAX(F${rowNum}, H${rowNum-1})` };
            const idle = i === 0 ? { formula: `=G3` } : { formula: `=G${rowNum}-H${rowNum-1}` };

            ws.addRow([
                row[0], row[1], row[2], row[3],
                m1Start,
                { formula: `=E${rowNum}+B${rowNum}` },
                m2Start,
                { formula: `=G${rowNum}+C${rowNum}` },
                idle
            ]);

            const r = ws.getRow(rowNum);
            for(let col=2; col<=9; col++) {
                r.getCell(col).numFmt = '0.0';
                r.getCell(col).alignment = { horizontal: 'center' };
            }
            r.getCell(8).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + data.length;
        ws.addRow([
            'Genel Toplam (Makespan / Bekleme)',
            { formula: `=SUM(B3:B${sumRowNum-1})` },
            { formula: `=SUM(C3:C${sumRowNum-1})` }, '', '', '', '',
            { formula: `=H${sumRowNum-1}` },
            { formula: `=SUM(I3:I${sumRowNum-1})` }
        ]);

        const sumRow = ws.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if ([2, 3, 8, 9].includes(colIdx)) cell.numFmt = '0.0';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);

        await wb.xlsx.writeFile(filePath);
    };
