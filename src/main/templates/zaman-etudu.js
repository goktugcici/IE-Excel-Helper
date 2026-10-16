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
        const ws = wb.addWorksheet('Zaman Analizi');
        
        ws.mergeCells('A1:L1');
        const tCell = ws.getCell('A1');
        tCell.value = 'İŞ ELEMANLARI ZAMAN ETÜDÜ VE STANDART İŞ SÜRESİ HESAP TABLOSU';
        tCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        tCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'İş Elemanı Tanımı', 'Ölçüm 1 (sn)', 'Ölçüm 2 (sn)', 'Ölçüm 3 (sn)', 'Ölçüm 4 (sn)', 'Ölçüm 5 (sn)', 
            'Ortalama Süre', 'Sapma (STDEV)', 'Tempo Takdiri %', 'Normal Süre (sn)', 'Tolerans Payı %', 'Standart Süre (sn)'
        ];
        ws.addRow(headers);
        ws.getRow(2).height = 25;
        ws.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['CNC Ayna Yükleme', 12.5, 13.0, 11.8, 14.2, 12.8, 1.05, 0.12],
            ['CNC Tornalama Prosesi', 45.0, 45.2, 44.8, 45.1, 45.0, 1.00, 0.05],
            ['Parça Temizleme & Talaş Fırçalama', 8.2, 9.0, 7.5, 8.8, 8.1, 0.95, 0.15],
            ['Kumpas ile Boyut Kontrolü', 15.4, 16.2, 14.8, 17.0, 15.6, 1.05, 0.10],
            ['Bitmiş Ürün İstifleme', 6.5, 7.2, 6.0, 6.8, 6.4, 0.90, 0.18]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5],
                { formula: `=AVERAGE(B${rowNum}:F${rowNum})` },
                { formula: `=STDEV.S(B${rowNum}:F${rowNum})` },
                row[6],
                { formula: `=G${rowNum}*I${rowNum}` },
                row[7],
                { formula: `=J${rowNum}*(1+K${rowNum})` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(7).numFmt = '0.00';
            r.getCell(8).numFmt = '0.00';
            r.getCell(9).numFmt = '0.0%';
            r.getCell(10).numFmt = '0.00';
            r.getCell(11).numFmt = '0.0%';
            r.getCell(12).numFmt = '0.00';
            r.getCell(12).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + data.length;
        ws.addRow([
            'Toplam Döngü Süresi', '', '', '', '', '',
            { formula: `=SUM(G3:G${sumRowNum-1})` }, '', '',
            { formula: `=SUM(J3:J${sumRowNum-1})` }, '',
            { formula: `=SUM(L3:L${sumRowNum-1})` }
        ]);

        const sumRow = ws.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if ([7, 10, 12].includes(colIdx)) cell.numFmt = '0.00';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);

        await wb.xlsx.writeFile(filePath);
    };
