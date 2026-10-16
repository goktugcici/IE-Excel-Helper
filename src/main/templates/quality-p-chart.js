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
        const ws = wb.addWorksheet('P-Grafiği Kontrol Limitleri');
        
        ws.mergeCells('A1:I1');
        const tCell = ws.getCell('A1');
        tCell.value = 'İSTATİSTİKSEL KALİTE KONTROL P-GRAFİĞİ HESAP TABLOSU';
        tCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        tCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Örnek / Gün No', 'Örnek Hacmi (n)', 'Kusurlu Sayısı (np)', 'Kusurlu Oranı (p)', 
            'Proses Ortalama (p-bar)', 'Standart Hata (σp)', 'Üst Limit (UCL)', 'Alt Limit (LCL)', 'Limit Durumu'
        ];
        ws.addRow(headers);
        ws.getRow(2).height = 25;
        ws.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            [100, 3],
            [100, 4],
            [100, 2],
            [100, 8],
            [100, 3],
            [100, 12],
            [100, 1],
            [100, 5],
            [100, 2],
            [100, 4]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                `Gün ${i+1}`,
                row[0],
                row[1],
                { formula: `=C${rowNum}/B${rowNum}` },
                { formula: `=$C$13/$B$13` },
                { formula: `=KAREKÖK((E${rowNum}*(1-E${rowNum}))/B${rowNum})` },
                { formula: `=E${rowNum}+3*F${rowNum}` },
                { formula: `=MAK(0, E${rowNum}-3*F${rowNum})` },
                { formula: `=IF(D${rowNum}>G${rowNum}, "LIMIT DIŞI (HATA YÜKSEK)", IF(D${rowNum}<H${rowNum}, "SIRA DIŞI İYİ", "KARARLI SÜREÇ"))` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(4).numFmt = '0.00%';
            r.getCell(5).numFmt = '0.00%';
            r.getCell(6).numFmt = '0.000%';
            r.getCell(7).numFmt = '0.00%';
            r.getCell(8).numFmt = '0.00%';
            r.getCell(9).alignment = { horizontal: 'center' };
            r.getCell(9).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + data.length;
        ws.addRow([
            'Genel Toplam / Ortalama',
            { formula: `=SUM(B3:B${sumRowNum-1})` },
            { formula: `=SUM(C3:C${sumRowNum-1})` },
            { formula: `=C${sumRowNum}/B${sumRowNum}` },
            '', '', '', '', ''
        ]);

        const sumRow = ws.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if ([2, 3].includes(colIdx)) cell.numFmt = '#,##0';
            if (colIdx === 4) cell.numFmt = '0.00%';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);

        await wb.xlsx.writeFile(filePath);
    };
