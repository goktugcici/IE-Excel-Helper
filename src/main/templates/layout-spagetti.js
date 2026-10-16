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
        
        // SHEET 1: Mesafe ve Akış Matrisi
        const ws1 = wb.addWorksheet('Mesafe ve Akış Matrisi');
        ws1.mergeCells('A1:G1');
        const t1 = ws1.getCell('A1');
        t1.value = 'DEPARTMANLAR ARASI MESAFE MATRİSİ (METRE)';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = ['Nereden \\ Nereye', 'Depo (1)', 'CNC (2)', 'Kaynak (3)', 'Montaj (4)', 'Boya (5)', 'Ambalaj (6)'];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws1.addRow(['Depo (1)', 0, 15, 30, 45, 60, 80]);
        ws1.addRow(['CNC (2)', 15, 0, 12, 25, 40, 65]);
        ws1.addRow(['Kaynak (3)', 30, 12, 0, 10, 28, 50]);
        ws1.addRow(['Montaj (4)', 45, 25, 10, 0, 15, 35]);
        ws1.addRow(['Boya (5)', 60, 40, 28, 15, 0, 18]);
        ws1.addRow(['Ambalaj (6)', 80, 65, 50, 35, 18, 0]);

        for (let r=3; r<=8; r++) {
            ws1.getRow(r).getCell(1).font = { name: 'Segoe UI', size: 10, bold: true };
            for (let c=2; c<=7; c++) {
                ws1.getRow(r).getCell(c).numFmt = '#,##0';
                ws1.getRow(r).getCell(c).alignment = { horizontal: 'center' };
            }
        }

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Malzeme Akış Analizi
        const ws2 = wb.addWorksheet('Malzeme Akış Analizi');
        ws2.mergeCells('A1:H1');
        const t2 = ws2.getCell('A1');
        t2.value = 'FABRİKA İÇİ MALZEME AKIŞ HAREKETLERİ VE LOJİSTİK YÜK HESABI';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = [
            'Rota Kodu', 'Çıkış İstasyonu (Nereden)', 'Varış İstasyonu (Nereye)', 
            'Mesafe (Metre)', 'Günlük Sefer Sıklığı', 'Günlük Toplam Mesafe (m)', 'Taşıma Yükü (kg)', 'Toplam Lojistik Yük (kg.m)'
        ];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const routes = [
            ['R-1', 'Depo (1)', 'CNC (2)', 25, 20],
            ['R-2', 'CNC (2)', 'Kaynak (3)', 40, 15],
            ['R-3', 'Kaynak (3)', 'Montaj (4)', 35, 30],
            ['R-4', 'Montaj (4)', 'Boya (5)', 50, 10],
            ['R-5', 'Boya (5)', 'Ambalaj (6)', 60, 80],
            ['R-6', 'Depo (1)', 'Montaj (4)', 15, 100]
        ];

        routes.forEach((row, i) => {
            const rowNum = 3 + i;
            ws2.addRow([
                row[0], row[1], row[2],
                { formula: `=INDEX('Mesafe ve Akış Matrisi'!$B$3:$G$8, MATCH(B${rowNum}, 'Mesafe ve Akış Matrisi'!$A$3:$A$8, 0), MATCH(C${rowNum}, 'Mesafe ve Akış Matrisi'!$B$2:$G$2, 0))` },
                row[3],
                { formula: `=D${rowNum}*E${rowNum}` },
                row[4],
                { formula: `=F${rowNum}*G${rowNum}` }
            ]);

            const r = ws2.getRow(rowNum);
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = '#,##0';
            r.getCell(7).numFmt = '#,##0';
            r.getCell(8).numFmt = '#,##0';
            r.getCell(8).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum2 = 3 + routes.length;
        ws2.addRow([
            'Genel Ortalama / Toplam', '', '',
            { formula: `=AVERAGE(D3:D${sumRowNum2-1})` },
            { formula: `=SUM(E3:E${sumRowNum2-1})` },
            { formula: `=SUM(F3:F${sumRowNum2-1})` },
            { formula: `=SUM(G3:G${sumRowNum2-1})` },
            { formula: `=SUM(H3:H${sumRowNum2-1})` }
        ]);

        const sumRow2 = ws2.getRow(sumRowNum2);
        sumRow2.height = 22;
        sumRow2.eachCell((cell, colIdx) => {
            cell.border = doubleBottomBorder;
            if ([4, 5, 6, 7, 8].includes(colIdx)) cell.numFmt = '#,##0';
        });

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
