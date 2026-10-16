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
        
        // SHEET 1: Kanban Kart Hesaplayıcı
        const ws1 = wb.addWorksheet('Kanban Kart Hesaplayıcı');
        ws1.mergeCells('A1:H1');
        const t1 = ws1.getCell('A1');
        t1.value = 'KANBAN KART SAYISI BOYUTLANDIRMA VE EMNİYET STOK HESABI';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = [
            'Ürün Kodu', 'Ürün Tanımı', 'Günlük Talep (Adet - D)', 'Tedarik Çevrim Süresi (Gün - L)', 
            'Konteyner Kapasitesi (C)', 'Emniyet Faktörü (S %)', 'Optimum Kanban Kartı (K)', 'Emniyet Stoku (Adet)'
        ];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['P-101', 'Metal Şasi T-1', 1200, 2.5, 100, 0.15],
            ['P-102', 'Akıllı Sensör S-5', 500, 4.0, 50, 0.20],
            ['P-103', 'Rulman Yatak Ünitesi', 800, 1.5, 80, 0.10],
            ['P-104', 'Kablo Konnektör Seti', 3000, 3.0, 500, 0.15],
            ['P-105', 'Komple Montaj Kiti-M', 400, 5.0, 40, 0.25]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5],
                { formula: `=ROUNDUP((C${rowNum}*D${rowNum}*(1+F${rowNum}))/E${rowNum}, 0)` },
                { formula: `=C${rowNum}*D${rowNum}*F${rowNum}` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '0.00';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = '0.0%';
            r.getCell(7).numFmt = '#,##0';
            r.getCell(7).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(8).numFmt = '#,##0';
        });

        const sumRowNum = 3 + data.length;
        ws1.addRow([
            'Genel Ortalama / Toplam', '', 
            { formula: `=SUM(C3:C${sumRowNum-1})` },
            { formula: `=AVERAGE(D3:D${sumRowNum-1})` },
            { formula: `=AVERAGE(E3:E${sumRowNum-1})` },
            { formula: `=AVERAGE(F3:F${sumRowNum-1})` },
            { formula: `=SUM(G3:G${sumRowNum-1})` },
            { formula: `=SUM(H3:H${sumRowNum-1})` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if ([3, 5, 7, 8].includes(colIdx)) cell.numFmt = '#,##0';
            if (colIdx === 4) cell.numFmt = '0.00';
            if (colIdx === 6) cell.numFmt = '0.0%';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: WIP Seviyesi Takip
        const ws2 = wb.addWorksheet('WIP Seviyesi Takip');
        ws2.mergeCells('A1:E1');
        const t2 = ws2.getCell('A1');
        t2.value = 'İSTASYON BAZLI SÜREÇ İÇİ STOK (WIP) TAKİP ÇİZELGESİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['İstasyon Tanımı', 'Mevcut WIP (Adet)', 'Maksimum İzin Verilen WIP', 'Kapasite Kullanımı %', 'Kanban Durumu'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        const wipData = [
            ['Lazer Kesim Ünitesi', 120, 150],
            ['Abkant Büküm Presi', 140, 120],
            ['Kaynak Robot Hücresi', 70, 100],
            ['Elektrostatik Boya Hattı', 90, 200],
            ['Son Montaj & Test Hattı', 50, 80]
        ];

        wipData.forEach((row, i) => {
            const rowNum = 3 + i;
            ws2.addRow([
                row[0], row[1], row[2],
                { formula: `=B${rowNum}/C${rowNum}` },
                { formula: `=IF(B${rowNum}>C${rowNum}, "KANBAN DUR (WIP AŞILDI)", IF(B${rowNum}>=C${rowNum}*0.85, "YAKIN TAKİP (DOLU)", "KANBAN UYGUN (SEVK ET)"))` }
            ]);

            const r = ws2.getRow(rowNum);
            r.getCell(2).numFmt = '#,##0';
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '0.0%';
            r.getCell(5).alignment = { horizontal: 'center' };
            r.getCell(5).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
