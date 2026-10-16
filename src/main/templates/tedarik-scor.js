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
        
        // SHEET 1: Tedarik Performans Verileri
        const ws1 = wb.addWorksheet('Tedarik Performans Verileri');
        ws1.mergeCells('A1:G1');
        const t1 = ws1.getCell('A1');
        t1.value = 'TEDARİK ZİNCİRİ SCOR MODELİ AYLIK PERFORMANS RAPORU';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = [
            'Dönem / Ay', 'Zamanında & Eksiksiz (OTIF %)', 'Sipariş Çevrim Süresi (Gün)', 
            'Hatalı Sipariş Oranı %', 'Lojistik Nakliye Maliyeti (TL)', 'Tedarik Zinciri Toplam Maliyeti (TL)', 'Nakit Döndürme Süresi (Gün)'
        ];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['Ocak', 0.915, 4.5, 0.018, 120000, 450000, 42],
            ['Şubat', 0.932, 4.2, 0.015, 115000, 430000, 40],
            ['Mart', 0.908, 4.8, 0.022, 130000, 470000, 45],
            ['Nisan', 0.945, 3.9, 0.012, 110000, 410000, 38],
            ['Mayıs', 0.952, 3.7, 0.010, 105000, 395000, 35]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6]
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(2).numFmt = '0.0%';
            r.getCell(3).numFmt = '0.0';
            r.getCell(4).numFmt = '0.00%';
            r.getCell(5).numFmt = '#,##0 TL';
            r.getCell(6).numFmt = '#,##0 TL';
            r.getCell(7).numFmt = '#,##0';
        });

        const sumRowNum = 3 + data.length;
        ws1.addRow([
            'Genel Ortalama / Toplam',
            { formula: `=AVERAGE(B3:B${sumRowNum-1})` },
            { formula: `=AVERAGE(C3:C${sumRowNum-1})` },
            { formula: `=AVERAGE(D3:D${sumRowNum-1})` },
            { formula: `=SUM(E3:E${sumRowNum-1})` },
            { formula: `=SUM(F3:F${sumRowNum-1})` },
            { formula: `=AVERAGE(G3:G${sumRowNum-1})` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx === 2) cell.numFmt = '0.0%';
            if (colIdx === 3) cell.numFmt = '0.0';
            if (colIdx === 4) cell.numFmt = '0.00%';
            if (colIdx === 5 || colIdx === 6) cell.numFmt = '#,##0 TL';
            if (colIdx === 7) cell.numFmt = '0.0';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: SCOR KPI Kartları
        const ws2 = wb.addWorksheet('Tedarik Zinciri KPI Kartları');
        ws2.mergeCells('A1:D1');
        const t2 = ws2.getCell('A1');
        t2.value = 'SCOR MODELİ HEDEF KARŞILAŞTIRMA VE GÜVENİLİRLİK';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['SCOR Performans Göstergesi', 'Mevcut Ortalama', 'Hedef Değer', 'Performans Durumu'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Güvenilirlik: OTIF Oranı %', { formula: `=AVERAGE('Tedarik Performans Verileri'!B3:B7)` }, 0.95, { formula: `=IF(B3>=C3, "HEDEF BAŞARILDI", "İYİLEŞTİRME GEREKLİ")` }]);
        ws2.addRow(['Hız: Sipariş Çevrim Süresi (Gün)', { formula: `=AVERAGE('Tedarik Performans Verileri'!C3:C7)` }, 4.0, { formula: `=IF(B4<=C4, "HEDEF BAŞARILDI", "İYİLEŞTİRME GEREKLİ")` }]);
        ws2.addRow(['Kalite: Hatalı Sipariş Oranı %', { formula: `=AVERAGE('Tedarik Performans Verileri'!D3:D7)` }, 0.015, { formula: `=IF(B5<=C5, "HEDEF BAŞARILDI", "İYİLEŞTİRME GEREKLİ")` }]);
        ws2.addRow(['Esneklik: Nakit Döndürme Süresi (Gün)', { formula: `=AVERAGE('Tedarik Performans Verileri'!G3:G7)` }, 35.0, { formula: `=IF(B6<=C6, "HEDEF BAŞARILDI", "İYİLEŞTİRME GEREKLİ")` }]);
        ws2.addRow(['Maliyet: Lojistik Maliyet Oranı %', { formula: `=SUM('Tedarik Performans Verileri'!E3:E7)/SUM('Tedarik Performans Verileri'!F3:F7)` }, 0.25, { formula: `=IF(B7<=C7, "HEDEF BAŞARILDI", "İYİLEŞTİRME GEREKLİ")` }]);

        ws2.getRow(3).getCell(2).numFmt = '0.0%';
        ws2.getRow(3).getCell(3).numFmt = '0.0%';
        ws2.getRow(4).getCell(2).numFmt = '0.0';
        ws2.getRow(4).getCell(3).numFmt = '0.0';
        ws2.getRow(5).getCell(2).numFmt = '0.00%';
        ws2.getRow(5).getCell(3).numFmt = '0.00%';
        ws2.getRow(6).getCell(2).numFmt = '0.0';
        ws2.getRow(6).getCell(3).numFmt = '0.0';
        ws2.getRow(7).getCell(2).numFmt = '0.0%';
        ws2.getRow(7).getCell(3).numFmt = '0.0%';

        for(let r=3; r<=7; r++) {
            const cStatus = ws2.getRow(r).getCell(4);
            cStatus.alignment = { horizontal: 'center' };
            cStatus.font = { name: 'Segoe UI', size: 10, bold: true };
        }

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
