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
        const ws1 = wb.addWorksheet('Aylık Tüketim Girişleri');
        ws1.mergeCells('A1:F1');
        const t1 = ws1.getCell('A1');
        t1.value = 'FABRİKA AYLIK KAYNAK VE ENERJİ TÜKETİM VERİLERİ';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = ['Dönem / Ay', 'Elektrik Tüketimi (kWh)', 'Doğalgaz Tüketimi (m³)', 'Su Tüketimi (m³)', 'Katı Atık Miktarı (kg)', 'Toplam Üretim (Adet)'];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        const monthlyData = [
            ['Ocak', 145000, 22000, 1800, 4500, 28000],
            ['Şubat', 138000, 21000, 1750, 4200, 27000],
            ['Mart', 152000, 18500, 1900, 4800, 31000],
            ['Nisan', 141000, 12000, 1600, 3900, 29000],
            ['Mayıs', 148000, 8000, 1850, 4300, 32000]
        ];

        monthlyData.forEach((row, i) => {
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5]
            ]);
            const r = ws1.getRow(3+i);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(2).numFmt = '#,##0';
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = '#,##0';
        });

        const sumRowNum = 3 + monthlyData.length;
        ws1.addRow([
            'Genel Toplam',
            { formula: `=SUM(B3:B${sumRowNum-1})` },
            { formula: `=SUM(C3:C${sumRowNum-1})` },
            { formula: `=SUM(D3:D${sumRowNum-1})` },
            { formula: `=SUM(E3:E${sumRowNum-1})` },
            { formula: `=SUM(F3:F${sumRowNum-1})` }
        ]);
        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 2 && colIdx <= 6) cell.numFmt = '#,##0';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        const ws2 = wb.addWorksheet('Sürdürülebilirlik KPI');
        ws2.mergeCells('A1:F1');
        const t2 = ws2.getCell('A1');
        t2.value = 'KARBON AYAK İZİ EMİSYON RAPORU VE ÇEVRESEL VERİMLİLİK';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Dönem / Ay', 'Elektrik Emisyonu (Ton CO2e)', 'Doğalgaz Emisyonu (Ton CO2e)', 'Toplam Emisyon (Ton CO2e)', 'Enerji Yoğunluğu (kWh/Adet)', 'Eko-Verimlilik (Adet/Ton CO2)'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        monthlyData.forEach((row, i) => {
            const rowNum = 3 + i;
            ws2.addRow([
                row[0],
                { formula: `='Aylık Tüketim Girişleri'!B${rowNum}*0.45/1000` },
                { formula: `='Aylık Tüketim Girişleri'!C${rowNum}*1.9/1000` },
                { formula: `=B${rowNum}+C${rowNum}` },
                { formula: `='Aylık Tüketim Girişleri'!B${rowNum}/'Aylık Tüketim Girişleri'!F${rowNum}` },
                { formula: `='Aylık Tüketim Girişleri'!F${rowNum}/D${rowNum}` }
            ]);
            const r = ws2.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(2).numFmt = '0.0';
            r.getCell(3).numFmt = '0.0';
            r.getCell(4).numFmt = '0.0';
            r.getCell(4).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(5).numFmt = '0.00';
            r.getCell(6).numFmt = '#,##0.0';
        });

        const sumRowNum2 = 3 + monthlyData.length;
        ws2.addRow([
            'Genel Ortalama / Toplam Emisyon',
            { formula: `=SUM(B3:B${sumRowNum2-1})` },
            { formula: `=SUM(C3:C${sumRowNum2-1})` },
            { formula: `=SUM(D3:D${sumRowNum2-1})` },
            { formula: `=AVERAGE(E3:E${sumRowNum2-1})` },
            { formula: `=AVERAGE(F3:F${sumRowNum2-1})` }
        ]);
        const sumRow2 = ws2.getRow(sumRowNum2);
        sumRow2.height = 22;
        sumRow2.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 2 && colIdx <= 4) cell.numFmt = '0.0';
            if (colIdx === 5) cell.numFmt = '0.00';
            if (colIdx === 6) cell.numFmt = '#,##0.0';
        });

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
