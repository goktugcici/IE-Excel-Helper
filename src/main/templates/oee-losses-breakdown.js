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
        const ws1 = wb.addWorksheet('Altı Büyük Kayıp');
        ws1.mergeCells('A1:E1');
        const t1 = ws1.getCell('A1');
        t1.value = 'OEE HESABI VE ALTI BÜYÜK OPERASYONEL KAYIP BAZLI DURUŞ ANALİZİ';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = ['Kayıp Kategorisi', 'Altı Büyük Kayıp Sınıflandırması', 'Kayıp Detayı / Nedeni', 'Kayıp Süresi (Dakika)', 'OEE Kayıp Oranı %'];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        const losses = [
            ['1. Kullanılabilirlik Kayıpları', 'Planlanmamış Ekipman Arızaları', 'Motor aşırı ısınması ve parça değişimi', 120],
            ['1. Kullanılabilirlik Kayıpları', 'Ayar ve Setup Gecikmeleri', 'Kalıp sökme takma ve ayar süresi', 80],
            ['2. Performans Kayıpları', 'Rölanti ve Kısa Stoppajlar (Mikro)', 'Fotosel takılması ve parça sıkışması', 35],
            ['2. Performans Kayıpları', 'Düşük Hızda Çalışma Kayıpları', 'Operatör yorgunluğu ve yavaş besleme', 45],
            ['3. Kalite Kayıpları', 'Üretim Sırasındaki Iskarta Kayıpları', 'Ölçü sapması nedeniyle hurdaya ayrılanlar', 25],
            ['3. Kalite Kayıpları', 'Başlangıç ve Setup Fire Kayıpları', 'Setup sonrası ilk onay parça kayıpları', 15]
        ];

        losses.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3],
                { formula: `=D${rowNum}/480` }
            ]);
            const r = ws1.getRow(rowNum);
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '0.0%';
        });

        const sumRowNum = 3 + losses.length;
        ws1.addRow([
            'Toplam Operasyonel Kayıp', '', '',
            { formula: `=SUM(D3:D${sumRowNum-1})` },
            { formula: `=SUM(E3:E${sumRowNum-1})` }
        ]);
        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx === 4) cell.numFmt = '#,##0';
            if (colIdx === 5) cell.numFmt = '0.0%';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        const ws2 = wb.addWorksheet('OEE Performans Özeti');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'OEE PERFORMANS GÖSTERGE HESAP MATRİSİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['OEE Parametresi', 'Dakika Bazlı Zaman Planı', 'Formüllü KPI Sonucu %'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Toplam Brüt Mesai Süresi', 480, '']);
        ws2.addRow(['Planlı Molalar ve Temizlik', 40, '']);
        ws2.addRow(['Net Yükleme Süresi', { formula: `=B3-B4` }, '']);
        ws2.addRow(['Kullanılabilirlik Kayıpları (Duruşlar + Setup)', { formula: `=SUM('Altı Büyük Kayıp'!D3:D4)` }, '']);
        ws2.addRow(['Gerçek Çalışma Süresi', { formula: `=B5-B6` }, '']);
        ws2.addRow(['Performans Kayıpları (Hız + Kısa Duruş)', { formula: `=SUM('Altı Büyük Kayıp'!D5:D6)` }, '']);
        ws2.addRow(['Net Çalışma Süresi', { formula: `=B7-B8` }, '']);
        ws2.addRow(['Kalite Kayıpları (Hurda + Rework)', { formula: `=SUM('Altı Büyük Kayıp'!D7:D8)` }, '']);
        ws2.addRow(['Değer Katan Çalışma Süresi', { formula: `=B9-B10` }, '']);

        ws2.addRow(['KULLANILABİLİRLİK (AVAILABILITY)', '', { formula: `=B7/B5` }]);
        ws2.addRow(['PERFORMANS (PERFORMANCE)', '', { formula: `=B9/B7` }]);
        ws2.addRow(['KALİTE (QUALITY)', '', { formula: `=B11/B9` }]);
        ws2.addRow(['GENEL OEE SKORU %', '', { formula: `=C12*C13*C14` }]);

        for(let r=3; r<=11; r++) {
            ws2.getRow(r).getCell(2).numFmt = '#,##0';
        }
        for(let r=12; r<=15; r++) {
            ws2.getRow(r).getCell(3).numFmt = '0.0%';
            ws2.getRow(r).getCell(3).font = { name: 'Segoe UI', size: 10, bold: true };
        }
        ws2.getRow(15).getCell(3).font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FF1F497D' } };

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
