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
        
        // SHEET 1: Proses Akış Verileri
        const ws1 = wb.addWorksheet('Proses Akış Verileri');
        ws1.mergeCells('A1:H1');
        const t1 = ws1.getCell('A1');
        t1.value = 'DEĞER AKIŞ HARİTALAMA (VSM) PROSES VE STOK HESAP CETVELİ';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers = [
            'Proses Adı', 'Çevrim Süresi (C/T - sn)', 'Ayar Süresi (C/O - dk)', 
            'Uptime % (Çalışabilirlik)', 'Operatör Sayısı', 'Stok Miktarı (Adet)', 
            'Müşteri Günlük Talebi (Adet)', 'Stok Süresi (Gün)'
        ];
        ws1.addRow(headers);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['Kesme & Dilme', 12, 45, 0.95, 1, 4000, 1000],
            ['Abkant Büküm', 18, 15, 0.90, 1, 6500, 1000],
            ['Kaynak Ünitesi', 35, 10, 0.85, 2, 8000, 1000],
            ['Elektrostatik Boya', 25, 120, 0.98, 1, 3000, 1000],
            ['Montaj & Test', 42, 5, 0.92, 3, 2000, 1000]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6],
                { formula: `=IF(G${rowNum}>0, F${rowNum}/G${rowNum}, 0)` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(2).numFmt = '#,##0';
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '0.0%';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = '#,##0';
            r.getCell(7).numFmt = '#,##0';
            r.getCell(8).numFmt = '0.00';
        });

        const sumRowNum = 8;
        ws1.addRow([
            'Genel Ortalama / Toplam', 
            { formula: `=SUM(B3:B7)` },
            { formula: `=AVERAGE(C3:C7)` },
            { formula: `=AVERAGE(D3:D7)` },
            { formula: `=SUM(E3:E7)` },
            { formula: `=SUM(F3:F7)` },
            { formula: `=AVERAGE(G3:G7)` },
            { formula: `=SUM(H3:H7)` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx === 2 || colIdx === 5 || colIdx === 6) cell.numFmt = '#,##0';
            if (colIdx === 3) cell.numFmt = '0.0';
            if (colIdx === 4) cell.numFmt = '0.0%';
            if (colIdx === 7) cell.numFmt = '#,##0';
            if (colIdx === 8) cell.numFmt = '0.00';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: VSM KPI Cetveli
        const ws2 = wb.addWorksheet('VSM KPI Cetveli');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'DEĞER AKIŞ ANALİZİ VE SÜREÇ VERİMLİLİK METRİKLERİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['VSM Göstergesi', 'Hesaplanan Değer', 'Birim / Açıklama'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Toplam Değer Katan Süre (VA)', { formula: `= 'Proses Akış Verileri'!B8` }, 'Saniye']);
        ws2.addRow(['Toplam Değer Katmayan Süre (NVA)', { formula: `= 'Proses Akış Verileri'!H8` }, 'Gün (Stokta Kalan Süre)']);
        ws2.addRow(['NVA Süresi Saniye Karşılığı', { formula: `=B4*28800` }, 'Saniye (8 Saatlik Vardiya Bazlı: 28,800 sn)']);
        ws2.addRow(['Toplam Üretim Teslim Süresi (PLT)', { formula: `=B4+(B3/28800)` }, 'Gün']);
        ws2.addRow(['Değer Katma Oranı (VA Ratio %)', { formula: `=IF((B3+B5)>0, B3/(B3+B5), 0)` }, '%']);
        ws2.addRow(['Süreç Verimlilik Sınıfı', { formula: `=IF(B7>=0.1, "DÜNYA SINIFI ÜRETİM (WCM)", IF(B7>=0.05, "İYİ DÜZEY", "YALINLAŞTIRILMALI (YÜKSEK İSRAF)"))` }, 'Durum']);

        ws2.getRow(3).getCell(2).numFmt = '#,##0';
        ws2.getRow(4).getCell(2).numFmt = '0.00';
        ws2.getRow(5).getCell(2).numFmt = '#,##0';
        ws2.getRow(6).getCell(2).numFmt = '0.00';
        ws2.getRow(7).getCell(2).numFmt = '0.00%';
        ws2.getRow(8).getCell(2).font = { name: 'Segoe UI', size: 10, bold: true };
        ws2.getRow(8).getCell(2).alignment = { horizontal: 'center' };

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
