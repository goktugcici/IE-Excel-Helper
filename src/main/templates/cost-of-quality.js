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
        
        // SHEET 1: Kalite Maliyet Veri Girişi
        const ws1 = wb.addWorksheet('Kalite Maliyet Veri Girişi');
        ws1.mergeCells('A1:F1');
        const t1 = ws1.getCell('A1');
        t1.value = 'KALİTE MALİYETLERİ (COQ - PAF) VERİ GİRİŞ FORMU';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = ['Maliyet Kategorisi', 'Maliyet Kalemi / Detayı', 'Ocak (TL)', 'Şubat (TL)', 'Mart (TL)', 'Toplam (TL)'];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        const coqData = [
            ['Önleme Maliyetleri', 'Operatör ve Kalite Eğitimleri', 15000, 12000, 18000],
            ['Önleme Maliyetleri', 'Hata Önleyici Poka-Yoke Yatırımları', 25000, 0, 15000],
            ['Önleme Maliyetleri', 'Tedarikçi Kalite Denetimleri', 8000, 10000, 9000],
            
            ['Ölçme Değerlendirme', 'Kalibrasyon ve Doğrulama Hizmetleri', 6000, 6000, 8000],
            ['Ölçme Değerlendirme', 'Laboratuvar Test Sarfları & Kimyasallar', 12000, 11500, 13000],
            ['Ölçme Değerlendirme', 'Giriş Kalite ve Son Kalite Personel Gideri', 45000, 45000, 45000],

            ['İç Hata Maliyetleri', 'Üretim Sırasındaki Iskarta & Hurda Kayıpları', 35000, 42000, 31000],
            ['İç Hata Maliyetleri', 'Hatalı Parçaları Yeniden İşleme (Rework) İşçiliği', 18000, 22000, 16000],
            ['İç Hata Maliyetleri', 'Arıza Kaynaklı Makine Duruş Zaman Kaybı', 28000, 32000, 24000],

            ['Dış Hata Maliyetleri', 'Müşteri Şikayeti Kaynaklı Geri Çağırma & Lojistik', 14000, 8000, 0],
            ['Dış Hata Maliyetleri', 'Garanti Kapsamı Parça Değişim Bedeli', 22000, 19000, 15000],
            ['Dış Hata Maliyetleri', 'Sözleşme Cezaları ve Reklamasyon Giderleri', 5000, 12000, 0]
        ];

        coqData.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4],
                { formula: `=SUM(C${rowNum}:E${rowNum})` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(3).numFmt = '#,##0 TL';
            r.getCell(4).numFmt = '#,##0 TL';
            r.getCell(5).numFmt = '#,##0 TL';
            r.getCell(6).numFmt = '#,##0 TL';
            r.getCell(6).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + coqData.length;
        ws1.addRow([
            'Toplam Kalite Maliyeti', '',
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
            if (colIdx >= 3 && colIdx <= 6) cell.numFmt = '#,##0 TL';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Performans Raporu (COQ)
        const ws2 = wb.addWorksheet('Performans Raporu (COQ)');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'COQ PAF PREFORMANS DASHBOARDU';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Kalite Maliyet Kategorisi', 'Toplam Tutar (TL)', 'Kategori Oranı %'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Önleme Maliyetleri (Prevention)', { formula: `=SUMIF('Kalite Maliyet Veri Girişi'!A3:A14, "Önleme Maliyetleri", 'Kalite Maliyet Veri Girişi'!F3:F14)` }, { formula: `=B3/$B$7` }]);
        ws2.addRow(['Ölçme Değerlendirme (Appraisal)', { formula: `=SUMIF('Kalite Maliyet Veri Girişi'!A3:A14, "Ölçme Değerlendirme", 'Kalite Maliyet Veri Girişi'!F3:F14)` }, { formula: `=B4/$B$7` }]);
        ws2.addRow(['İç Hata Maliyetleri (Internal Failure)', { formula: `=SUMIF('Kalite Maliyet Veri Girişi'!A3:A14, "İç Hata Maliyetleri", 'Kalite Maliyet Veri Girişi'!F3:F14)` }, { formula: `=B5/$B$7` }]);
        ws2.addRow(['Dış Hata Maliyetleri (External Failure)', { formula: `=SUMIF('Kalite Maliyet Veri Girişi'!A3:A14, "Dış Hata Maliyetleri", 'Kalite Maliyet Veri Girişi'!F3:F14)` }, { formula: `=B6/$B$7` }]);

        ws2.addRow(['Toplam Kalite Maliyeti (COQ)', { formula: `=SUM(B3:B6)` }, '100.0%']);
        ws2.addRow(['Fabrika Yıllık Ciro Karşılığı', 5000000, '']);
        ws2.addRow(['COQ / Ciro Oranı %', { formula: `=B7/B8` }, '']);

        for(let r=3; r<=7; r++) {
            ws2.getRow(r).getCell(2).numFmt = '#,##0 TL';
            ws2.getRow(r).getCell(3).numFmt = '0.0%';
        }
        ws2.getRow(7).eachCell(c => { c.font = { name: 'Segoe UI', size: 10, bold: true }; });
        ws2.getRow(8).getCell(2).numFmt = '#,##0 TL';
        
        ws2.getRow(9).getCell(2).numFmt = '0.00%';
        ws2.getRow(9).getCell(2).font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFC00000' } };

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
