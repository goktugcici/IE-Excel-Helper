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
        
        // SHEET 1: FMEA Analiz Tablosu
        const ws1 = wb.addWorksheet('FMEA Analiz Tablosu');
        ws1.mergeCells('A1:L1');
        const t1 = ws1.getCell('A1');
        t1.value = 'HATA TÜRLERİ VE ETKİLERİ ANALİZİ (FMEA) SÜREÇ TAKİP FORMU';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = [
            'Süreç Adımı', 'Potansiyel Hata Türü', 'Hatanın Potansiyel Etkisi', 'Şiddet (S)', 
            'Potansiyel Nedenler', 'Olasılık (O)', 'Mevcut Kontroller', 'Saptanabilirlik (D)', 
            'Risk Öncelik Sayısı (RPN)', 'Önerilen Düzeltici Aksiyon', 'Sorumlu & Termin', 'Aksiyon Durumu'
        ];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['CNC Tornalama', 'Yanlış toleransta kesim', 'Hatalı mil çapı ve montaj yapılamaması', 8, 'Kesici uç aşınması veya program hatası', 4, 'Hatalı parça ölçümü (kumpas)', 3, 'Kontrol sıklığını artır ve parça ölçer fikstür kullan', 'Ahmet Kaya', 'TAMAMLANDI'],
            ['Lazer Kesim', 'Malzeme yüzeyinde çapak kalması', 'Boya tutmaması ve paslanma riski', 6, 'Hatalı gas basıncı veya odaklama ayarı', 3, 'Gözle kontrol', 5, 'Lazer nozulunu temizle ve otomatik odaklamayı kalibre et', 'Mustafa Yılmaz', 'AÇIK'],
            ['Elektrostatik Boya', 'Yüzeyde boya akıntısı veya kabarcık', 'Kötü estetik görünüm ve müşteri şikayeti', 5, 'Hatalı viskozite veya askılama hatası', 5, 'Görsel kalite kontrol', 4, 'Boya viskozitesini otomatik ölç ve askılama aparatını yenile', 'Zeynep Ak', 'TAMAMLANDI'],
            ['Kılavuz Çekme', 'Diş sıyırması veya eksik diş açılması', 'Cıvata sıkılamaması ve gevşek bağlantı', 7, 'Kılavuz ucunun kırılması veya aşınması', 3, 'Vida mastarı ile rastgele kontrol', 4, 'Tork kontrollü kılavuz aynası kullan ve uç ömrünü takip et', 'Kamil Kar', 'AÇIK'],
            ['Manuel Montaj', 'Klemens bağlantı vidasının eksik sıkılması', 'Kısa devre veya elektriksel arıza riski', 9, 'Operatör dalgınlığı veya yorgunluk', 3, 'Son fonksiyonel test', 2, 'Poka-Yoke torklu tornavida kullan ve sıkma verisini kaydet', 'Merve Kurt', 'TAMAMLANDI']
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7],
                { formula: `=D${rowNum}*F${rowNum}*H${rowNum}` },
                row[8], row[9], row[10]
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(4).alignment = { horizontal: 'center' };
            r.getCell(6).alignment = { horizontal: 'center' };
            r.getCell(8).alignment = { horizontal: 'center' };
            r.getCell(9).alignment = { horizontal: 'center' };
            r.getCell(9).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(12).alignment = { horizontal: 'center' };
            r.getCell(12).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + data.length;
        ws1.addRow([
            'Ortalama / Toplam', '', '', 
            { formula: `=AVERAGE(D3:D${sumRowNum-1})` }, '',
            { formula: `=AVERAGE(F3:F${sumRowNum-1})` }, '',
            { formula: `=AVERAGE(H3:H${sumRowNum-1})` },
            { formula: `=AVERAGE(I3:I${sumRowNum-1})` }, '', '', ''
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if ([4, 6, 8, 9].includes(colIdx)) {
                cell.numFmt = '0.0';
                cell.alignment = { horizontal: 'center' };
            }
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Risk Özet Göstergeleri (RPN)
        const ws2 = wb.addWorksheet('Risk Özet Göstergeleri (RPN)');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'RPN RİSK ANALİZİ VE PERFORMANS DASHBOARDU';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Metrik Adı', 'Hesaplanan Değer', 'Açıklama'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Toplam Analiz Edilen Hata Türü', { formula: `=COUNTA('FMEA Analiz Tablosu'!A3:A7)` }, 'Süreçteki toplam hata kalemi']);
        ws2.addRow(['Ortalama RPN Puanı', { formula: `=AVERAGE('FMEA Analiz Tablosu'!I3:I7)` }, 'Genel risk seviyesi göstergesi']);
        ws2.addRow(['Maksimum RPN Puanı', { formula: `=MAX('FMEA Analiz Tablosu'!I3:I7)` }, 'En kritik sürecin RPN puanı']);
        ws2.addRow(['Kritik Riskli Hata Sayısı (RPN >= 100)', { formula: `=COUNTIF('FMEA Analiz Tablosu'!I3:I7, ">=100")` }, 'Acil önlem alınması gereken durum sayısı']);
        ws2.addRow(['Aksiyon Kapatma Oranı %', { formula: `=COUNTIF('FMEA Analiz Tablosu'!L3:L7, "TAMAMLANDI")/COUNTA('FMEA Analiz Tablosu'!L3:L7)` }, 'Düzeltici aksiyonların tamamlanma oranı']);

        ws2.getRow(3).getCell(2).numFmt = '#,##0';
        ws2.getRow(4).getCell(2).numFmt = '0.0';
        ws2.getRow(5).getCell(2).numFmt = '#,##0';
        ws2.getRow(6).getCell(2).numFmt = '#,##0';
        ws2.getRow(7).getCell(2).numFmt = '0.0%';

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
