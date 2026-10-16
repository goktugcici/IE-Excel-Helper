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
        
        // SHEET 1: Proje Planı
        const ws1 = wb.addWorksheet('Proje Planı');
        ws1.mergeCells('A1:J1');
        const t1 = ws1.getCell('A1');
        t1.value = 'PROJE YÖNETİMİ, GÖREV LİSTESİ VE GANTT PLANLAYICI';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers = [
            'Görev ID', 'Görev Adı', 'Sorumlu', 'Başlangıç Tarihi', 'Süre (İş Günü)', 
            'Bitiş Tarihi', 'İlerleme %', 'Gerçek Bitiş Tarihi', 'Plan Sapması (Gün)', 'Görev Durumu'
        ];
        ws1.addRow(headers);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['T-101', 'Proje Başlangıç ve Kapsam Tanımlama', 'Merve Şen', '2026-06-01', 5, 1.0, '2026-06-05'],
            ['T-102', 'Mevcut Durum Veri Analizleri', 'Caner Yurt', '2026-06-08', 10, 0.8, '2026-06-22'],
            ['T-103', 'Darboğaz Noktalarının Belirlenmesi', 'Selin Ak', '2026-06-15', 5, 0.4, ''],
            ['T-104', 'Kalıp İyileştirme ve SMED Çalışmaları', 'Kamil Can', '2026-06-22', 15, 0.0, ''],
            ['T-105', 'Yeni Yerleşim Planı (Layout) Simülasyonu', 'Selin Ak', '2026-07-13', 8, 0.0, ''],
            ['T-106', 'Pilot Hat Kurulumu ve Deneme Üretimi', 'Merve Şen', '2026-07-23', 10, 0.0, ''],
            ['T-107', 'Standart Çalışma Talimatlarının Hazırlanması', 'Caner Yurt', '2026-08-06', 5, 0.0, ''],
            ['T-108', 'Proje Kapanış Sunumu ve Yaygınlaştırma', 'Merve Şen', '2026-08-13', 3, 0.0, '']
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], 
                new Date(row[3]), 
                row[4],
                { formula: `=WORKDAY(D${rowNum}, E${rowNum})` },
                row[5],
                row[6] ? new Date(row[6]) : '',
                { formula: `=IF(H${rowNum}<>"", NETWORKDAYS(F${rowNum}, H${rowNum}), IF(TODAY()>F${rowNum}, NETWORKDAYS(F${rowNum}, TODAY()), 0))` },
                { formula: `=IF(G${rowNum}=1, "TAMAMLANDI", IF(TODAY()<D${rowNum}, "BAŞLAMADI", IF(I${rowNum}>0, "GECİKMELİ", "DEVAM EDİYOR")))` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(4).numFmt = 'yyyy-mm-dd';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = 'yyyy-mm-dd';
            r.getCell(7).numFmt = '0.0%';
            r.getCell(8).numFmt = 'yyyy-mm-dd';
            r.getCell(9).numFmt = '#,##0';
            r.getCell(10).alignment = { horizontal: 'center' };
            r.getCell(10).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Dashboard
        const ws2 = wb.addWorksheet('Proje KPI Dashboard');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'PROJE SAĞLIK DURUMU VE İLERLEME KPI GÖSTERGELERİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Metrik Adı', 'Değer', 'Açıklama'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Toplam Görev Sayısı', { formula: `=COUNTA('Proje Planı'!A3:A10)` }, 'Proje planındaki toplam iş paketleri']);
        ws2.addRow(['Tamamlanan Görevler', { formula: `=COUNTIF('Proje Planı'!J3:J10, "TAMAMLANDI")` }, 'İlerlemesi %100 olan görevler']);
        ws2.addRow(['Geciken Görevler', { formula: `=COUNTIF('Proje Planı'!J3:J10, "GECİKMELİ")` }, 'Plan bitiş tarihini aşmış açık işler']);
        ws2.addRow(['Proje Ortalama İlerleme %', { formula: `=AVERAGE('Proje Planı'!G3:G10)` }, 'Görev bazlı ağırlıksız ortalama ilerleme']);
        ws2.addRow(['Ortalama Sapma (İş Günü)', { formula: `=AVERAGE('Proje Planı'!I3:I10)` }, 'Gecikme gösteren görevlerin ortalama sapması']);
        ws2.addRow(['Genel Proje Durumu', { formula: `=IF(B5>0, "RİSKLİ - GECİKEN İŞLER VAR", IF(B4>=0.8, "PROJE SAĞLIKLI", "BAŞLANGIÇ AŞAMASI"))` }, 'Proses sağlık parametresi']);

        ws2.getRow(3).getCell(2).numFmt = '#,##0';
        ws2.getRow(4).getCell(2).numFmt = '#,##0';
        ws2.getRow(5).getCell(2).numFmt = '#,##0';
        ws2.getRow(6).getCell(2).numFmt = '0.0%';
        ws2.getRow(7).getCell(2).numFmt = '0.0';
        ws2.getRow(8).getCell(2).font = { name: 'Segoe UI', size: 10, bold: true };
        ws2.getRow(8).getCell(2).alignment = { horizontal: 'center' };

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
