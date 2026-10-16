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
        
        // SHEET 1: Kaizen Listesi
        const ws1 = wb.addWorksheet('Kaizen Listesi');
        ws1.mergeCells('A1:L1');
        const t1 = ws1.getCell('A1');
        t1.value = 'YALIN ÜRETİM KAIZEN (SÜREKLİ İYİLEŞTİRME) TAKİP MATRİSİ';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers = [
            'Kaizen No', 'Öneri Tarihi', 'Departman', 'Kaizen Konusu / Öneri', 'Sorumlu', 
            'Durum', 'Başlangıç Tarihi', 'Kapatılma Tarihi', 'Çevrim Süresi (İş Günü)', 
            'Maddi Kazanç (Yıllık TL)', 'Proje Maliyeti (TL)', 'Net Yıllık Tasarruf (TL)'
        ];
        ws1.addRow(headers);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['K-01', '2026-05-01', 'Montaj', 'Klemens kutularının çalışma masasına yakınlaştırılması', 'Ali Veli', 'TAMAMLANDI', '2026-05-02', '2026-05-05', 45000, 1500],
            ['K-02', '2026-05-03', 'Talaşlı İmalat', 'CNC bor yağı sızıntısının önlenmesi için aparat yapımı', 'Ahmet Kaya', 'TAMAMLANDI', '2026-05-05', '2026-05-12', 120000, 4500],
            ['K-03', '2026-05-05', 'Depo', 'Barkod okuyucuların el askısı ile kullanımı', 'Canan Erol', 'TAMAMLANDI', '2026-05-06', '2026-05-08', 25000, 800],
            ['K-04', '2026-05-10', 'Boya Ünitesi', 'Boya askı aparatlarının temizleme sıklığının optimize edilmesi', 'Hakan Demir', 'UYGULAMADA', '2026-05-12', '', 95000, 2000],
            ['K-05', '2026-05-15', 'Kalite Kontrol', 'Hatalı parça sepetlerinin renk kodlamasıyla ayrılması', 'Elif Yurt', 'TAMAMLANDI', '2026-05-16', '2026-05-18', 35000, 1200],
            ['K-06', '2026-05-20', 'Bakım', 'Pres makinesi hidrolik yağ değişimi için hızlı bağlantı rekoru', 'Nuri Baş', 'AÇIK', '2026-05-22', '', 150000, 8000]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], 
                new Date(row[1]), 
                row[2], row[3], row[4], row[5], 
                new Date(row[6]), 
                row[7] ? new Date(row[7]) : '',
                { formula: `=IF(H${rowNum}<>"", NETWORKDAYS(G${rowNum}, H${rowNum}), NETWORKDAYS(G${rowNum}, TODAY()))` },
                row[8], row[9],
                { formula: `=J${rowNum}-K${rowNum}` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(2).numFmt = 'yyyy-mm-dd';
            r.getCell(6).alignment = { horizontal: 'center' };
            r.getCell(6).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(7).numFmt = 'yyyy-mm-dd';
            r.getCell(8).numFmt = 'yyyy-mm-dd';
            r.getCell(9).numFmt = '#,##0';
            r.getCell(10).numFmt = '#,##0 TL';
            r.getCell(11).numFmt = '#,##0 TL';
            r.getCell(12).numFmt = '#,##0 TL';
        });

        const sumRowNum = 3 + data.length;
        ws1.addRow([
            'Genel Toplam / Ortalama', '', '', '', '', '', '', '',
            { formula: `=AVERAGE(I3:I${sumRowNum-1})` },
            { formula: `=SUM(J3:J${sumRowNum-1})` },
            { formula: `=SUM(K3:K${sumRowNum-1})` },
            { formula: `=SUM(L3:L${sumRowNum-1})` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx === 9) cell.numFmt = '0.0';
            if (colIdx >= 10) cell.numFmt = '#,##0 TL';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Dashboard
        const ws2 = wb.addWorksheet('Performans Dashboard');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'KAIZEN PERFORMANS VE YILLIK KAZANÇ GÖSTERGELERİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Metrik Adı', 'Değer', 'Hedef'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Toplam Önerilen Kaizen', { formula: `=COUNTA('Kaizen Listesi'!A3:A8)` }, 10]);
        ws2.addRow(['Tamamlanan Kaizen', { formula: `=COUNTIF('Kaizen Listesi'!F3:F8, "TAMAMLANDI")` }, 8]);
        ws2.addRow(['Kaizen Tamamlanma Oranı %', { formula: `=IF(B3>0, B4/B3, 0)` }, 0.80]);
        ws2.addRow(['Toplam Finansal Kazanç', { formula: `=SUM('Kaizen Listesi'!J3:J8)` }, '500,000 TL']);
        ws2.addRow(['Toplam Proje Maliyeti', { formula: `=SUM('Kaizen Listesi'!K3:K8)` }, '50,000 TL']);
        ws2.addRow(['Net Yıllık Tasarruf (TL)', { formula: `=SUM('Kaizen Listesi'!L3:L8)` }, '450,000 TL']);
        ws2.addRow(['Ortalama Çevrim Süresi (İş Günü)', { formula: `=AVERAGE('Kaizen Listesi'!I3:I8)` }, 5.0]);

        for (let rn = 3; rn <= 9; rn++) {
            const r = ws2.getRow(rn);
            if (rn === 5) {
                r.getCell(2).numFmt = '0.0%';
                r.getCell(3).numFmt = '0.0%';
            } else if (rn >= 6 && rn <= 8) {
                r.getCell(2).numFmt = '#,##0 TL';
            } else if (rn === 9) {
                r.getCell(2).numFmt = '0.0';
                r.getCell(3).numFmt = '0.0';
            } else {
                r.getCell(2).numFmt = '#,##0';
                r.getCell(3).numFmt = '#,##0';
            }
        }

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
