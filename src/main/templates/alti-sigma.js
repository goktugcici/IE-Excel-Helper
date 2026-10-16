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
        
        // SHEET 1: DPMO
        const ws1 = wb.addWorksheet('DPMO & Sigma Seviyesi');
        ws1.mergeCells('A1:I1');
        const t1 = ws1.getCell('A1');
        t1.value = 'ALTI SİGMA PROSES YETERLİLİK VE DPMO ANALİZ MATRİSİ';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers = [
            'Proses Adı', 'Üretilen Adet (N)', 'Hata Sayısı (D)', 'Birim Fırsat (O)', 
            'Toplam Hata Fırsatı (N*O)', 'Birim Başı Hata (DPU)', 'DPMO', 'Proses Verimi (Yield %)', 'Sigma Seviyesi'
        ];
        ws1.addRow(headers);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['CNC Tornalama', 25000, 12, 5],
            ['Lazer Kesim', 18000, 8, 4],
            ['Kılavuz Çekme', 32000, 45, 3],
            ['Manuel Montaj', 15000, 54, 8],
            ['Elektrostatik Boya', 12000, 28, 6],
            ['Paketleme & Sevkiyat', 50000, 5, 2]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3],
                { formula: `=B${rowNum}*D${rowNum}` },
                { formula: `=C${rowNum}/B${rowNum}` },
                { formula: `=IF(E${rowNum}>0, (C${rowNum}/E${rowNum})*1000000, 0)` },
                { formula: `=EXP(-F${rowNum})` },
                { formula: `=IF(G${rowNum}>0, NORM.S.INV(1 - G${rowNum}/1000000) + 1.5, 6)` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(2).numFmt = '#,##0';
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = '0.0000';
            r.getCell(7).numFmt = '#,##0';
            r.getCell(8).numFmt = '0.00%';
            r.getCell(9).numFmt = '0.00';
        });

        const sumRowNum = 3 + data.length;
        ws1.addRow([
            'Genel Ortalama / Toplam', 
            { formula: `=SUM(B3:B${sumRowNum-1})` },
            { formula: `=SUM(C3:C${sumRowNum-1})` },
            { formula: `=AVERAGE(D3:D${sumRowNum-1})` },
            { formula: `=SUM(E3:E${sumRowNum-1})` },
            { formula: `=AVERAGE(F3:F${sumRowNum-1})` },
            { formula: `=AVERAGE(G3:G${sumRowNum-1})` },
            { formula: `=AVERAGE(H3:H${sumRowNum-1})` },
            { formula: `=AVERAGE(I3:I${sumRowNum-1})` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 2 && colIdx <= 5) cell.numFmt = '#,##0';
            if (colIdx === 6) cell.numFmt = '0.0000';
            if (colIdx === 7) cell.numFmt = '#,##0';
            if (colIdx === 8) cell.numFmt = '0.00%';
            if (colIdx === 9) cell.numFmt = '0.00';
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: DMAIC Kartı
        const ws2 = wb.addWorksheet('DMAIC Proje Takip Kartı');
        ws2.mergeCells('A1:G1');
        const t2 = ws2.getCell('A1');
        t2.value = 'DMAIC PROJE ADIMLARI VE GATE-REVIEW KONTROL LİSTESİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Aşama', 'Adım / Kontrol Kalemi', 'Sorumlu', 'Planlanan Bitiş', 'Gerçekleşen Bitiş', 'Durum', 'Açıklama'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        const dmaicSteps = [
            ['D - Tanımla (Define)', 'Proje beratının (Charter) hazırlanması ve onaylanması', 'Merve Şen', '2026-06-05', '2026-06-05', 'TAMAMLANDI', 'Kapsam ve hedefler netleştirildi.'],
            ['D - Tanımla (Define)', 'SIPOC süreç haritasının çizilmesi ve doğrulanması', 'Caner Yurt', '2026-06-10', '2026-06-09', 'TAMAMLANDI', 'Tedarikçiler ve çıktılar belirlendi.'],
            ['M - Ölçme (Measure)', 'Veri toplama planının hazırlanması ve MSA yapılması', 'Selin Ak', '2026-06-20', '2026-06-21', 'TAMAMLANDI', 'Kumpas ölçüm sistemi doğrulaması yapıldı.'],
            ['M - Ölçme (Measure)', 'Mevcut proses yetenek analizi (Z-Skor & Sigma)', 'Merve Şen', '2026-06-25', '2026-06-26', 'TAMAMLANDI', 'Proses başlangıç sigma seviyesi 2.34.'],
            ['A - Analiz (Analyze)', 'Balık kılçığı ve 5 Neden analiziyle hipotezlerin kurulması', 'Selin Ak', '2026-07-10', '', 'DEVAM EDİYOR', 'Kök neden doğrulamaları yapılıyor.'],
            ['A - Analiz (Analyze)', 'Değer katan/katmayan analizleri ve israf tespiti', 'Caner Yurt', '2026-07-15', '', 'DEVAM EDİYOR', 'Yürüme kayıpları ölçülüyor.'],
            ['I - İyileştir (Improve)', 'FMEA (Hata Türleri Etkileri Analizi) ile aksiyon belirleme', 'Selin Ak', '2026-08-01', '', 'BEKLEMEDE', 'Tasarım aşamasında kullanılacak.'],
            ['I - İyileştir (Improve)', 'Pilot uygulama ve çözümlerin devreye alınması', 'Kamil Can', '2026-08-15', '', 'BEKLEMEDE', 'Yeni fikstür siparişi verildi.'],
            ['C - Kontrol (Control)', 'Standart İş (SOP) dokümanlarının oluşturulması', 'Caner Yurt', '2026-09-01', '', 'BEKLEMEDE', ''],
            ['C - Kontrol (Control)', 'Proses kontrol planının güncellenmesi ve devir', 'Merve Şen', '2026-09-15', '', 'BEKLEMEDE', '']
        ];

        dmaicSteps.forEach((row, i) => {
            const rowNum = 3 + i;
            ws2.addRow([
                row[0], row[1], row[2], 
                new Date(row[3]), 
                row[4] ? new Date(row[4]) : '',
                row[5], row[6]
            ]);

            const r = ws2.getRow(rowNum);
            r.getCell(4).numFmt = 'yyyy-mm-dd';
            r.getCell(5).numFmt = 'yyyy-mm-dd';
            r.getCell(6).alignment = { horizontal: 'center' };
            r.getCell(6).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        ws2.mergeCells('A3:A4');
        ws2.mergeCells('A5:A6');
        ws2.mergeCells('A7:A8');
        ws2.mergeCells('A9:A10');
        for (let r of [3, 5, 7, 9]) {
            ws2.getRow(r).getCell(1).alignment = { vertical: 'middle', horizontal: 'center' };
        }

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
