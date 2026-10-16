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
        const ws = wb.addWorksheet('ISG Olay Günlüğü');

        ws.mergeCells('A1:I1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'İŞ SAĞLIĞI VE GÜVENLİĞİ (İSG) OLAY VE PERFORMANS TAKİBİ';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF404040' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Olay Tarihi', 'Departman', 'Olay Tipi', 'Açıklama', 'Alınan Önlem', 
            'Kayıp İş Günü', 'Olay Durumu', 'Kapatılma Tarihi', 'Açık Süre (Gün)'
        ];

        ws.addRow(headers);
        const headerRow = ws.getRow(2);
        headerRow.height = 25;
        headerRow.eachCell((cell) => {
            cell.fill = headerFillDark;
            cell.font = headerFont;
            cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        });

        const data = [
            ['2026-05-01', 'Talaşlı İmalat', 'Ramak Kala', 'Operatör koruyucu gözlüğü olmadan tezgah başındaydı', 'Kişisel koruyucu donanım eğitimi verildi', 0, 'Kapalı', '2026-05-02'],
            ['2026-05-04', 'Montaj Hattı', 'Hafif Yaralanma', 'Tornavida kayması sonucu parmak kesiği', 'El aletleri kullanım talimatı yenilendi', 1, 'Kapalı', '2026-05-06'],
            ['2026-05-12', 'Lojistik & Depo', 'Ramak Kala', 'Forklift koridorda aşırı hız yaptı', 'Hız sınırlayıcı alarm takıldı', 0, 'Kapalı', '2026-05-13'],
            ['2026-05-20', 'Bakım Ünitesi', 'Kayıplı Kaza', 'Yüksekten düşme sonucu ayak burkulması', 'İskele korkulukları yenilendi ve sabitlendi', 5, 'Kapalı', '2026-05-25'],
            ['2026-05-28', 'Talaşlı İmalat', 'Ramak Kala', 'Tezgah kapak sensörü arızalandı', 'Kapak kilidi emniyet rölesi değişti', 0, 'Açık', '']
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7],
                { formula: `=IF(H${rowNum}<>"", H${rowNum}-A${rowNum}, TODAY()-A${rowNum})` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).alignment = { horizontal: 'center' };
            r.getCell(6).numFmt = '#,##0';
            r.getCell(7).alignment = { horizontal: 'center' };
            r.getCell(7).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(8).alignment = { horizontal: 'center' };
            r.getCell(9).numFmt = '#,##0';
        });

        ws.addRow([]);
        ws.addRow([]);

        const m = 3 + data.length + 2;
        ws.mergeCells(`A${m}:C${m}`);
        const summaryHeader = ws.getCell(`A${m}`);
        summaryHeader.value = 'İSG GÜVENLİK VE PERFORMANS KPI';
        summaryHeader.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        summaryHeader.fill = headerFillDark;
        summaryHeader.alignment = { horizontal: 'center' };

        ws.addRow(['Toplam Kayıp İş Günü', 'Kaza Sıklık Oranı (LTIFR)', 'Kaza Ağırlık Oranı (SR)']);
        ws.getRow(m+1).eachCell(cell => { cell.fill = summaryFill; cell.font = summaryFont; });

        ws.addRow([
            { formula: `=SUM(F3:F${m-2})` },
            { formula: `=(COUNTIF(C3:C${m-2}, "Kayıplı Kaza")*1000000)/180000` },
            { formula: `=(SUM(F3:F${m-2})*1000)/180000` }
        ]);
        ws.getRow(m+2).getCell(2).numFmt = '0.00';
        ws.getRow(m+2).getCell(3).numFmt = '0.00';

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
