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
        const ws = wb.addWorksheet('Pareto Analizi & KPI');

        ws.mergeCells('A1:F1');
        const tCell = ws.getCell('A1');
        tCell.value = 'PLANSIZ DURUŞLAR PARETO ANALİZİ VE EN ÇOK KAYBA YOL AÇAN NEDENLER (80/20)';
        tCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        tCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Duruş Nedeni / Hata Kodu', 'Duruş Süresi (Dakika)', 'Duruş Sıklığı (Adet)', 
            'Kümülatif Toplam (Dakika)', 'Kümülatif % (Pareto)', 'Aksiyon Önceliği'
        ];
        ws.addRow(headers);
        ws.getRow(2).height = 25;
        ws.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['D-101: Motor Arızası ve Kayış Kopması', 480, 5],
            ['D-102: Kalıp Değişimi & Ayar (Setup) Gecikmesi', 360, 8],
            ['D-103: Ham Madde (Sac Rulo) Bekleme Gecikmesi', 240, 4],
            ['D-104: Operatör / Personel Eksikliği ve Bekleme', 150, 6],
            ['D-105: Robot Kol Pozisyonlama Hatası (Yazılım)', 120, 10],
            ['D-106: Elektrik Kesintisi veya Voltaj Dalgalanması', 90, 2],
            ['D-107: Kesici Uç Kırılması ve Değiştirilmesi', 60, 12],
            ['D-108: Periyodik Bakım / Yağlama Gecikmesi', 45, 3],
            ['D-109: Kalite Kontrol İlk Onay Bekleme', 30, 7],
            ['D-110: Çevre ve Güvenlik Sensör Arızası', 20, 4]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            const cumFormula = i === 0 ? `=B3` : `=D${rowNum-1}+B${rowNum}`;
            ws.addRow([
                row[0], row[1], row[2],
                { formula: cumFormula },
                { formula: `=D${rowNum}/$D$13` },
                { formula: `=IF(E${rowNum}<=0.8, "A Sınıfı Öncelikli (Darboğaz %80)", "Düşük Öncelikli")` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(2).numFmt = '#,##0';
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '0.0%';
            r.getCell(6).alignment = { horizontal: 'center' };
            r.getCell(6).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + data.length;
        ws.addRow([
            'Genel Toplam',
            { formula: `=SUM(B3:B${sumRowNum-1})` },
            { formula: `=SUM(C3:C${sumRowNum-1})` },
            { formula: `=B${sumRowNum}` },
            '100.0%', ''
        ]);

        const sumRow = ws.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 2 && colIdx <= 4) cell.numFmt = '#,##0';
            if (colIdx === 5) cell.alignment = { horizontal: 'center' };
        });

        applySheetStyles(ws);
        autoFitWidths(ws);

        await wb.xlsx.writeFile(filePath);
    };
