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
        
        // SHEET 1: Balanced Scorecard
        const ws1 = wb.addWorksheet('Balanced Scorecard (BSC)');
        ws1.mergeCells('A1:G1');
        const t1 = ws1.getCell('A1');
        t1.value = 'KURUMSAL DENGELİ HEDEF KARTI (BALANCED SCORECARD) PERFORMANS PLANI';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = [
            'Perspektif', 'KPI Gösterge Adı', 'Ağırlık %', 'Mevcut Değer', 
            'Hedef Değer', 'Gerçekleşen Skor (10 Puan Üzerinden)', 'Ağırlıklı Performans Skoru'
        ];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const bscData = [
            ['Finansal Perspektif', 'Brüt Kâr Marjı %', 0.10, 0.22, 0.25, 8.5],
            ['Finansal Perspektif', 'Yıllık Ciro Büyümesi %', 0.15, 0.18, 0.20, 9.0],
            ['Müşteri Perspektifi', 'Müşteri Memnuniyet Skoru (CSAT)', 0.15, 0.82, 0.85, 8.0],
            ['Müşteri Perspektifi', 'Yeni Müşteri Kazanım Adeti', 0.10, 120, 150, 7.5],
            ['İç Prosesler Perspektifi', 'OEE (Ekipman Etkinliği)', 0.15, 0.76, 0.85, 7.0],
            ['İç Prosesler Perspektifi', 'Iskarta & Fire Oranı %', 0.10, 0.032, 0.020, 6.0],
            ['Öğrenme & Gelişim', 'Çalışan Başına Yıllık Eğitim Saati', 0.15, 24, 30, 8.0],
            ['Öğrenme & Gelişim', 'Kaizen Öneri Katılım Oranı %', 0.10, 0.65, 0.80, 7.0]
        ];

        bscData.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5],
                { formula: `=C${rowNum}*F${rowNum}` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(3).numFmt = '0.0%';
            if (row[1].includes('%') || row[1].includes('Oranı')) {
                r.getCell(4).numFmt = '0.0%';
                r.getCell(5).numFmt = '0.0%';
            } else {
                r.getCell(4).numFmt = '#,##0.0';
                r.getCell(5).numFmt = '#,##0.0';
            }
            r.getCell(6).numFmt = '0.0';
            r.getCell(7).numFmt = '0.00';
            r.getCell(7).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 11;
        ws1.addRow([
            'Genel Toplam / Ağırlıklı BSC Skoru', '',
            { formula: `=SUM(C3:C10)` }, '', '',
            { formula: `=AVERAGE(F3:F10)` },
            { formula: `=SUM(G3:G10)` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx === 3) cell.numFmt = '0.0%';
            if (colIdx === 6) cell.numFmt = '0.0';
            if (colIdx === 7) {
                cell.numFmt = '0.00';
                cell.alignment = { horizontal: 'center' };
            }
        });

        ws1.mergeCells('A3:A4');
        ws1.mergeCells('A5:A6');
        ws1.mergeCells('A7:A8');
        ws1.mergeCells('A9:A10');
        for (let r of [3, 5, 7, 9]) {
            ws1.getRow(r).getCell(1).alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        }

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Perspektif Özet
        const ws2 = wb.addWorksheet('Perspektif Performans Özeti');
        ws2.mergeCells('A1:D1');
        const t2 = ws2.getCell('A1');
        t2.value = 'DEĞER AKIŞ BALANCED SCORECARD ÖZET GÖSTERGELERİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['BSC Perspektifi', 'Ağırlık Toplamı %', 'Ortalama Gerçekleşme Skoru', 'Ağırlıklı Perspektif Skoru'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Finansal Perspektif', { formula: `=SUM('Balanced Scorecard (BSC)'!C3:C4)` }, { formula: `=AVERAGE('Balanced Scorecard (BSC)'!F3:F4)` }, { formula: `=SUM('Balanced Scorecard (BSC)'!G3:G4)` }]);
        ws2.addRow(['Müşteri Perspektifi', { formula: `=SUM('Balanced Scorecard (BSC)'!C5:C6)` }, { formula: `=AVERAGE('Balanced Scorecard (BSC)'!F5:F6)` }, { formula: `=SUM('Balanced Scorecard (BSC)'!G5:G6)` }]);
        ws2.addRow(['İç Prosesler Perspektifi', { formula: `=SUM('Balanced Scorecard (BSC)'!C7:C8)` }, { formula: `=AVERAGE('Balanced Scorecard (BSC)'!F7:F8)` }, { formula: `=SUM('Balanced Scorecard (BSC)'!G7:G8)` }]);
        ws2.addRow(['Öğrenme & Gelişim', { formula: `=SUM('Balanced Scorecard (BSC)'!C9:C10)` }, { formula: `=AVERAGE('Balanced Scorecard (BSC)'!F9:F10)` }, { formula: `=SUM('Balanced Scorecard (BSC)'!G9:G10)` }]);

        for (let rn = 3; rn <= 6; rn++) {
            const r = ws2.getRow(rn);
            r.getCell(2).numFmt = '0.0%';
            r.getCell(3).numFmt = '0.0';
            r.getCell(4).numFmt = '0.00';
            r.getCell(4).font = { name: 'Segoe UI', size: 10, bold: true };
        }

        const sumRowNum2 = 7;
        ws2.addRow([
            'Genel Toplam',
            { formula: `=SUM(B3:B6)` },
            { formula: `=AVERAGE(C3:C6)` },
            { formula: `=SUM(D3:D6)` }
        ]);
        const sumRow2 = ws2.getRow(sumRowNum2);
        sumRow2.height = 22;
        sumRow2.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx === 2) cell.numFmt = '0.0%';
            if (colIdx === 3) cell.numFmt = '0.0';
            if (colIdx === 4) cell.numFmt = '0.00';
        });

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
