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
        
        // SHEET 1: Otonom Bakım Kartı
        const ws1 = wb.addWorksheet('Otonom Bakım Kontrol Çizelgesi');
        ws1.mergeCells('A1:K1');
        const t1 = ws1.getCell('A1');
        t1.value = 'EKİPMAN OTONOM BAKIM (TPM) GÜNLÜK KONTROL FORMU';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = [
            'Kontrol Adımı', 'Kontrol Noktası', 'Yöntem / Araç', 'Kriter / Standart', 
            'Sıklık', 'Pazartesi', 'Salı', 'Çarşamba', 'Perşembe', 'Cuma', 'Başarı Oranı %'
        ];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const tasks = [
            ['1. Temizlik', 'CNC Ayna ve Talaş Haznesi', 'Fırça ve Hava Tabancası', 'Talaş ve yağ kalıntısı olmayacak', 'Her Vardiya', 1, 1, 1, 1, 1],
            ['2. Yağlama', 'Lineer Raylar ve Vidalı Mil', 'Manuel Yağlama Pompası', 'Kılavuz raylar ince yağ filmi ile kaplı olacak', 'Günlük', 1, 0, 1, 1, 0],
            ['3. Sıkma', 'Fikstür Bağlantı Civataları', 'Tork Anahtarı', 'Civatalar gevşek olmayacak (12 Nm)', 'Haftalık', 1, 1, 1, 1, 1],
            ['4. Kontrol', 'Hidrolik Basınç Göstergesi', 'Gözle Kontrol (Manometre)', 'Yeşil bölgede (50-60 Bar) olacak', 'Günlük', 1, 1, 0, 1, 1],
            ['5. Kontrol', 'Soğutma Sıvısı Refraktometre', 'Refraktometre', 'Konsantrasyon %6 ile %8 arasında olacak', 'Haftalık', 0, 1, 1, 1, 1]
        ];

        tasks.forEach((row, i) => {
            const rowNum = 3 + i;
            ws1.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8], row[9],
                { formula: `=COUNTIF(F${rowNum}:J${rowNum}, 1)/COUNTA(F${rowNum}:J${rowNum})` }
            ]);

            const r = ws1.getRow(rowNum);
            r.getCell(6).alignment = { horizontal: 'center' };
            r.getCell(7).alignment = { horizontal: 'center' };
            r.getCell(8).alignment = { horizontal: 'center' };
            r.getCell(9).alignment = { horizontal: 'center' };
            r.getCell(10).alignment = { horizontal: 'center' };
            r.getCell(11).numFmt = '0.0%';
            r.getCell(11).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        const sumRowNum = 3 + tasks.length;
        ws1.addRow([
            'Genel Ortalama Başarı', '', '', '', '',
            { formula: `=AVERAGE(F3:F${sumRowNum-1})` },
            { formula: `=AVERAGE(G3:G${sumRowNum-1})` },
            { formula: `=AVERAGE(H3:H${sumRowNum-1})` },
            { formula: `=AVERAGE(I3:I${sumRowNum-1})` },
            { formula: `=AVERAGE(J3:J${sumRowNum-1})` },
            { formula: `=AVERAGE(K3:K${sumRowNum-1})` }
        ]);

        const sumRow = ws1.getRow(sumRowNum);
        sumRow.height = 22;
        sumRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 6 && colIdx <= 11) {
                cell.numFmt = '0.0%';
                cell.alignment = { horizontal: 'center' };
            }
        });

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Bakım Rapor ve KPI
        const ws2 = wb.addWorksheet('Bakım Rapor ve KPI');
        ws2.mergeCells('A1:C1');
        const t2 = ws2.getCell('A1');
        t2.value = 'TPM OTONOM BAKIM ANALİZ DASHBOARD';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['Gösterge / KPI', 'Hesaplanan Puan', 'Açıklama'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws2.addRow(['Toplam Planlanan Kontrol Sayısı', { formula: `=COUNTA('Otonom Bakım Kontrol Çizelgesi'!A3:A7)*5` }, 'Haftalık toplam kontrol görevi sayısı']);
        ws2.addRow(['Gerçekleşen Başarılı Kontroller', { formula: `=COUNTIF('Otonom Bakım Kontrol Çizelgesi'!F3:J7, 1)` }, 'Tamamlanan başarılı otonom kontrol sayısı']);
        ws2.addRow(['Genel Otonom Bakım Skoru %', { formula: `=B4/B3` }, 'Otonom bakım görevleri tamamlama oranı']);
        ws2.addRow(['Açık Emniyet & Kalite Aksiyonları', 2, 'Otonom kontrollerde tespit edilen ve bakım ekibine iletilen açık işler']);

        ws2.getRow(3).getCell(2).numFmt = '#,##0';
        ws2.getRow(4).getCell(2).numFmt = '#,##0';
        ws2.getRow(5).getCell(2).numFmt = '0.0%';
        ws2.getRow(5).getCell(2).font = { name: 'Segoe UI', size: 10, bold: true };
        ws2.getRow(6).getCell(2).numFmt = '#,##0';

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
