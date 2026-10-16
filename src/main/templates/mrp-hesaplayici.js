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
        
        // SHEET 1: Malzeme Kartı & Ürün Ağacı (BOM)
        const ws1 = wb.addWorksheet('BOM & Stok Bilgileri');
        ws1.mergeCells('A1:E1');
        const t1 = ws1.getCell('A1');
        t1.value = 'ÜRÜN AĞACI (BOM) VE BAŞLANGIÇ STOK KARTLARI';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = ['Bileşen Kodu', 'Bileşen Tanımı', 'Birim İhtiyaç (Katsayı)', 'Teslim Süresi (Hafta)', 'Başlangıç Stok'];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        ws1.addRow(['M-101', 'Ana Metal Gövde', 1, 1, 200]);
        ws1.addRow(['M-102', 'Destek Braketi', 2, 2, 400]);
        ws1.addRow(['M-103', 'Hassas Sabitleme Civatası', 4, 1, 1000]);
        ws1.addRow(['M-104', 'Akıllı Sensör Kartı', 1, 3, 150]);
        ws1.addRow(['M-105', 'Koruyucu Plastik Kapak', 1, 1, 300]);

        ws1.getRow(3).getCell(5).numFmt = '#,##0';
        ws1.getRow(4).getCell(5).numFmt = '#,##0';
        ws1.getRow(5).getCell(5).numFmt = '#,##0';
        ws1.getRow(6).getCell(5).numFmt = '#,##0';
        ws1.getRow(7).getCell(5).numFmt = '#,##0';

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: MRP Hesaplama Tablosu
        const ws2 = wb.addWorksheet('MRP Planlama Tablosu');
        ws2.mergeCells('A1:G1');
        const t2 = ws2.getCell('A1');
        t2.value = 'MALZEME İHTİYAÇ PLANLAMA (MRP) HESAP TABLOSU';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = [
            'Dönem / Hafta', 'Brüt İhtiyaç', 'Kabul Edilen Siparişler', 
            'Net İhtiyaç', 'Planlanan Sipariş Kabulü', 'Eldeki Stok (PAB)', 'Planlanan Sipariş Açma'
        ];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        // Hafta 0 (Başlangıç)
        ws2.addRow(['Hafta 0', '', '', '', '', { formula: `='BOM & Stok Bilgileri'!E3` }, '']);
        ws2.getRow(3).getCell(6).font = { name: 'Segoe UI', size: 10, bold: true };
        ws2.getRow(3).getCell(6).alignment = { horizontal: 'center' };

        const weeklyDemands = [120, 180, 150, 250, 190, 300, 220, 260];
        const scheduledReceipts = [0, 50, 0, 0, 100, 0, 0, 0];

        weeklyDemands.forEach((demand, i) => {
            const rowNum = 4 + i;
            ws2.addRow([
                `Hafta ${i+1}`,
                demand,
                scheduledReceipts[i],
                { formula: `=IF((F${rowNum-1}+C${rowNum}-B${rowNum})<0, -(F${rowNum-1}+C${rowNum}-B${rowNum}), 0)` },
                { formula: `=IF(D${rowNum}>0, ROUNDUP(D${rowNum}/150, 0)*150, 0)` },
                { formula: `=F${rowNum-1}+C${rowNum}-B${rowNum}+E${rowNum}` },
                i < weeklyDemands.length - 1 ? { formula: `=E${rowNum+1}` } : 0
            ]);

            const r = ws2.getRow(rowNum);
            r.getCell(2).numFmt = '#,##0';
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = '#,##0';
            r.getCell(6).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(7).numFmt = '#,##0';
        });

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        await wb.xlsx.writeFile(filePath);
    };
