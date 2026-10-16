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
        const ws = wb.addWorksheet('ROP Hesaplama');
        
        ws.mergeCells('A1:J1');
        const tCell = ws.getCell('A1');
        tCell.value = 'İSTATİSTİKSEL GÜVENLİ STOK VE YENİDEN SİPARİŞ NOKTASI (ROP) PLANLAMA';
        tCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        tCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Malzeme Kodu', 'Malzeme Tanımı', 'Ort. Günlük Talep (d)', 'Talep Sapması (σd)', 
            'Tedarik Süresi (L - Gün)', 'Hedef Servis Oranı %', 'Servis Faktörü (Z)', 'Emniyet Stoku (SS)', 
            'Yeniden Sipariş Noktası (ROP)', 'Maksimum Stok Limiti'
        ];
        ws.addRow(headers);
        ws.getRow(2).height = 25;
        ws.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true }; });

        const data = [
            ['R-101', 'M5 Paslanmaz Somun', 500, 45, 5, 0.95],
            ['R-102', '10k Ohm Direnç Seti', 1200, 150, 10, 0.99],
            ['R-103', 'Rulman Yatak Kovanı', 50, 8, 15, 0.95],
            ['R-104', 'Lityum Polimer Pil', 180, 25, 20, 0.98],
            ['R-105', 'ABS Lazer Filament 1kg', 30, 4, 3, 0.90]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5],
                { formula: `=NORM.S.TERS(F${rowNum})` },
                { formula: `=G${rowNum}*KAREKÖK(E${rowNum})*D${rowNum}` },
                { formula: `=C${rowNum}*E${rowNum}+H${rowNum}` },
                { formula: `=(C${rowNum}*E${rowNum}+H${rowNum})*1.8` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0.0';
            r.getCell(5).numFmt = '#,##0';
            r.getCell(6).numFmt = '0.0%';
            r.getCell(7).numFmt = '0.00';
            r.getCell(8).numFmt = '#,##0';
            r.getCell(9).numFmt = '#,##0';
            r.getCell(9).font = { name: 'Segoe UI', size: 10, bold: true };
            r.getCell(10).numFmt = '#,##0';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);

        await wb.xlsx.writeFile(filePath);
    };
