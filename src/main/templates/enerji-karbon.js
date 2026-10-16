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
        const ws = wb.addWorksheet('Enerji ve Karbon Ayakizi');

        ws.mergeCells('A1:J1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'FABRİKA AYLIK ENERJİ TÜKETİMİ VE EMİSYON (CO2) TAKİP PANELİ';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF404040' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = [
            'Dönem / Ay', 'Üretim (Adet)', 'Elektrik (kWh)', 'Doğalgaz (m3)', 
            'Elektrik Maliyet (TL)', 'Doğalgaz Maliyet (TL)', 'Karbon Ayakizi (kg CO2)', 
            'Enerji Yoğunluğu (kWh/Ad)', 'Birim Enerji Maliyeti (TL/Ad)', 'Emisyon Oranı (kg CO2/Ad)'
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
            ['Ocak', 12000, 85000, 15000, 255000, 180000],
            ['Şubat', 11500, 82000, 14500, 246000, 174000],
            ['Mart', 13000, 90000, 16000, 270000, 192000],
            ['Nisan', 14500, 95000, 13000, 285000, 156000],
            ['Mayıs', 15000, 98000, 11000, 294000, 132000]
        ];

        data.forEach((row, i) => {
            const rowNum = 3 + i;
            ws.addRow([
                row[0], row[1], row[2], row[3], row[4], row[5],
                { formula: `=(C${rowNum}*0.45)+(D${rowNum}*1.9)` },
                { formula: `=IF(B${rowNum}>0, C${rowNum}/B${rowNum}, 0)` },
                { formula: `=IF(B${rowNum}>0, (E${rowNum}+F${rowNum})/B${rowNum}, 0)` },
                { formula: `=IF(B${rowNum}>0, G${rowNum}/B${rowNum}, 0)` }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(2).numFmt = '#,##0';
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0';
            r.getCell(5).numFmt = '#,##0 TL';
            r.getCell(6).numFmt = '#,##0 TL';
            r.getCell(7).numFmt = '#,##0.0';
            r.getCell(8).numFmt = '0.00';
            r.getCell(9).numFmt = '#,##0.00 TL';
            r.getCell(10).numFmt = '0.00';
        });

        applySheetStyles(ws);
        autoFitWidths(ws);
        await wb.xlsx.writeFile(filePath);
    };
