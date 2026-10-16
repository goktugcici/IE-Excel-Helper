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
        const ws = wb.addWorksheet('Şirket Performans Dashboard');

        ws.mergeCells('A1:E1');
        const titleCell = ws.getCell('A1');
        titleCell.value = 'OPERASYONEL VE STRATEJİK HEDEFLER (KPI) DASHBOARD';
        titleCell.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
        ws.getRow(1).height = 40;

        const headers = ['KPI Kodu', 'KPI Gösterge Adı', 'Mevcut Durum', 'Hedef Değer', 'Durum Durumu'];
        ws.addRow(headers);
        const headerRow = ws.getRow(2);
        headerRow.height = 25;
        headerRow.eachCell((cell) => {
            cell.fill = headerFill;
            cell.font = headerFont;
            cell.alignment = { vertical: 'middle', horizontal: 'center' };
        });

        const kpiData = [
            ['KPI-001', 'Toplam Ekipman Etkinliği (OEE)', 0.765, 0.850],
            ['KPI-002', 'İlk Seferde Doğru Oranı (FPY)', 0.942, 0.960],
            ['KPI-003', 'Ortalama Arıza Arası Süre (MTBF - Saat)', 120, 150],
            ['KPI-004', 'Ortalama Onarım Süresi (MTTR - Saat)', 2.5, 2.0],
            ['KPI-005', 'Iskarta & Hurda Oranı %', 0.032, 0.020],
            ['KPI-006', 'Zamanında ve Eksiksiz Teslimat (OTIF)', 0.910, 0.950],
            ['KPI-007', 'Çalışan Memnuniyet Skoru (eNPS)', 0.78, 0.80]
        ];

        kpiData.forEach((row, i) => {
            const rowNum = 3 + i;
            let formula = '';
            if (row[0] === 'KPI-004' || row[0] === 'KPI-005') {
                formula = `=IF(C${rowNum}<=D${rowNum}, "HEDEF ULAŞILDI", "AŞIM VAR")`;
            } else {
                formula = `=IF(C${rowNum}>=D${rowNum}, "HEDEF ULAŞILDI", "HEDEFE ULAŞILMADI")`;
            }

            ws.addRow([
                row[0], row[1], row[2], row[3],
                { formula: formula }
            ]);

            const r = ws.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            if (row[0] === 'KPI-001' || row[0] === 'KPI-002' || row[0] === 'KPI-005' || row[0] === 'KPI-006' || row[0] === 'KPI-007') {
                r.getCell(3).numFmt = '0.0%';
                r.getCell(4).numFmt = '0.0%';
            } else {
                r.getCell(3).numFmt = '0.0';
                r.getCell(4).numFmt = '0.0';
            }
            r.getCell(5).alignment = { horizontal: 'center' };
            r.getCell(5).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        applySheetStyles(ws);
        autoFitWidths(ws);

        const ws2 = wb.addWorksheet('Stok Kontrol & EOQ Optimizasyonu');
        ws2.mergeCells('A1:I1');
        const titleCell2 = ws2.getCell('A1');
        titleCell2.value = 'EKONOMİK SİPARİŞ MİKTARI (EOQ) VE STOK OPTİMİZASYON MODELİ';
        titleCell2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        titleCell2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = [
            'Malzeme Kodu', 'Malzeme Tanımı', 'Yıllık Talep (D - Adet)', 'Sipariş Verme Maliyeti (S - TL)', 
            'Yıllık Elde Tutma (H - TL/Adet)', 'Optimum Sipariş (Q*)', 'Ortalama Stok (Q*/2)', 
            'Yıllık Sipariş Sayısı (N)', 'Yıllık Toplam Maliyet (TL)'
        ];

        ws2.addRow(headers2);
        const headerRow2 = ws2.getRow(2);
        headerRow2.height = 25;
        headerRow2.eachCell((cell) => {
            cell.fill = headerFill;
            cell.font = headerFont;
            cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        });

        const stockData = [
            ['M-101', 'M12 Somun Çeliği', 15000, 250, 4.5],
            ['M-102', 'CNC Kesici Elmas Uç', 1200, 450, 25.0],
            ['M-103', 'Rulman Yatağı L-50', 5000, 180, 15.0],
            ['M-104', 'Lojistik Taşıma Paleti', 8000, 120, 8.0],
            ['M-105', 'Endüstriyel Gres Yağı (Varil)', 150, 150, 45.0]
        ];

        stockData.forEach((row, i) => {
            const rowNum = 3 + i;
            ws2.addRow([
                row[0], row[1], row[2], row[3], row[4],
                { formula: `=IF(E${rowNum}>0, SQRT(2*C${rowNum}*D${rowNum}/E${rowNum}), 0)` },
                { formula: `=F${rowNum}/2` },
                { formula: `=IF(F${rowNum}>0, C${rowNum}/F${rowNum}, 0)` },
                { formula: `=IF(F${rowNum}>0, ((C${rowNum}/F${rowNum})*D${rowNum})+((F${rowNum}/2)*E${rowNum}), 0)` }
            ]);

            const r = ws2.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(3).numFmt = '#,##0';
            r.getCell(4).numFmt = '#,##0 TL';
            r.getCell(5).numFmt = '#,##0.0 TL';
            r.getCell(6).numFmt = '#,##0';
            r.getCell(7).numFmt = '#,##0.0';
            r.getCell(8).numFmt = '#,##0.0';
            r.getCell(9).numFmt = '#,##0 TL';
        });

        applySheetStyles(ws2);
        autoFitWidths(ws2);
        await wb.xlsx.writeFile(filePath);
    };
