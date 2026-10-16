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
        
        // SHEET 1: Denetim Formu
        const ws1 = wb.addWorksheet('5S Denetim Formu');
        ws1.mergeCells('A1:D1');
        const t1 = ws1.getCell('A1');
        t1.value = '5S DENETİM VE DEĞERLENDİRME FORMU';
        t1.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t1.alignment = { vertical: 'middle', horizontal: 'center' };
        ws1.getRow(1).height = 40;

        const headers1 = ['Adım', 'Soru No', 'Denetim Sorusu', 'Puan (1-5)'];
        ws1.addRow(headers1);
        ws1.getRow(2).height = 25;
        ws1.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        const questions = [
            ['1. Seiri (Ayıklama)', 'Q1', 'Çalışma alanında gereksiz malzeme, alet, ekipman bulunuyor mu?', 4],
            ['1. Seiri (Ayıklama)', 'Q2', 'Raflar, masalar veya dolaplar üzerindeki eşyalar tanımlı mı?', 3],
            ['1. Seiri (Ayıklama)', 'Q3', 'Çöp, ıskarta veya fire kutuları uygun şekilde etiketlenmiş mi?', 5],
            ['1. Seiri (Ayıklama)', 'Q4', 'Kullanılmayan eski evraklar, dosyalar arşivlenmiş veya imha edilmiş mi?', 4],
            ['1. Seiri (Ayıklama)', 'Q5', 'Kişisel eşyalar çalışma alanının dışında belirlenmiş yerde mi?', 4],
            ['2. Seiton (Düzen)', 'Q6', 'Her alet ve malzemenin tanımlanmış ve işaretlenmiş bir yeri var mı?', 3],
            ['2. Seiton (Düzen)', 'Q7', 'Koridorlar, acil çıkışlar ve yangın söndürücüler açık ve erişilebilir mi?', 5],
            ['2. Seiton (Düzen)', 'Q8', 'Malzemelerin yerleşim düzeni ergonomik ve iş akışına uygun mu?', 4],
            ['2. Seiton (Düzen)', 'Q9', 'Çekmece ve dolap içleri düzenli ve etiketli mi?', 3],
            ['2. Seiton (Düzen)', 'Q10', 'Yer işaretlemeleri (bantlar/boyalar) belirgin ve yıpranmamış mı?', 3],
            ['3. Seiso (Temizlik)', 'Q11', 'Makine, ekipman ve tezgahlar temiz, yağsız ve tozsuz mu?', 4],
            ['3. Seiso (Temizlik)', 'Q12', 'Zeminler temiz, kayganlaştırıcı maddelerden arındırılmış mı?', 4],
            ['3. Seiso (Temizlik)', 'Q13', 'Temizlik ekipmanları tanımlı yerinde ve temiz olarak bulunuyor mu?', 3],
            ['3. Seiso (Temizlik)', 'Q14', 'Aydınlatma armatürleri ve pencereler temiz, yeterli ışık veriyor mu?', 5],
            ['3. Seiso (Temizlik)', 'Q15', 'Atıklar zamanında ve kurallara uygun olarak boşaltılıyor mu?', 4],
            ['4. Seiketsu (Standartlaştırma)', 'Q16', 'Temizlik ve düzen standartları (görsel yönetim talimatları) asılı mı?', 3],
            ['4. Seiketsu (Standartlaştırma)', 'Q17', 'Anormallikleri belirten görsel kontrol ve uyarı işaretleri mevcut mu?', 4],
            ['4. Seiketsu (Standartlaştırma)', 'Q18', 'Kişisel Koruyucu Donanım (KKD) kullanım alanları belirlenmiş mi?', 5],
            ['4. Seiketsu (Standartlaştırma)', 'Q19', '5S denetim sonuçları panoda güncel olarak ilan ediliyor mu?', 3],
            ['4. Seiketsu (Standartlaştırma)', 'Q20', 'Sorumluluk alanları ve 5S bölgeleri net olarak tanımlanmış mı?', 4],
            ['5. Shitsuke (Disiplin)', 'Q21', 'Çalışanlar 5S kurallarına ve standartlarına düzenli olarak uyuyor mu?', 4],
            ['5. Shitsuke (Disiplin)', 'Q22', 'Gün sonu 5S temizlik ve düzen kontrolleri aksatılmadan yapılıyor mu?', 4],
            ['5. Shitsuke (Disiplin)', 'Q23', 'Önceki denetimlerde tespit edilen aksiyonlar zamanında kapatılmış mı?', 3],
            ['5. Shitsuke (Disiplin)', 'Q24', 'Ekip üyeleri 5S iyileştirme önerileri sunuyor mu?', 4],
            ['5. Shitsuke (Disiplin)', 'Q25', '5S bilinci ve eğitimleri tüm ekip tarafından benimsenmiş mi?', 4]
        ];

        let rowCursor = 3;
        for (let sIdx = 0; sIdx < 5; sIdx++) {
            for (let q = 0; q < 5; q++) {
                const qData = questions[sIdx * 5 + q];
                ws1.addRow([qData[0], qData[1], qData[2], qData[3]]);
                ws1.getRow(rowCursor).getCell(1).alignment = { horizontal: 'center' };
                ws1.getRow(rowCursor).getCell(2).alignment = { horizontal: 'center' };
                ws1.getRow(rowCursor).getCell(4).alignment = { horizontal: 'center' };
                rowCursor++;
            }
            const startR = rowCursor - 5;
            const endR = rowCursor - 1;
            const sName = questions[sIdx * 5][0].split(' ')[1];
            ws1.addRow([
                `${sName} Ortalama`, '', '', 
                { formula: `=AVERAGE(D${startR}:D${endR})` }
            ]);
            const sumRow = ws1.getRow(rowCursor);
            sumRow.height = 20;
            sumRow.eachCell((cell) => {
                cell.fill = summaryFill;
                cell.font = summaryFont;
                cell.border = doubleBottomBorder;
            });
            sumRow.getCell(4).numFmt = '0.00';
            sumRow.getCell(4).alignment = { horizontal: 'center' };
            rowCursor++;
        }
        
        ws1.mergeCells('A3:A7');
        ws1.mergeCells('A9:A13');
        ws1.mergeCells('A15:A19');
        ws1.mergeCells('A21:A25');
        ws1.mergeCells('A27:A31');
        for(let r of [3, 9, 15, 21, 27]) {
            ws1.getRow(r).getCell(1).alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        }

        applySheetStyles(ws1);
        autoFitWidths(ws1);

        // SHEET 2: Özet & KPI
        const ws2 = wb.addWorksheet('5S Özet & KPI');
        ws2.mergeCells('A1:E1');
        const t2 = ws2.getCell('A1');
        t2.value = '5S DENETİM ÖZETİ VE KPI PANELİ';
        t2.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t2.alignment = { vertical: 'middle', horizontal: 'center' };
        ws2.getRow(1).height = 40;

        const headers2 = ['5S Adımı', 'Puan', 'Hedef', 'Min Limit', 'Durum'];
        ws2.addRow(headers2);
        ws2.getRow(2).height = 25;
        ws2.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        const sRefs = [
            ['1. Seiri (Ayıklama)', { formula: `='5S Denetim Formu'!D8` }],
            ['2. Seiton (Düzen)', { formula: `='5S Denetim Formu'!D14` }],
            ['3. Seiso (Temizlik)', { formula: `='5S Denetim Formu'!D20` }],
            ['4. Seiketsu (Standartlaştırma)', { formula: `='5S Denetim Formu'!D26` }],
            ['5. Shitsuke (Disiplin)', { formula: `='5S Denetim Formu'!D32` }]
        ];

        sRefs.forEach((ref, idx) => {
            const rNum = 3 + idx;
            ws2.addRow([
                ref[0], ref[1], 4.0, 3.0,
                { formula: `=IF(B${rNum}>=C${rNum}, "HEDEF AŞILDI", IF(B${rNum}>=D${rNum}, "LİMİTLER DAHİLİNDE", "ACİL AKSİYON GEREKLİ"))` }
            ]);
            const r = ws2.getRow(rNum);
            r.getCell(2).numFmt = '0.00';
            r.getCell(3).numFmt = '0.00';
            r.getCell(4).numFmt = '0.00';
            r.getCell(5).alignment = { horizontal: 'center' };
            r.getCell(5).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        ws2.addRow([
            'Genel 5S Skoru', 
            { formula: `=AVERAGE(B3:B7)` }, 
            4.0, 3.0,
            { formula: `=IF(B8>=C8, "BAŞARILI", IF(B8>=D8, "KABUL EDİLEBİLİR", "BAŞARISIZ"))` }
        ]);
        const avgRow = ws2.getRow(8);
        avgRow.height = 22;
        avgRow.eachCell((cell, colIdx) => {
            cell.fill = summaryFill;
            cell.font = summaryFont;
            cell.border = doubleBottomBorder;
            if (colIdx >= 2 && colIdx <= 4) cell.numFmt = '0.00';
        });
        avgRow.getCell(5).alignment = { horizontal: 'center' };

        ws2.addRow([]);
        ws2.addRow([]);
        ws2.mergeCells('A11:C11');
        ws2.getCell('A11').value = '5S YÖNETİM SÜRECİ KPI GÖSTERGELERİ';
        ws2.getCell('A11').fill = headerFill;
        ws2.getCell('A11').font = headerFont;
        ws2.getCell('A11').alignment = { horizontal: 'center' };

        ws2.addRow(['Gösterge Adı', 'Değer', 'Hedef']);
        ws2.getRow(12).eachCell(cell => { cell.fill = summaryFill; cell.font = summaryFont; });

        ws2.addRow(['Denetim Uyum Oranı %', { formula: `=B8/5` }, 0.85]);
        ws2.addRow(['Aksiyon Kapatma Oranı %', { formula: `=IF(COUNTA('Aksiyon Planı'!A3:A12)>0, COUNTIF('Aksiyon Planı'!H3:H12, "KAPATILDI")/COUNTA('Aksiyon Planı'!A3:A12), 1)` }, 0.90]);

        ws2.getRow(13).getCell(2).numFmt = '0.0%';
        ws2.getRow(13).getCell(3).numFmt = '0.0%';
        ws2.getRow(14).getCell(2).numFmt = '0.0%';
        ws2.getRow(14).getCell(3).numFmt = '0.0%';

        applySheetStyles(ws2);
        autoFitWidths(ws2);

        // SHEET 3: Aksiyon Planı
        const ws3 = wb.addWorksheet('Aksiyon Planı');
        ws3.mergeCells('A1:H1');
        const t3 = ws3.getCell('A1');
        t3.value = '5S DENETİM DÜZELTİCİ VE ÖNLEYİCİ AKSİYON TAKİBİ';
        t3.font = { name: 'Segoe UI', size: 14, bold: true, color: { argb: 'FF1F497D' } };
        t3.alignment = { vertical: 'middle', horizontal: 'center' };
        ws3.getRow(1).height = 40;

        const headers3 = [
            'Aksiyon No', 'Bulgu / İyileştirme Alanı', 'Sorumlu', 
            'Açılış Tarihi', 'Termin Tarihi', 'Kapatılma Tarihi', 'Açık Süre (Gün)', 'Aksiyon Durumu'
        ];
        ws3.addRow(headers3);
        ws3.getRow(2).height = 25;
        ws3.getRow(2).eachCell(c => { c.fill = headerFill; c.font = headerFont; c.alignment = { vertical: 'middle', horizontal: 'center' }; });

        const actionData = [
            ['ACT-01', 'Dolap içlerindeki eski kılavuzların ayıklanması', 'Hasan Demir', '2026-06-01', '2026-06-05', '2026-06-04'],
            ['ACT-02', 'Boya hattı girişine yer bantlarının çekilmesi', 'Mustafa Ak', '2026-06-01', '2026-06-10', '2026-06-08'],
            ['ACT-03', 'Temizlik dolabının düzenlenmesi ve etiketlenmesi', 'Zeynep Yurt', '2026-06-02', '2026-06-06', ''],
            ['ACT-04', 'Makine gövdesindeki yağ sızıntısının silinmesi', 'Hasan Demir', '2026-06-02', '2026-06-04', '2026-06-04'],
            ['ACT-05', '5S panosundaki eski denetim raporunun yenilenmesi', 'Merve Kurt', '2026-06-03', '2026-06-07', '']
        ];

        actionData.forEach((row, i) => {
            const rowNum = 3 + i;
            ws3.addRow([
                row[0], row[1], row[2], 
                new Date(row[3]), 
                new Date(row[4]), 
                row[5] ? new Date(row[5]) : '',
                { formula: `=IF(F${rowNum}<>"", F${rowNum}-D${rowNum}, TODAY()-D${rowNum})` },
                { formula: `=IF(F${rowNum}<>"", "KAPATILDI", IF(TODAY()>E${rowNum}, "GECİKMİŞ", "AÇIK"))` }
            ]);

            const r = ws3.getRow(rowNum);
            r.getCell(1).alignment = { horizontal: 'center' };
            r.getCell(4).numFmt = 'yyyy-mm-dd';
            r.getCell(5).numFmt = 'yyyy-mm-dd';
            r.getCell(6).numFmt = 'yyyy-mm-dd';
            r.getCell(7).numFmt = '#,##0';
            r.getCell(8).alignment = { horizontal: 'center' };
            r.getCell(8).font = { name: 'Segoe UI', size: 10, bold: true };
        });

        applySheetStyles(ws3);
        autoFitWidths(ws3);

        await wb.xlsx.writeFile(filePath);
    };
