const {
    ExcelJS,
    headerFill,
    headerFont,
    summaryFill,
    summaryFont,
    borderThin,
    doubleBottomBorder,
    applySheetStyles,
    autoFitWidths
} = require('./base');

module.exports = async (filePath) => {
    const wb = new ExcelJS.Workbook();
    
    // SHEET 1: RULA Formu
    const ws1 = wb.addWorksheet('RULA Değerlendirmesi');
    ws1.views = [{ showGridLines: true }];

    // RULA Başlık
    ws1.mergeCells('A1:F1');
    const t1 = ws1.getCell('A1');
    t1.value = 'RULA ERGONOMİK RİSK DEĞERLENDİRME FORMU (Rapid Upper Limb Assessment)';
    t1.font = { name: 'Segoe UI', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
    t1.fill = headerFill;
    t1.alignment = { vertical: 'middle', horizontal: 'center' };
    ws1.getRow(1).height = 40;

    // Bilgiler
    ws1.getCell('A3').value = 'Çalışan Adı / Görev:';
    ws1.getCell('A3').font = { name: 'Segoe UI', size: 10, bold: true };
    ws1.getCell('B3').value = 'Montaj Hattı Operatörü';

    ws1.getCell('D3').value = 'Değerlendiren:';
    ws1.getCell('D3').font = { name: 'Segoe UI', size: 10, bold: true };
    ws1.getCell('E3').value = 'Ahmet Yılmaz (İSG Uzmanı)';

    // Grup A: Kol ve Bilek Analizi
    ws1.mergeCells('A5:C5');
    const grpH1 = ws1.getCell('A5');
    grpH1.value = 'GRUP A: Üst Vücut, Ön Kol, Bilek Duruş Analizi';
    grpH1.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FF1F497D' } };
    grpH1.fill = summaryFill;

    const grpAHeaders = ['Vücut Bölümü / Parametre', 'Açıklama / Durum', 'Puan'];
    ws1.addRow(grpAHeaders);
    ws1.getRow(6).eachCell((cell, idx) => {
        cell.font = { name: 'Segoe UI', size: 10, bold: true };
        cell.border = borderThin;
        if (idx === 3) cell.alignment = { horizontal: 'center' };
    });

    const grpAData = [
        ['Üst Kol (Upper Arm)', '45°-90° Flexion (Omuz bükülü, dirsek havada)', 3],
        ['Üst Kol Modifikatörleri', 'Omuz kaldırılmış (+1)', 1],
        ['Ön Kol (Lower Arm)', '60°-100° Bükülü', 1],
        ['Ön Kol Modifikatörleri', 'Kol vücudun dışına doğru açılmış (+1)', 1],
        ['Bilek (Wrist)', '15° Bükülü / Bükülmemiş', 2],
        ['Bilek Modifikatörleri', 'Bilek merkezden sapmış (+1)', 1],
        ['Bilek Çevrimi (Wrist Twist)', 'Orta-Sınırda bükülme', 1],
        ['Kas Kullanımı (Grup A)', 'Statik duruş (>1 dk) veya Tekrarlı (>4 kez/dk) (+1)', 1],
        ['Kuvvet / Yük (Force/Load)', 'Yük < 2 kg (Aralıklı) (+0)', 0]
    ];

    grpAData.forEach(row => {
        ws1.addRow(row);
    });

    // Grup B: Boyun, Gövde ve Bacak Analizi
    ws1.mergeCells('A17:C17');
    const grpH2 = ws1.getCell('A17');
    grpH2.value = 'GRUP B: Boyun, Gövde ve Bacak Duruş Analizi';
    grpH2.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FF1F497D' } };
    grpH2.fill = summaryFill;

    ws1.addRow(grpAHeaders);
    ws1.getRow(18).eachCell((cell, idx) => {
        cell.font = { name: 'Segoe UI', size: 10, bold: true };
        cell.border = borderThin;
        if (idx === 3) cell.alignment = { horizontal: 'center' };
    });

    const grpBData = [
        ['Boyun (Neck)', '10°-20° Flexion (Baş hafif öne eğik)', 2],
        ['Boyun Modifikatörleri', 'Boyun yana bükülmüş veya döndürülmüş (+1)', 1],
        ['Gövde (Trunk)', '20°-60° Flexion (Bel bükülü)', 3],
        ['Gövde Modifikatörleri', 'Gövde yana bükülmüş (+1)', 1],
        ['Bacaklar (Legs)', 'Ayaklar iyi desteklenmiş ve dengeli (+1)', 1],
        ['Kas Kullanımı (Grup B)', 'Statik duruş (>1 dk) veya Tekrarlı (+1)', 1],
        ['Kuvvet / Yük (Force/Load)', 'Yük < 2 kg (Aralıklı) (+0)', 0]
    ];

    grpBData.forEach(row => {
        ws1.addRow(row);
    });

    // Sonuçlar ve Skor Tablosu
    ws1.mergeCells('E5:F5');
    const resH = ws1.getCell('E5');
    resH.value = 'NİHAİ RULA DEĞERLENDİRME SONUCU';
    resH.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    resH.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC00000' } };
    resH.alignment = { horizontal: 'center' };

    ws1.getCell('E6').value = 'Grup A Skor Toplamı:';
    ws1.getCell('F6').value = { formula: 'SUM(C7:C15)' };
    ws1.getCell('E7').value = 'Grup B Skor Toplamı:';
    ws1.getCell('F7').value = { formula: 'SUM(C19:C25)' };

    ws1.getCell('E9').value = 'NİHAİ RULA SKORU:';
    ws1.getCell('E9').font = { name: 'Segoe UI', size: 11, bold: true };
    ws1.getCell('F9').value = { formula: 'MIN(7, ROUND((F6+F7)/2, 0))' }; // Basitleştirilmiş formül
    ws1.getCell('F9').font = { name: 'Segoe UI', size: 12, bold: true, color: { argb: 'FFC00000' } };
    ws1.getCell('F9').alignment = { horizontal: 'center' };

    ws1.getCell('E11').value = 'Risk Seviyesi:';
    ws1.getCell('E11').font = { name: 'Segoe UI', size: 10, bold: true };
    ws1.getCell('F11').value = { formula: 'IF(F9>=7, "Çok Yüksek Risk", IF(F9>=5, "Yüksek Risk", IF(F9>=3, "Orta Risk", "Düşük Risk")))' };
    ws1.getCell('F11').font = { name: 'Segoe UI', size: 10, bold: true };
    ws1.getCell('F11').alignment = { horizontal: 'center' };

    ws1.getCell('E13').value = 'Aksiyon / Talimat:';
    ws1.getCell('E13').font = { name: 'Segoe UI', size: 10, bold: true };
    ws1.getCell('F13').value = { formula: 'IF(F9>=7, "Acil değişiklik gerekli!", IF(F9>=5, "Kısa sürede değişiklik yapılmalı", IF(F9>=3, "İnceleme ve takip gerekli", "Güvenli / Değişiklik gerekmez")))' };

    // Formatlar
    for (let r = 7; r <= 15; r++) {
        ws1.getCell(`C${r}`).alignment = { horizontal: 'center' };
    }
    for (let r = 19; r <= 25; r++) {
        ws1.getCell(`C${r}`).alignment = { horizontal: 'center' };
    }

    applySheetStyles(ws1);
    autoFitWidths(ws1);

    // SHEET 2: REBA Formu
    const ws2 = wb.addWorksheet('REBA Değerlendirmesi');
    ws2.views = [{ showGridLines: true }];

    ws2.mergeCells('A1:F1');
    const t2 = ws2.getCell('A1');
    t2.value = 'REBA ERGONOMİK RİSK DEĞERLENDİRME FORMU (Rapid Entire Body Assessment)';
    t2.font = { name: 'Segoe UI', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
    t2.fill = headerFill;
    t2.alignment = { vertical: 'middle', horizontal: 'center' };
    ws2.getRow(1).height = 40;

    ws2.getCell('A3').value = 'Çalışan Adı / Görev:';
    ws2.getCell('A3').font = { name: 'Segoe UI', size: 10, bold: true };
    ws2.getCell('B3').value = 'Lojistik Malzeme Taşıma';

    ws2.getCell('D3').value = 'Değerlendiren:';
    ws2.getCell('D3').font = { name: 'Segoe UI', size: 10, bold: true };
    ws2.getCell('E3').value = 'Ahmet Yılmaz (İSG Uzmanı)';

    // Grup A
    ws2.mergeCells('A5:C5');
    const grp2H1 = ws2.getCell('A5');
    grp2H1.value = 'GRUP A: Boyun, Gövde ve Bacak Duruş Analizi';
    grp2H1.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FF1F497D' } };
    grp2H1.fill = summaryFill;

    ws2.addRow(grpAHeaders);
    ws2.getRow(6).eachCell((cell, idx) => {
        cell.font = { name: 'Segoe UI', size: 10, bold: true };
        cell.border = borderThin;
        if (idx === 3) cell.alignment = { horizontal: 'center' };
    });

    const grp2AData = [
        ['Boyun (Neck)', '20° üzerinde flexion (bükülme)', 2],
        ['Boyun Modifikatörleri', 'Boyun yana bükülmüş veya döndürülmüş (+1)', 1],
        ['Gövde (Trunk)', '20°-60° Flexion (Eğilme)', 3],
        ['Gövde Modifikatörleri', 'Gövde yana bükülmüş (+1)', 1],
        ['Bacaklar (Legs)', 'Tek bacak üzerinde duruş veya dengesiz (+2)', 2],
        ['Bacak Modifikatörleri', 'Dizler 30°-60° bükülü (+1)', 1],
        ['Kuvvet / Yük (Force/Load)', 'Yük 5 - 10 kg arası (+1)', 1]
    ];

    grp2AData.forEach(row => {
        ws2.addRow(row);
    });

    // Grup B
    ws2.mergeCells('A15:C15');
    const grp2H2 = ws2.getCell('A15');
    grp2H2.value = 'GRUP B: Üst Kol, Ön Kol ve Bilek Duruş Analizi';
    grp2H2.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FF1F497D' } };
    grp2H2.fill = summaryFill;

    ws2.addRow(grpAHeaders);
    ws2.getRow(16).eachCell((cell, idx) => {
        cell.font = { name: 'Segoe UI', size: 10, bold: true };
        cell.border = borderThin;
        if (idx === 3) cell.alignment = { horizontal: 'center' };
    });

    const grp2BData = [
        ['Üst Kol (Upper Arm)', '20°-45° Flexion / Extension', 2],
        ['Üst Kol Modifikatörleri', 'Omuz kaldırılmış (+1)', 1],
        ['Ön Kol (Lower Arm)', '60°-100° Bükülü', 1],
        ['Bilek (Wrist)', '15° üzerinde bükülü', 2],
        ['Bilek Modifikatörleri', 'Bilek yana bükülmüş veya sapmış (+1)', 1],
        ['Kavrama (Coupling)', 'Güvenli ama ideal olmayan kavrama (+1)', 1],
        ['Kas Kullanımı (Activity Score)', 'Tekrarlı veya statik kas kullanımı (+1)', 1]
    ];

    grp2BData.forEach(row => {
        ws2.addRow(row);
    });

    // Nihai Sonuç
    ws2.mergeCells('E5:F5');
    const resH2 = ws2.getCell('E5');
    resH2.value = 'NİHAİ REBA DEĞERLENDİRME SONUCU';
    resH2.font = { name: 'Segoe UI', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    resH2.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC00000' } };
    resH2.alignment = { horizontal: 'center' };

    ws2.getCell('E6').value = 'Grup A Skor Toplamı:';
    ws2.getCell('F6').value = { formula: 'SUM(C7:C13)' };
    ws2.getCell('E7').value = 'Grup B Skor Toplamı:';
    ws2.getCell('F7').value = { formula: 'SUM(C17:C23)' };

    ws2.getCell('E9').value = 'NİHAİ REBA SKORU:';
    ws2.getCell('E9').font = { name: 'Segoe UI', size: 11, bold: true };
    ws2.getCell('F9').value = { formula: 'MIN(15, F6+F7)' }; // Basitleştirilmiş formül
    ws2.getCell('F9').font = { name: 'Segoe UI', size: 12, bold: true, color: { argb: 'FFC00000' } };
    ws2.getCell('F9').alignment = { horizontal: 'center' };

    ws2.getCell('E11').value = 'Risk Seviyesi:';
    ws2.getCell('E11').font = { name: 'Segoe UI', size: 10, bold: true };
    ws2.getCell('F11').value = { formula: 'IF(F9>=11, "Çok Yüksek Risk", IF(F9>=8, "Yüksek Risk", IF(F9>=4, "Orta Risk", IF(F9>=2, "Düşük Risk", "İhmal Edilebilir"))))' };
    ws2.getCell('F11').font = { name: 'Segoe UI', size: 10, bold: true };
    ws2.getCell('F11').alignment = { horizontal: 'center' };

    ws2.getCell('E13').value = 'Aksiyon / Talimat:';
    ws2.getCell('E13').font = { name: 'Segoe UI', size: 10, bold: true };
    ws2.getCell('F13').value = { formula: 'IF(F9>=11, "Hemen müdahale edilmelidir!", IF(F9>=8, "Kısa sürede değişiklik gerekli", IF(F9>=4, "İnceleme ve müdahale gerekli", IF(F9>=2, "Müdahale gerekebilir", "Müdahale gerekmez"))))' };

    // Formatlar
    for (let r = 7; r <= 13; r++) {
        ws2.getCell(`C${r}`).alignment = { horizontal: 'center' };
    }
    for (let r = 17; r <= 23; r++) {
        ws2.getCell(`C${r}`).alignment = { horizontal: 'center' };
    }

    applySheetStyles(ws2);
    autoFitWidths(ws2);

    await wb.xlsx.writeFile(filePath);
};
