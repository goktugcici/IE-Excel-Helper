// IE-Excel Pro v2.0 — Excel Hata Kodları Veritabanı
const errorCodesData = [
    {
        badgeTr: "#YOK",
        badgeEn: "#N/A",
        titleTr: "Bulunamadı Hatası",
        titleEn: "Not Available Error",
        descTr: "Arama fonksiyonları (DÜŞEYARA, ÇAPRAZARA vb.) aranan değeri tabloda bulamadığında oluşur.",
        descEn: "Occurs when lookup functions (VLOOKUP, XLOOKUP, etc.) cannot find the searched value in the table.",
        solutionTr: [
            "Aranan değerin yazımını kontrol edin (boşluklar veya tip uyumsuzluğu: sayı vs metin).",
            "Hatayı gizlemek veya varsayılan değer atamak için <strong>EĞERHATA (IFERROR)</strong> içine alın:<br><code class=\"formula-code block\">=EĞERHATA(DÜŞEYARA(A2; B2:D10; 2; YANLIŞ); \"Yok\")</code>"
        ],
        solutionEn: [
            "Check the spelling of the lookup value (spaces or type mismatch: text vs number).",
            "Wrap inside <strong>IFERROR</strong> to hide the error or assign a default value:<br><code class=\"formula-code block\">=IFERROR(VLOOKUP(A2, B2:D10, 2, FALSE), \"Not Found\")</code>"
        ]
    },
    {
        badgeTr: "#DEĞER!",
        badgeEn: "#VALUE!",
        titleTr: "Yanlış Veri Tipi Hatası",
        titleEn: "Value Type Error",
        descTr: "Formüle yanlış veri tipi (örneğin matematiksel toplama yaparken hücrede metin bulunması) gönderildiğinde oluşur.",
        descEn: "Occurs when an incorrect data type is passed to a formula (e.g., performing math on text cells).",
        solutionTr: [
            "İşlem yaptığınız hücrelerin sayı formatında olduğundan emin olun. Hücrelerin başında görünmeyen tek tırnak (<code>'</code>) varsa Excel bunu metin algılar.",
            "Metinleri sayıya çevirmek için <code>SAYIYAÇEVİR (VALUE)</code> formülünü kullanabilirsiniz."
        ],
        solutionEn: [
            "Ensure the cells you are operating on are formatted as numbers. A leading hidden single quote (<code>'</code>) causes Excel to treat it as text.",
            "Use the <code>VALUE</code> formula to convert text representations of numbers into actual numbers."
        ]
    },
    {
        badgeTr: "#BAŞV!",
        badgeEn: "#REF!",
        titleTr: "Geçersiz Başvuru Hatası",
        titleEn: "Reference Error",
        descTr: "Formülün başvurduğu satır, sütun veya sayfa silindiğinde ya da DÜŞEYARA'da olmayan bir sütun indis numarası yazıldığında oluşur.",
        descEn: "Occurs when a cell reference is deleted or becomes invalid, or when VLOOKUP refers to a column index that is out of bounds.",
        solutionTr: [
            "En son yaptığınız sütun/satır silme işlemini geri alın (Ctrl + Z).",
            "DÜŞEYARA formülünüzdeki sütun indis numarasını arama tablosunun genişliğiyle karşılaştırın. Örneğin tablo A:C arasındayken 4. sütunu isteyemezsiniz."
        ],
        solutionEn: [
            "Undo your last column or row deletion (Ctrl + Z).",
            "Compare the column index number in your VLOOKUP formula with the actual size of the range. For example, if range is A:C, you cannot request column 4."
        ]
    },
    {
        badgeTr: "#SAYI/0!",
        badgeEn: "#DIV/0!",
        titleTr: "Sıfıra Bölme Hatası",
        titleEn: "Division by Zero Error",
        descTr: "Formül içinde bir sayıyı 0'a bölmeye çalıştığınızda oluşur. (Örn: Veri gelmediği için boş kalan hücreye bölünmesi).",
        descEn: "Occurs when a formula attempts to divide a number by zero or by an empty cell.",
        solutionTr: [
            "Bölen hücrenin boş veya sıfır olup olmadığını EĞER ile kontrol edin:<br><code class=\"formula-code block\">=EĞER(B2=0; 0; A2/B2)</code>"
        ],
        solutionEn: [
            "Check if the divisor is zero or empty using an IF formula:<br><code class=\"formula-code block\">=IF(B2=0, 0, A2/B2)</code>"
        ]
    },
    {
        badgeTr: "#AD?",
        badgeEn: "#NAME?",
        titleTr: "Tanımsız İsim Hatası",
        titleEn: "Name Error",
        descTr: "Formül ismi yanlış yazıldığında ya da metinsel bir ifade tırnak içine alınmadığında oluşur.",
        descEn: "Occurs when a formula name is misspelled or when text is not enclosed in double quotes.",
        solutionTr: [
            "Türkçe ve İngilizce Excel farkına dikkat edin. Türkçe Excel'de <code>SUM</code> yazarsanız bu hatayı alırsınız (<code>TOPLA</code> yazmalısınız).",
            "Arama kutusundaki metinlerin çift tırnak (<code>\"...\"</code>) içinde yazıldığını doğrulayın."
        ],
        solutionEn: [
            "Pay attention to the difference between TR and EN Excel. Writing <code>TOPLA</code> in English Excel returns #NAME? (use <code>SUM</code>).",
            "Verify that text values inside formulas are wrapped in double quotes (<code>\"...\"</code>)."
        ]
    },
    {
        badgeTr: "### Hatası",
        badgeEn: "### Error",
        titleTr: "Hücre Genişliği Yetersiz",
        titleEn: "Insufficient Column Width",
        descTr: "Hücrede gösterilmek istenen sayısal değer veya tarih, hücrenin sütun genişliğinden daha uzun olduğunda ortaya çıkar.",
        descEn: "Occurs when the column is not wide enough to display the number, date, or time value.",
        solutionTr: [
            "Hatalı sütunun sağ üst köşesindeki çizgiye çift tıklayarak sütunu otomatik genişletin (Auto-fit).",
            "Hücredeki verinin yazı boyutunu küçültün."
        ],
        solutionEn: [
            "Double-click the boundary on the right side of the column heading to automatically fit the width.",
            "Reduce the font size of the text/number in the cell."
        ]
    }
];
