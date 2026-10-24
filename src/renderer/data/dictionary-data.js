// IE-Excel Pro v2.0 — Formül Sözlüğü Verisi
const dictionaryData = [
    {
        tr: "DÜŞEYARA",
        en: "VLOOKUP",
        category: "search",
        desc: "Bir tablonun ilk sütununda belirli bir değeri arar ve o değerin bulunduğu satırdaki başka bir sütundan veri çeker. Mühendislerin malzeme, ürün kodu veya çalışan bilgilerini eşleştirmek için en çok kullandığı formüldür.",
        syntaxTr: "DÜŞEYARA(aranan_değer; tablo_dizisi; sütun_indis_sayısı; [aralık_bak])",
        syntaxEn: "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])",
        exampleTr: "=DÜŞEYARA(\"U-103\"; A2:D5; 3; YANLIŞ)",
        exampleEn: "=VLOOKUP(\"U-103\", A2:D5, 3, FALSE)"
    },
    {
        tr: "ÇAPRAZARA",
        en: "XLOOKUP",
        category: "search",
        desc: "DÜŞEYARA'nın tüm kısıtlamalarını kaldıran yeni nesil arama fonksiyonudur. Sola doğru arama yapabilir, varsayılan olarak tam eşleşme arar ve hata durumunda döndürülecek değeri kendi içinde tanımlayabilir.",
        syntaxTr: "ÇAPRAZARA(aranan_değer; arama_dizisi; döndürülen_dizi; [bulunamıyorsa]; [eşleştirme_modu])",
        syntaxEn: "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode])",
        exampleTr: "=ÇAPRAZARA(\"U-103\"; A2:A5; C2:C5; \"Bulunamadı\"; 0)",
        exampleEn: "=XLOOKUP(\"U-103\", A2:A5, C2:C5, \"Bulunamadı\", 0)"
    },
    {
        tr: "EĞER",
        en: "IF",
        category: "logical",
        desc: "Belirtilen koşul doğruysa bir değer, yanlışsa başka bir değer döndürür. Karar ağaçları ve performans sınır kontrolleri (Örn: Kalite Kontrol Geçti/Kaldı) için temel yapı taşıdır.",
        syntaxTr: "EĞER(mantıksal_sınama; eğer_doğruysa_değer; eğer_yanlışsa_değer)",
        syntaxEn: "IF(logical_test, value_if_true, value_if_false)",
        exampleTr: "=EĞER(B2>=85; \"Geçti\"; \"Kaldı\")",
        exampleEn: "=IF(B2>=85, \"Geçti\", \"Kaldı\")"
    },
    {
        tr: "ÇOKEĞER",
        en: "IFS",
        category: "logical",
        desc: "Birden fazla koşulu sırasıyla kontrol eder ve doğru olan ilk koşulun karşılık gelen değerini döndürür. İç içe EĞER yazma karmaşasını ortadan kaldırır.",
        syntaxTr: "ÇOKEĞER(koşul1; değer1; koşul2; değer2; ...)",
        syntaxEn: "IFS(condition1, value1, condition2, value2, ...)",
        exampleTr: "=ÇOKEĞER(B2>=85; \"Mükemmel\"; B2>=50; \"Geçer\"; B2<50; \"Kaldı\")",
        exampleEn: "=IFS(B2>=85, \"Mükemmel\", B2>=50, \"Geçer\", B2<50, \"Kaldı\")"
    },
    {
        tr: "ÇOKETOPLA",
        en: "SUMIFS",
        category: "math",
        desc: "Belirli koşulları (birden fazla kriteri) sağlayan hücrelerin toplamını alır. Örneğin, belirli bir tarihteki ve sadece belirli bir makinedeki üretim miktarlarını toplamak için kullanılır.",
        syntaxTr: "ÇOKETOPLA(toplam_aralığı; ölçüt_aralığı1; ölçüt1; ölçüt_aralığı2; ölçüt2; ...)",
        syntaxEn: "SUMIFS(sum_range, criteria_range1, criteria1, criteria_range2, criteria2, ...)",
        exampleTr: "=ÇOKETOPLA(C2:C10; A2:A10; \"Montaj\"; B2:B10; \">100\")",
        exampleEn: "=SUMIFS(C2:C10, A2:A10, \"Montaj\", B2:B10, \">100\")"
    },
    {
        tr: "ÇOKEĞERSAY",
        en: "COUNTIFS",
        category: "math",
        desc: "Belirtilen birden çok kritere uyan hücrelerin sayısını bulur. Örneğin, vardiyası 'Gece' olan ve ıskarta miktarı 5'ten fazla olan üretim kayıtlarının sayısını bulmada etkilidir.",
        syntaxTr: "ÇOKEĞERSAY(ölçüt_aralığı1; ölçüt1; ölçüt_aralığı2; ölçüt2; ...)",
        syntaxEn: "COUNTIFS(criteria_range1, criteria1, criteria_range2, criteria2, ...)",
        exampleTr: "=ÇOKEĞERSAY(A2:A100; \"Vardiya-1\"; B2:B100; \"Hatalı\")",
        exampleEn: "=COUNTIFS(A2:A100, \"Vardiya-1\", B2:B100, \"Hatalı\")"
    },
    {
        tr: "ORTALAMA",
        en: "AVERAGE",
        category: "math",
        desc: "Belirtilen hücre aralığındaki sayıların aritmetik ortalamasını hesaplar. Çevrim süreleri, üretim hızları veya günlük talep ortalamalarını bulmak için temeldir.",
        syntaxTr: "ORTALAMA(sayı1; [sayı2]; ...)",
        syntaxEn: "AVERAGE(number1, [number2], ...)",
        exampleTr: "=ORTALAMA(B2:B10)",
        exampleEn: "=AVERAGE(B2:B10)"
    },
    {
        tr: "İNDİS",
        en: "INDEX",
        category: "search",
        desc: "Belirli bir satır ve sütun numarasını kullanarak bir tablodaki hücrenin değerini döndürür. KAÇINCI fonksiyonu ile birlikte kullanıldığında DÜŞEYARA'dan çok daha güçlü aramalar yapabilir.",
        syntaxTr: "İNDİS(dizi; satır_sayısı; [sütun_sayısı])",
        syntaxEn: "INDEX(array, row_num, [column_num])",
        exampleTr: "=İNDİS(A1:C10; 3; 2)",
        exampleEn: "=INDEX(A1:C10, 3, 2)"
    },
    {
        tr: "KAÇINCI",
        en: "MATCH",
        category: "search",
        desc: "Aranan bir değerin, belirtilen hücre aralığındaki göreceli (kaçıncı sırada olduğu) konumunu döndürür.",
        syntaxTr: "KAÇINCI(aranan_değer; aranan_dizi; [eşleştir_tür])",
        syntaxEn: "MATCH(lookup_value, lookup_array, [match_type])",
        exampleTr: "=KAÇINCI(\"Somun\"; B1:B10; 0)",
        exampleEn: "=MATCH(\"Somun\", B1:B10, 0)"
    },
    {
        tr: "EĞERHATA",
        en: "IFERROR",
        category: "logical",
        desc: "Eğer formülün sonucu bir hata (#YOK, #DEĞER!, #SAYI/0! vb.) verirse, sizin belirlediğiniz alternatifi yazar. Formüllerin hata verip tabloyu çirkinleştirmesini önler.",
        syntaxTr: "EĞERHATA(değer; eğer_hataysa_değer)",
        syntaxEn: "IFERROR(value, value_if_error)",
        exampleTr: "=EĞERHATA(A2/B2; 0)",
        exampleEn: "=IFERROR(A2/B2, 0)"
    },
    {
        tr: "KAREKÖK",
        en: "SQRT",
        category: "math",
        desc: "Bir sayının pozitif karekökünü döndürür. Stok yönetimindeki EOQ (Ekonomik Sipariş Miktarı) formülünü Excel'e aktarırken sıkça kullanılır.",
        syntaxTr: "KAREKÖK(sayı)",
        syntaxEn: "SQRT(number)",
        exampleTr: "=KAREKÖK(16)",
        exampleEn: "=SQRT(16)"
    },
    {
        tr: "TAMİŞGÜNÜ",
        en: "NETWORKDAYS",
        category: "datetime",
        desc: "İki tarih arasındaki toplam çalışma günlerinin (hafta sonları ve resmi tatiller hariç) sayısını hesaplar. İş takvimi, teslimat süresi ve termin hesaplarında kritiktir.",
        syntaxTr: "TAMİŞGÜNÜ(başlangıç_tarihi; bitiş_tarihi; [tatiller])",
        syntaxEn: "NETWORKDAYS(start_date, end_date, [holidays])",
        exampleTr: "=TAMİŞGÜNÜ(A2; B2; D2:D5)",
        exampleEn: "=NETWORKDAYS(A2, B2, D2:D5)"
    },
    {
        tr: "İŞGÜNÜ",
        en: "WORKDAY",
        category: "datetime",
        desc: "Belirtilen başlangıç tarihinden itibaren belirli sayıda iş günü öncesindeki veya sonrasındaki tarihi bulur. Teslim süreleri (Lead Time), sipariş karşılama ve termin tarihi hesaplamalarında temeldir.",
        syntaxTr: "İŞGÜNÜ(başlangıç_tarihi; gün_sayısı; [tatiller])",
        syntaxEn: "WORKDAY(start_date, days, [holidays])",
        exampleTr: "=İŞGÜNÜ(A2; 15; D2:D5)",
        exampleEn: "=WORKDAY(A2, 15, D2:D5)"
    },
    {
        tr: "YUKARIYAVARLA",
        en: "ROUNDUP",
        category: "planning",
        desc: "Bir sayıyı sıfırdan uzaklaşacak şekilde yukarıya doğru yuvarlar. Sipariş edilecek kutu sayısı, gerekli palet miktarı gibi kesirli olamayacak lojistik girdilerini yuvarlarken mühendisler tarafından sıkça tercih edilir.",
        syntaxTr: "YUKARIYAVARLA(sayı; sayı_basamaklar)",
        syntaxEn: "ROUNDUP(number, num_digits)",
        exampleTr: "=YUKARIYAVARLA(22.3; 0)",
        exampleEn: "=ROUNDUP(22.3, 0)"
    },
    {
        tr: "AŞAĞIYAVARLA",
        en: "ROUNDDOWN",
        category: "planning",
        desc: "Bir sayıyı sıfıra yaklaşacak şekilde aşağıya doğru yuvarlar. Mevcut ham maddeyle üretilebilecek maksimum tam ürün sayısını veya kapasite kısıtlarını hesaplamada kullanılır.",
        syntaxTr: "AŞAĞIYAVARLA(sayı; sayı_basamaklar)",
        syntaxEn: "ROUNDDOWN(number, num_digits)",
        exampleTr: "=AŞAĞIYAVARLA(22.9; 0)",
        exampleEn: "=ROUNDDOWN(22.9, 0)"
    },
    {
        tr: "TAVANAYAVARLA",
        en: "CEILING",
        category: "planning",
        desc: "Bir sayıyı, belirtilen en yakın katın katına yukarı doğru yuvarlar. Paket/koli bazlı siparişlerde (örn: 12'şerli paketler halinde satılan ürünler için) sipariş miktarını tam koliye tamamlamada kullanılır.",
        syntaxTr: "TAVANAYAVARLA(sayı; anlamlılık)",
        syntaxEn: "CEILING(number, significance)",
        exampleTr: "=TAVANAYAVARLA(25; 12)",
        exampleEn: "=CEILING(25, 12)"
    },
    {
        tr: "TABANAYAVARLA",
        en: "FLOOR",
        category: "planning",
        desc: "Bir sayıyı, belirtilen en yakın katın katına aşağı doğru yuvarlar. Kutu bazında paketlenecek ham madde miktarının tespiti gibi en yakın alt kata yuvarlama işlemlerinde kullanılır.",
        syntaxTr: "TABANAYAVARLA(sayı; anlamlılık)",
        syntaxEn: "FLOOR(number, significance)",
        exampleTr: "=TABANAYAVARLA(25; 12)",
        exampleEn: "=FLOOR(25, 12)"
    },
    {
        tr: "TOPLA.ÇARPIM",
        en: "SUMPRODUCT",
        category: "planning",
        desc: "Verilen dizilerin veya aralıkların karşılık gelen bileşenlerini çarpar ve bu çarpımların toplamını döndürür. Ağırlıklı ortalama hesaplamalarında, talep tahmin tahminlerinde ve doğrusal programlama modellerinin katsayı çarpımlarında kullanılır.",
        syntaxTr: "TOPLA.ÇARPIM(dizi1; [dizi2]; ...)",
        syntaxEn: "SUMPRODUCT(array1, [array2], ...)",
        exampleTr: "=TOPLA.ÇARPIM(B2:B5; C2:C5)",
        exampleEn: "=SUMPRODUCT(B2:B5, C2:C5)"
    },
    {
        tr: "TAHMİN.DOĞRUSAL",
        en: "FORECAST.LINEAR",
        category: "planning",
        desc: "Var olan geçmiş verilere dayalı olarak doğrusal regresyon yöntemiyle gelecekteki bir değeri tahmin eder. Satış, talep ve bütçe tahminleme çalışmalarında temel istatistiksel araçtır.",
        syntaxTr: "TAHMİN.DOĞRUSAL(yeni_x; bilinen_y_ler; bilinen_x_ler)",
        syntaxEn: "FORECAST.LINEAR(x, known_y's, known_x's)",
        exampleTr: "=TAHMİN.DOĞRUSAL(13; B2:B12; A2:A12)",
        exampleEn: "=FORECAST.LINEAR(13, B2:B12, A2:A12)"
    },
    {
        tr: "STANDART.SAPMA.S",
        en: "STDEV.S",
        category: "math",
        desc: "Bir örneğe dayalı olarak standart sapmayı hesaplar. Kalite kontrol süreçlerinde, makine çevrim sürelerinin kararlılığını ve hata payını ölçmekte kritik bir fonksiyondur.",
        syntaxTr: "STANDART.SAPMA.S(sayı1; [sayı2]; ...)",
        syntaxEn: "STDEV.S(number1, [number2], ...)",
        exampleTr: "=STANDART.SAPMA.S(C2:C20)",
        exampleEn: "=STDEV.S(C2:C20)"
    },
    {
        tr: "MEDYAN",
        en: "MEDIAN",
        category: "math",
        desc: "Belirtilen sayıların medyanını (ortadaki sayıyı) döndürür. Aşırı yüksek duruş süreleri veya uç değerler içeren veri setlerinde ortalamadan daha güvenilir bir merkez eğilim ölçüsüdür.",
        syntaxTr: "MEDYAN(sayı1; [sayı2]; ...)",
        syntaxEn: "MEDIAN(number1, [number2], ...)",
        exampleTr: "=MEDYAN(B2:B20)",
        exampleEn: "=MEDIAN(B2:B20)"
    },
    {
        tr: "KORELASYON",
        en: "CORREL",
        category: "math",
        desc: "İki hücre aralığı arasındaki korelasyon katsayısını hesaplar. İki değişken arasındaki ilişkinin derecesini ve yönünü (örneğin; sıcaklık ile ıskarta oranı arasındaki ilişki) analiz etmek için kullanılır.",
        syntaxTr: "KORELASYON(dizi1; dizi2)",
        syntaxEn: "CORREL(array1, array2)",
        exampleTr: "=KORELASYON(A2:A20; B2:B20)",
        exampleEn: "=CORREL(A2:A20, B2:B20)"
    },
    {
        tr: "SAAT",
        en: "HOUR",
        category: "datetime",
        desc: "Bir zaman değerinin saat bileşenini (0 ile 23 arasında bir tamsayı) döndürür. Zaman etüdü (Time Study) verilerinde saat aralıklarını gruplamak için idealdir.",
        syntaxTr: "SAAT(seri_numarası)",
        syntaxEn: "HOUR(serial_number)",
        exampleTr: "=SAAT(A2)",
        exampleEn: "=HOUR(A2)"
    },
    {
        tr: "DAKİKA",
        en: "MINUTE",
        category: "datetime",
        desc: "Bir zaman değerinin dakika bileşenini (0 ile 59 arasında bir tamsayı) döndürür.",
        syntaxTr: "DAKİKA(seri_numarası)",
        syntaxEn: "MINUTE(serial_number)",
        exampleTr: "=DAKİKA(A2)",
        exampleEn: "=MINUTE(A2)"
    },
    {
        tr: "KIRP",
        en: "TRIM",
        category: "text",
        desc: "Metin içindeki kelimeler arasında kalan tek boşluklar hariç tüm fazla boşlukları siler. ERP ve MES veritabanlarından dışa aktarılan verilerdeki görünmez boşluk hatalarını temizlemede hayati öneme sahiptir.",
        syntaxTr: "KIRP(metin)",
        syntaxEn: "TRIM(text)",
        exampleTr: "=KIRP(A2)",
        exampleEn: "=TRIM(A2)"
    },
    {
        tr: "PARÇAAL",
        en: "MID",
        category: "text",
        desc: "Bir metin dizesinin içinden, belirttiğiniz konumdan başlayarak, belirttiğiniz sayıda karakteri alır. Ürün barkodları veya karmaşık parti numaralarından kategori/lokasyon kodlarını ayrıştırmak için kullanılır.",
        syntaxTr: "PARÇAAL(metin; başlangıç_sayısı; karakter_sayısı)",
        syntaxEn: "MID(text, start_num, num_chars)",
        exampleTr: "=PARÇAAL(A2; 3; 4)",
        exampleEn: "=MID(A2, 3, 4)"
    },
    {
        tr: "SOLDAN",
        en: "LEFT",
        category: "text",
        desc: "Bir metin dizesinin başlangıcından itibaren belirtilen sayıda karakteri döndürür.",
        syntaxTr: "SOLDAN(metin; [karakter_sayısı])",
        syntaxEn: "LEFT(text, [num_chars])",
        exampleTr: "=SOLDAN(A2; 5)",
        exampleEn: "=LEFT(A2, 5)"
    },
    {
        tr: "SAĞDAN",
        en: "RIGHT",
        category: "text",
        desc: "Bir metin dizesinin sonundan itibaren belirtilen sayıda karakteri döndürür.",
        syntaxTr: "SAĞDAN(metin; [karakter_sayısı])",
        syntaxEn: "RIGHT(text, [num_chars])",
        exampleTr: "=SAĞDAN(A2; 5)",
        exampleEn: "=RIGHT(A2, 5)"
    },
    {
        tr: "METNEÇEVİR",
        en: "TEXT",
        category: "text",
        desc: "Bir sayıyı veya tarihi belirli bir biçim kodu kullanarak metne dönüştürür. Özellikle tarihleri gün ismine çevirmede veya sayısal kodları standart biçimde yazdırmada kullanılır.",
        syntaxTr: "METNEÇEVİR(değer; biçim_metni)",
        syntaxEn: "TEXT(value, format_text)",
        exampleTr: "=METNEÇEVİR(A2; \"gg.aa.yyyy\")",
        exampleEn: "=TEXT(A2, \"dd.mm.yyyy\")"
    },
    {
        tr: "BİRLEŞTİR",
        en: "CONCAT",
        category: "text",
        desc: "Birden çok hücredeki metni veya karakter dizilerini tek bir hücrede birleştirir. Benzersiz anahtarlar (Unique Keys) üretmek için parça kodlarını bir araya getirmede sıkça kullanılır.",
        syntaxTr: "BİRLEŞTİR(metin1; [metin2]; ...)",
        syntaxEn: "CONCAT(text1, [text2], ...)",
        exampleTr: "=BİRLEŞTİR(A2; \"-\"; B2)",
        exampleEn: "=CONCAT(A2, \"-\", B2)"
    },
    {
        tr: "METİNBİRLEŞTİR",
        en: "TEXTJOIN",
        category: "text",
        desc: "Belirli bir sınırlayıcı (örneğin virgül, tire veya boşluk) kullanarak birden çok metin aralığını birleştirir. Boş hücreleri yok sayma seçeneğiyle BİRLEŞTİR formülünden çok daha esnektir.",
        syntaxTr: "METİNBİRLEŞTİR(sınırlayıcı; boşları_yok_say; metin1; [metin2]; ...)",
        syntaxEn: "TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...)",
        exampleTr: "=METİNBİRLEŞTİR(\", \"; DOĞRU; A2:A10)",
        exampleEn: "=TEXTJOIN(\", \", TRUE, A2:A10)"
    },
    {
        tr: "BENZERSİZ",
        en: "UNIQUE",
        category: "search",
        desc: "Bir veri listesindeki yinelenen değerleri kaldırarak yalnızca benzersiz (tekil) değerlerin listesini dinamik dizi olarak çıkarır. Stok kartları veya hata listelerindeki tekil kodları bulmak için mükemmeldir.",
        syntaxTr: "BENZERSİZ(aralık; [sütunlara_göre]; [yalnızca_bir_kez])",
        syntaxEn: "UNIQUE(array, [by_col], [exactly_once])",
        exampleTr: "=BENZERSİZ(A2:A100)",
        exampleEn: "=UNIQUE(A2:A100)"
    },
    {
        tr: "FİLTRE",
        en: "FILTER",
        category: "search",
        desc: "Bir veri tablosunu veya aralığını, belirttiğiniz bir veya birden fazla mantıksal koşula göre dinamik olarak süzmenizi ve listelemenizi sağlar.",
        syntaxTr: "FİLTRE(dizi; ekle; [boşsa])",
        syntaxEn: "FILTER(array, include, [if_empty])",
        exampleTr: "=FİLTRE(A2:C100; B2:B100=\"CNC-1\"; \"Kayıt Yok\")",
        exampleEn: "=FILTER(A2:C100, B2:B100=\"CNC-1\", \"Kayıt Yok\")"
    },
    {
        tr: "SIRALA",
        en: "SORT",
        category: "search",
        desc: "Bir veri aralığını veya diziyi, belirtilen sütuna göre artan ya da azalan sırada dinamik olarak sıralar. Formül tabanlı Pareto ve sıralama işlemleri için çok kullanışlıdır.",
        syntaxTr: "SIRALA(aralık; [sıralama_endeksi]; [sıralama_düzeni]; [sütuna_göre])",
        syntaxEn: "SORT(array, [sort_index], [sort_order], [by_col])",
        exampleTr: "=SIRALA(A2:B20; 2; -1)",
        exampleEn: "=SORT(A2:B20, 2, -1)"
    },
    {
        tr: "DÜŞEYYIĞ",
        en: "VSTACK",
        category: "search",
        desc: "Farklı aralıklardaki veya sayfalardaki tabloları dikey olarak (alt alta ekleyerek) tek bir birleşik dinamik tablo halinde birleştirir. Aylık veya departman bazlı Excel verilerini birleştirmek için idealdir.",
        syntaxTr: "DÜŞEYYIĞ(dizi1; [dizi2]; ...)",
        syntaxEn: "VSTACK(array1, [array2], ...)",
        exampleTr: "=DÜŞEYYIĞ(Sayfa1!A2:C10; Sayfa2!A2:C10)",
        exampleEn: "=VSTACK(Sayfa1!A2:C10, Sayfa2!A2:C10)"
    },
    {
        tr: "YÜZDELİK.DİLİM.DAHİL",
        en: "PERCENTILE.INC",
        category: "math",
        desc: "Bir hücre aralığındaki verilerin belirtilen persentil (yüzdelik dilim) değerini hesaplar. Duruş sürelerinin en kötü %10'luk dilimi veya teslimat sürelerinin 90. yüzdeliği (Service Level) için kullanılır.",
        syntaxTr: "YÜZDELİK.DİLİM.DAHİL(dizi; k)",
        syntaxEn: "PERCENTILE.INC(array, k)",
        exampleTr: "=YÜZDELİK.DİLİM.DAHİL(C2:C100; 0.9)",
        exampleEn: "=PERCENTILE.INC(C2:C100, 0.9)"
    },
    {
        tr: "ÇAPRAZKAÇINCI",
        en: "XMATCH",
        category: "search",
        desc: "Bir veri aralığında aranan bir değerin göreceli konumunu (indeks numarasını) bulur. KAÇINCI formülünün gelişmiş halidir; tam eşleşmeyi varsayılan olarak arar ve tersten arama yapabilir.",
        syntaxTr: "ÇAPRAZKAÇINCI(aranan_değer; arama_dizisi; [eşleştirme_modu]; [arama_modu])",
        syntaxEn: "XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])",
        exampleTr: "=ÇAPRAZKAÇINCI(\"U-103\"; A2:A5; 0; 1)",
        exampleEn: "=XMATCH(\"U-103\", A2:A5, 0, 1)"
    },
    {
        tr: "ETOPLA",
        en: "SUMIF",
        category: "math",
        desc: "Belirli bir tek kritere uyan hücrelerin toplamını alır. ÇOKETOPLA'nın tek koşullu versiyonudur.",
        syntaxTr: "ETOPLA(aralık; ölçüt; [toplam_aralığı])",
        syntaxEn: "SUMIF(range, criteria, [sum_range])",
        exampleTr: "=ETOPLA(A2:A10; \"Montaj\"; C2:C10)",
        exampleEn: "=SUMIF(A2:A10, \"Montaj\", C2:C10)"
    },
    {
        tr: "EĞERSAY",
        en: "COUNTIF",
        category: "math",
        desc: "Belirtilen tek bir kriteri karşılayan hücrelerin sayısını bulur.",
        syntaxTr: "EĞERSAY(aralık; ölçüt)",
        syntaxEn: "COUNTIF(range, criteria)",
        exampleTr: "=EĞERSAY(A2:A100; \">100\")",
        exampleEn: "=COUNTIF(A2:A100, \">100\")"
    },
    {
        tr: "BAĞ_DEĞ_DOLU_SAY",
        en: "COUNTA",
        category: "math",
        desc: "Bir hücre aralığındaki boş olmayan hücrelerin sayısını döndürür. Hem sayısal hem de metinsel verileri saymak için kullanılır.",
        syntaxTr: "BAĞ_DEĞ_DOLU_SAY(değer1; [değer2]; ...)",
        syntaxEn: "COUNTA(value1, [value2], ...)",
        exampleTr: "=BAĞ_DEĞ_DOLU_SAY(A2:A100)",
        exampleEn: "=COUNTA(A2:A100)"
    },
    {
        tr: "BUGÜN",
        en: "TODAY",
        category: "datetime",
        desc: "Geçerli tarihin seri numarasını döndürür. Excel dosyası her açıldığında veya hesaplandığında dinamik olarak güncellenir.",
        syntaxTr: "BUGÜN()",
        syntaxEn: "TODAY()",
        exampleTr: "=BUGÜN()",
        exampleEn: "=TODAY()"
    },
    {
        tr: "TOPLA",
        en: "SUM",
        category: "math",
        desc: "Belirtilen hücre aralığındaki tüm sayıları toplar. Excel'in en temel ve yaygın fonksiyonudur.",
        syntaxTr: "TOPLA(sayı1; [sayı2]; ...)",
        syntaxEn: "SUM(number1, [number2], ...)",
        exampleTr: "=TOPLA(A2:A100)",
        exampleEn: "=SUM(A2:A100)"
    },
    {
        tr: "MAK",
        en: "MAX",
        category: "math",
        desc: "Bir veri kümesindeki en büyük değeri döndürür.",
        syntaxTr: "MAK(sayı1; [sayı2]; ...)",
        syntaxEn: "MAX(number1, [number2], ...)",
        exampleTr: "=MAK(A2:A100)",
        exampleEn: "=MAX(A2:A100)"
    },
    {
        tr: "MİN",
        en: "MIN",
        category: "math",
        desc: "Bir veri kümesindeki en küçük değeri döndürür.",
        syntaxTr: "MİN(sayı1; [sayı2]; ...)",
        syntaxEn: "MIN(number1, [number2], ...)",
        exampleTr: "=MİN(A2:A100)",
        exampleEn: "=MIN(A2:A100)"
    },
    {
        tr: "ÜS",
        en: "EXP",
        category: "math",
        desc: "e sayısının (2.7182818...) belirtilen kuvvete yükseltilmiş değerini döndürür. Kuyruk teorisi, güvenilirlik mühendisliği ve tahmin modellerinde kullanılır.",
        syntaxTr: "ÜS(sayı)",
        syntaxEn: "EXP(number)",
        exampleTr: "=ÜS(1)",
        exampleEn: "=EXP(1)"
    },
    {
        tr: "YÜZDELİK.DİLİM",
        en: "PERCENTILE",
        category: "math",
        desc: "Bir veri aralığındaki kümülatif yüzdelik dilim değerini hesaplar. Eski Excel versiyonlarıyla uyumluluk için kullanılır.",
        syntaxTr: "YÜZDELİK.DİLİM(dizi; k)",
        syntaxEn: "PERCENTILE(array, k)",
        exampleTr: "=YÜZDELİK.DİLİM(C2:C100; 0.9)",
        exampleEn: "=PERCENTILE(C2:C100, 0.9)"
    },
    {
        tr: "DEĞİL",
        en: "NOT",
        category: "logical",
        desc: "Bağımsız değişkeninin mantıksal değerini tersine çevirir. DOĞRU ise YANLIŞ, YANLIŞ ise DOĞRU döndürür.",
        syntaxTr: "DEĞİL(mantıksal)",
        syntaxEn: "NOT(logical)",
        exampleTr: "=DEĞİL(A2>10)",
        exampleEn: "=NOT(A2>10)"
    },
    {
        tr: "VE",
        en: "AND",
        category: "logical",
        desc: "Tüm bağımsız değişkenleri DOĞRU olduğunun kontrolünü sağlar. Çoklu koşul kontrolleri için anahtar mantıksal işleçtir.",
        syntaxTr: "VE(mantıksal1; [mantıksal2]; ...)",
        syntaxEn: "AND(logical1, [logical2], ...)",
        exampleTr: "=VE(A2>10; B2<5)",
        exampleEn: "=AND(A2>10, B2<5)"
    },
    {
        tr: "YADA",
        en: "OR",
        category: "logical",
        desc: "Bağımsız değişkenlerden herhangi biri DOĞRU olduğunda DOĞRU döndürür.",
        syntaxTr: "YADA(mantıksal1; [mantıksal2]; ...)",
        syntaxEn: "OR(logical1, [logical2], ...)",
        exampleTr: "=YADA(A2>10; B2<5)",
        exampleEn: "=OR(A2>10, B2<5)"
    },
    {
        tr: "TARİH",
        en: "DATE",
        category: "datetime",
        desc: "Yıl, ay ve gün değerlerini birleştirerek geçerli bir Excel tarihi oluşturur.",
        syntaxTr: "TARİH(yıl; ay; gün)",
        syntaxEn: "DATE(year, month, day)",
        exampleTr: "=TARİH(2026; 6; 11)",
        exampleEn: "=DATE(2026, 6, 11)"
    },
    {
        tr: "YIL",
        en: "YEAR",
        category: "datetime",
        desc: "Belirli bir tarihin yıl bileşenini (1900-9999 arasında bir tamsayı) döndürür.",
        syntaxTr: "YIL(seri_numarası)",
        syntaxEn: "YEAR(serial_number)",
        exampleTr: "=YIL(A2)",
        exampleEn: "=YEAR(A2)"
    },
    {
        tr: "AY",
        en: "MONTH",
        category: "datetime",
        desc: "Belirli bir tarihin ay bileşenini (1 ile 12 arasında bir tamsayı) döndürür.",
        syntaxTr: "AY(seri_numarası)",
        syntaxEn: "MONTH(serial_number)",
        exampleTr: "=AY(A2)",
        exampleEn: "=MONTH(A2)"
    },
    {
        tr: "GÜN",
        en: "DAY",
        category: "datetime",
        desc: "Belirli bir tarihin gün bileşenini (1 ile 31 arasında bir tamsayı) döndürür.",
        syntaxTr: "GÜN(seri_numarası)",
        syntaxEn: "DAY(serial_number)",
        exampleTr: "=GÜN(A2)",
        exampleEn: "=DAY(A2)"
    },
    {
        tr: "ŞİMDİ",
        en: "NOW",
        category: "datetime",
        desc: "Geçerli tarih ve saat bilgisini döndürür.",
        syntaxTr: "ŞİMDİ()",
        syntaxEn: "NOW()",
        exampleTr: "=ŞİMDİ()",
        exampleEn: "=NOW()"
    },
    {
        tr: "BAĞ_DEĞ_SAY",
        en: "COUNT",
        category: "math",
        desc: "Bir hücre aralığındaki yalnızca sayı içeren hücrelerin sayısını döndürür.",
        syntaxTr: "BAĞ_DEĞ_SAY(değer1; [değer2]; ...)",
        syntaxEn: "COUNT(value1, [value2], ...)",
        exampleTr: "=BAĞ_DEĞ_SAY(A2:A100)",
        exampleEn: "=COUNT(A2:A100)"
    },
    {
        tr: "MUTLAK",
        en: "ABS",
        category: "math",
        desc: "Bir sayının mutlak değerini (işaretsiz büyüklüğünü) döndürür. Sapma payı ve hata payı analizlerinde negatif değerleri pozitif yapmak için kullanılır.",
        syntaxTr: "MUTLAK(sayı)",
        syntaxEn: "ABS(number)",
        exampleTr: "=MUTLAK(-15.4)",
        exampleEn: "=ABS(-15.4)"
    },
    {
        tr: "TAMSAYI",
        en: "INT",
        category: "math",
        desc: "Bir sayıyı en yakın alt tamsayıya yuvarlar. Kesirli günlerin tam günlere dönüştürülmesi gibi işlemlerde kullanılır.",
        syntaxTr: "TAMSAYI(sayı)",
        syntaxEn: "INT(number)",
        exampleTr: "=TAMSAYI(8.9)",
        exampleEn: "=INT(8.9)"
    },
    {
        tr: "MOD",
        en: "MOD",
        category: "math",
        desc: "İki sayının bölünmesi sonucundaki kalanı (modül) döndürür. Vardiya veya döngü gruplamalarında kullanılır.",
        syntaxTr: "MOD(sayı; bölen)",
        syntaxEn: "MOD(number, divisor)",
        exampleTr: "=MOD(10; 3)",
        exampleEn: "=MOD(10, 3)"
    },
    {
        tr: "KUVVET",
        en: "POWER",
        category: "math",
        desc: "Bir sayının belirtilen üssünü hesaplar.",
        syntaxTr: "KUVVET(taban; üs)",
        syntaxEn: "POWER(number, power)",
        exampleTr: "=KUVVET(5; 2)",
        exampleEn: "=POWER(5, 2)"
    },
    {
        tr: "YATAYARA",
        en: "HLOOKUP",
        category: "search",
        desc: "Bir tablonun üst satırında belirli bir değeri arar ve o değerin bulunduğu sütundaki başka bir satırdan veri çeker. DÜŞEYARA'nın yatay versiyonudur.",
        syntaxTr: "YATAYARA(aranan_değer; tablo_dizisi; satır_indis_sayısı; [aralık_bak])",
        syntaxEn: "HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])",
        exampleTr: "=YATAYARA(\"Ocak\"; A1:M5; 3; YANLIŞ)",
        exampleEn: "=HLOOKUP(\"Ocak\", A1:M5, 3, FALSE)"
    },
    {
        tr: "BÜYÜKHARF",
        en: "UPPER",
        category: "text",
        desc: "Bir metindeki tüm küçük harfleri büyük harfe dönüştürür.",
        syntaxTr: "BÜYÜKHARF(metin)",
        syntaxEn: "UPPER(text)",
        exampleTr: "=BÜYÜKHARF(\"excel\")",
        exampleEn: "=UPPER(\"excel\")"
    },
    {
        tr: "KÜÇÜKHARF",
        en: "LOWER",
        category: "text",
        desc: "Bir metindeki tüm büyük harfleri küçük harfe dönüştürür.",
        syntaxTr: "KÜÇÜKHARF(metin)",
        syntaxEn: "LOWER(text)",
        exampleTr: "=KÜÇÜKHARF(\"EXCEL\")",
        exampleEn: "=LOWER(\"EXCEL\")"
    },
    {
        tr: "İLKBÜYÜK",
        en: "PROPER",
        category: "text",
        desc: "Bir metin dizesindeki her kelimenin ilk harfini büyük, diğer harflerini küçük harfe dönüştürür. İsim-soyisim standartlaştırmada kullanılır.",
        syntaxTr: "İLKBÜYÜK(metin)",
        syntaxEn: "PROPER(text)",
        exampleTr: "=İLKBÜYÜK(\"ahmet yılmaz\")",
        exampleEn: "=PROPER(\"ahmet yılmaz\")"
    },
    {
        tr: "UZUNLUK",
        en: "LEN",
        category: "text",
        desc: "Bir metin dizesindeki karakter sayısını (boşluklar dahil) döndürür.",
        syntaxTr: "UZUNLUK(metin)",
        syntaxEn: "LEN(text)",
        exampleTr: "=UZUNLUK(A2)",
        exampleEn: "=LEN(A2)"
    },
    {
        tr: "BUL",
        en: "FIND",
        category: "text",
        desc: "Bir metin dizesini başka bir metin dizesinin içinde arar ve bulduğu ilk karakterin başlangıç konumunu döndürür. Büyük/küçük harfe duyarlıdır.",
        syntaxTr: "BUL(aranan_metin; metin_içinde; [başlangıç_sayısı])",
        syntaxEn: "FIND(find_text, within_text, [start_num])",
        exampleTr: "=BUL(\"E\"; \"Excel\")",
        exampleEn: "=FIND(\"E\", \"Excel\")"
    },
    {
        tr: "YERİNEKOY",
        en: "SUBSTITUTE",
        category: "text",
        desc: "Metin dizesindeki belirli bir alt metni, belirtilen yeni metinle değiştirir. Barkod veya veri temizlemede belirli karakterleri silmek veya değiştirmek için kullanılır.",
        syntaxTr: "YERİNEKOY(metin; eski_metin; yeni_metin; [yineleme_sayısı])",
        syntaxEn: "SUBSTITUTE(text, old_text, new_text, [instance_num])",
        exampleTr: "=YERİNEKOY(A2; \"-\"; \"\")",
        exampleEn: "=SUBSTITUTE(A2, \"-\", \"\")"
    },
    {
        tr: "DEĞİŞTİR",
        en: "REPLACE",
        category: "text",
        desc: "Belirli bir karakter konumundan başlayarak belirtilen sayıdaki karakteri, yeni bir metinle değiştirir. Sabit formatlı kodları güncellemek için idealdir.",
        syntaxTr: "DEĞİŞTİR(eski_metin; başlangıç_sayısı; karakter_sayısı; yeni_metin)",
        syntaxEn: "REPLACE(old_text, start_num, num_chars, new_text)",
        exampleTr: "=DEĞİŞTİR(A2; 1; 3; \"PRD\")",
        exampleEn: "=REPLACE(A2, 1, 3, \"PRD\")"
    },
    {
        tr: "YUVARLA",
        en: "ROUND",
        category: "planning",
        desc: "Bir sayıyı belirtilen sayıda basamağa yuvarlar. Finansal veya mühendislik ölçüm hassasiyetleri için standart yuvarlama aracıdır.",
        syntaxTr: "YUVARLA(sayı; sayı_basamaklar)",
        syntaxEn: "ROUND(number, num_digits)",
        exampleTr: "=YUVARLA(2.567; 2)",
        exampleEn: "=ROUND(2.567, 2)"
    },
    {
        tr: "NORM.S.TERS",
        en: "NORM.S.INV",
        category: "math",
        desc: "Standart normal kümülatif dağılımın tersini hesaplar. Kalite Kontrol (SPC) ve Güvenilirlik analizlerinde z-skorlarını ve sınır limitlerini bulmada kullanılır.",
        syntaxTr: "NORM.S.TERS(olasılık)",
        syntaxEn: "NORM.S.INV(probability)",
        exampleTr: "=NORM.S.TERS(0.975)",
        exampleEn: "=NORM.S.INV(0.975)"
    },
    {
        tr: "YATAYYIĞ",
        en: "HSTACK",
        category: "search",
        desc: "Farklı aralıklardaki veya sayfalardaki tabloları yatay olarak (yan yana ekleyerek) tek bir birleşik dinamik tablo halinde birleştirir. DÜŞEYYIĞ'ın yatay eşdeğeridir.",
        syntaxTr: "YATAYYIĞ(dizi1; [dizi2]; ...)",
        syntaxEn: "HSTACK(array1, [array2], ...)",
        exampleTr: "=YATAYYIĞ(A2:B10; D2:E10)",
        exampleEn: "=HSTACK(A2:B10, D2:E10)"
    },
    {
        tr: "METİNBÖL",
        en: "TEXTSPLIT",
        category: "text",
        desc: "Bir metin dizesini, belirtilen sütun ve/veya satır sınırlayıcılarına göre dinamik hücrelere böler. Eski 'Metni Sütunlara Dönüştür' özelliğini formülleştirir.",
        syntaxTr: "METİNBÖL(metin; sütun_sınırlayıcı; [satır_sınırlayıcı]; [boşları_yoksay])",
        syntaxEn: "TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty])",
        exampleTr: "=METİNBÖL(A2; \",\")",
        exampleEn: "=TEXTSPLIT(A2, \",\")"
    },
    {
        tr: "METİNDENÖNCE",
        en: "TEXTBEFORE",
        category: "text",
        desc: "Bir metin dizesinde, belirtilen sınırlayıcı karakter veya metinden önce gelen metni döndürür. Barkod veya e-posta ayrıştırmada çok kullanışlıdır.",
        syntaxTr: "METİNDENÖNCE(metin; sınırlayıcı; [örnek_sayısı]; [eşleşme_modu])",
        syntaxEn: "TEXTBEFORE(text, delimiter, [instance_num], [match_mode])",
        exampleTr: "=METİNDENÖNCE(A2; \"@\")",
        exampleEn: "=TEXTBEFORE(A2, \"@\")"
    },
    {
        tr: "METİNDENSONRA",
        en: "TEXTAFTER",
        category: "text",
        desc: "Bir metin dizesinde, belirtilen sınırlayıcı karakter veya metinden sonra gelen metni döndürür.",
        syntaxTr: "METİNDENSONRA(metin; sınırlayıcı; [örnek_sayısı]; [eşleşme_modu])",
        syntaxEn: "TEXTAFTER(text, delimiter, [instance_num], [match_mode])",
        exampleTr: "=METİNDENSONRA(A2; \"-\")",
        exampleEn: "=TEXTAFTER(A2, \"-\")"
    },
    {
        tr: "EĞERORTALAMA",
        en: "AVERAGEIF",
        category: "math",
        desc: "Belirli bir tek ölçütü karşılayan hücrelerin aritmetik ortalamasını hesaplar.",
        syntaxTr: "EĞERORTALAMA(aralık; ölçüt; [ortalama_aralığı])",
        syntaxEn: "AVERAGEIF(range, criteria, [average_range])",
        exampleTr: "=EĞERORTALAMA(A2:A10; \"CNC-1\"; C2:C10)",
        exampleEn: "=AVERAGEIF(A2:A10, \"CNC-1\", C2:C10)"
    },
    {
        tr: "ÇOKEĞERORTALAMA",
        en: "AVERAGEIFS",
        category: "math",
        desc: "Birden çok ölçütü karşılayan hücrelerin aritmetik ortalamasını hesaplar.",
        syntaxTr: "ÇOKEĞERORTALAMA(ortalama_aralığı; ölçüt_aralığı1; ölçüt1; ölçüt_aralığı2; ölçüt2; ...)",
        syntaxEn: "AVERAGEIFS(average_range, criteria_range1, criteria1, criteria_range2, criteria2, ...)",
        exampleTr: "=ÇOKEĞERORTALAMA(C2:C10; A2:A10; \"CNC-1\"; B2:B10; \">10\")",
        exampleEn: "=AVERAGEIFS(C2:C10, A2:A10, \"CNC-1\", B2:B10, \">10\")"
    },
    {
        tr: "BOŞLUKSAY",
        en: "COUNTBLANK",
        category: "math",
        desc: "Belirtilen hücre aralığındaki boş (veri içermeyen) hücrelerin sayısını döndürür. Veri kalitesi denetimlerinde boş alanları bulmak için idealdir.",
        syntaxTr: "BOŞLUKSAY(aralık)",
        syntaxEn: "COUNTBLANK(range)",
        exampleTr: "=BOŞLUKSAY(A2:C100)",
        exampleEn: "=COUNTBLANK(A2:C100)"
    },
    {
        tr: "ÖZDEŞ",
        en: "EXACT",
        category: "text",
        desc: "İki metin dizesini karşılaştırır ve büyük/küçük harfe duyarlı olarak tamamen aynı iseler DOĞRU, değilseler YANLIŞ döndürür.",
        syntaxTr: "ÖZDEŞ(metin1; metin2)",
        syntaxEn: "EXACT(text1, text2)",
        exampleTr: "=ÖZDEŞ(A2; B2)",
        exampleEn: "=EXACT(A2, B2)"
    },
    {
        tr: "SAYIYAÇEVİR",
        en: "VALUE",
        category: "text",
        desc: "Sayıyı temsil eden bir metin dizesini gerçek bir sayıya dönüştürür. ERP veya harici sistemlerden aktarılan 'Metin biçimindeki sayılar' hatasını düzeltmede hayati öneme sahiptir.",
        syntaxTr: "SAYIYAÇEVİR(metin)",
        syntaxEn: "VALUE(text)",
        exampleTr: "=SAYIYAÇEVİR(A2)",
        exampleEn: "=VALUE(A2)"
    },
    {
        tr: "BÜYÜK",
        en: "LARGE",
        category: "math",
        desc: "Bir veri kümesindeki en büyük k. değeri (örneğin en büyük 2. veya 3. makine duruş süresi) döndürür.",
        syntaxTr: "BÜYÜK(aralık; k)",
        syntaxEn: "LARGE(array, k)",
        exampleTr: "=BÜYÜK(A2:A50; 2)",
        exampleEn: "=LARGE(A2:A50, 2)"
    },
    {
        tr: "KÜÇÜK",
        en: "SMALL",
        category: "math",
        desc: "Bir veri kümesindeki en küçük k. değeri döndürür.",
        syntaxTr: "KÜÇÜK(aralık; k)",
        syntaxEn: "SMALL(array, k)",
        exampleTr: "=KÜÇÜK(A2:A50; 1)",
        exampleEn: "=SMALL(A2:A50, 1)"
    },
    {
        tr: "EĞİM",
        en: "SLOPE",
        category: "math",
        desc: "Doğrusal regresyon analizinde veri noktaları arasındaki eğilim doğrusunun eğimini (m katsayısını) hesaplar. Talep tahmini, maliyet fonksiyonu ve trend kestirimlerinde temel istatistik fonksiyonudur.",
        syntaxTr: "EĞİM(bilinen_y_ler; bilinen_x_ler)",
        syntaxEn: "SLOPE(known_y's, known_x's)",
        exampleTr: "=EĞİM(B2:B10; A2:A10)",
        exampleEn: "=SLOPE(B2:B10, A2:A10)"
    },
    {
        tr: "KESMENOKTASI",
        en: "INTERCEPT",
        category: "math",
        desc: "Doğrusal regresyon doğrusunun y eksenini kestiği sabit değeri (b katsayısını) hesaplar. Sabit maliyet ve temel üretim seviyesi tespitinde kullanılır.",
        syntaxTr: "KESMENOKTASI(bilinen_y_ler; bilinen_x_ler)",
        syntaxEn: "INTERCEPT(known_y's, known_x's)",
        exampleTr: "=KESMENOKTASI(B2:B10; A2:A10)",
        exampleEn: "=INTERCEPT(B2:B10, A2:A10)"
    },
    {
        tr: "TAHMİN",
        en: "FORECAST",
        category: "math",
        desc: "Mevcut geçmiş değerler ve doğrusal regresyon modelini kullanarak gelecekteki belirli bir x değeri için tahmini y değerini hesaplar.",
        syntaxTr: "TAHMİN(x; bilinen_y_ler; bilinen_x_ler)",
        syntaxEn: "FORECAST(x, known_y's, known_x's)",
        exampleTr: "=TAHMİN(11; B2:B10; A2:A10)",
        exampleEn: "=FORECAST(11, B2:B10, A2:A10)"
    },
    {
        tr: "EĞİLİM",
        en: "TREND",
        category: "math",
        desc: "Doğrusal en küçük kareler yöntemiyle bir eğilim doğrusu boyunca değerleri döndürür. Zaman serisi talep tahminlerinde çoklu gelecek dönem projeksiyonu üretir.",
        syntaxTr: "EĞİLİM(bilinen_y_ler; [bilinen_x_ler]; [yeni_x_ler]; [sabit])",
        syntaxEn: "TREND(known_y's, [known_x's], [new_x's], [const])",
        exampleTr: "=EĞİLİM(B2:B10; A2:A10; A11:A15)",
        exampleEn: "=TREND(B2:B10, A2:A10, A11:A15)"
    },
    {
        tr: "STANDART.SAPMA.P",
        en: "STDEV.P",
        category: "math",
        desc: "Verilen tüm popülasyonu temsil eden veri kümesinin standart sapmasını hesaplar (N tabanlı).",
        syntaxTr: "STANDART.SAPMA.P(sayı1; [sayı2]; ...)",
        syntaxEn: "STDEV.P(number1, [number2], ...)",
        exampleTr: "=STANDART.SAPMA.P(B2:B100)",
        exampleEn: "=STDEV.P(B2:B100)"
    },
    {
        tr: "VARYANS.S",
        en: "VAR.S",
        category: "math",
        desc: "Bir örnekleme dayalı olarak varyansı tahmin eder (N-1 serbestlik dereceli). Proses varyasyon analizinde temel istatistiktir.",
        syntaxTr: "VARYANS.S(sayı1; [sayı2]; ...)",
        syntaxEn: "VAR.S(number1, [number2], ...)",
        exampleTr: "=VARYANS.S(C2:C50)",
        exampleEn: "=VAR.S(C2:C50)"
    },
    {
        tr: "VARYANS.P",
        en: "VAR.P",
        category: "math",
        desc: "Tüm popülasyonu temel alarak varyansı hesaplar (N serbestlik dereceli).",
        syntaxTr: "VARYANS.P(sayı1; [sayı2]; ...)",
        syntaxEn: "VAR.P(number1, [number2], ...)",
        exampleTr: "=VARYANS.P(C2:C100)",
        exampleEn: "=VAR.P(C2:C100)"
    },
    {
        tr: "POISSON.DAĞ",
        en: "POISSON.DIST",
        category: "math",
        desc: "Poisson olasılık dağılımını hesaplar. Belirli bir zaman aralığında arıza sayısı, müşteri varış sıklığı ve giriş kalite kabul örneklemesinde kullanılır.",
        syntaxTr: "POISSON.DAĞ(x; ortalama; kümülatif)",
        syntaxEn: "POISSON.DIST(x, mean, cumulative)",
        exampleTr: "=POISSON.DAĞ(2; 1.5; DOĞRU)",
        exampleEn: "=POISSON.DIST(2, 1.5, TRUE)"
    },
    {
        tr: "BİNOM.DAĞ",
        en: "BINOM.DIST",
        category: "math",
        desc: "Tek terimli binom dağılımı olasılığını döndürür. Kalite kontrol denetimlerinde parti içindeki hatalı ürün sayısı olasılıklarını hesaplar.",
        syntaxTr: "BİNOM.DAĞ(başarı_sayısı; deneme_sayısı; başarı_olasılığı; kümülatif)",
        syntaxEn: "BINOM.DIST(number_s, trials, probability_s, cumulative)",
        exampleTr: "=BİNOM.DAĞ(3; 50; 0.05; DOĞRU)",
        exampleEn: "=BINOM.DIST(3, 50, 0.05, TRUE)"
    },
    {
        tr: "NORM.DAĞ",
        en: "NORM.DIST",
        category: "math",
        desc: "Belirtilen ortalama ve standart sapma için Normal olasılık dağılımını (olasılık yoğunluğu veya kümülatif) hesaplar. Proses yetenek (Cp/Cpk) modellemelerinde esastır.",
        syntaxTr: "NORM.DAĞ(x; ortalama; standart_sapma; kümülatif)",
        syntaxEn: "NORM.DIST(x, mean, standard_dev, cumulative)",
        exampleTr: "=NORM.DAĞ(10.2; 10.0; 0.15; DOĞRU)",
        exampleEn: "=NORM.DIST(10.2, 10.0, 0.15, TRUE)"
    },
    {
        tr: "NORM.S.DAĞ",
        en: "NORM.S.DIST",
        category: "math",
        desc: "Standart Normal dağılımı (ortalaması 0 ve standart sapması 1) kümülatif fonksiyonunu döndürür. Z-skoruna karşılık gelen alan olasılığını verir.",
        syntaxTr: "NORM.S.DAĞ(z; kümülatif)",
        syntaxEn: "NORM.S.DIST(z, cumulative)",
        exampleTr: "=NORM.S.DAĞ(1.96; DOĞRU)",
        exampleEn: "=NORM.S.DIST(1.96, TRUE)"
    },
    {
        tr: "NORM.TERS",
        en: "NORM.INV",
        category: "math",
        desc: "Belirtilen ortalama ve standart sapma için Normal kümülatif dağılımının tersini hesaplar. Emniyet stoku ve tolerans limitleri belirlemede kullanılır.",
        syntaxTr: "NORM.TERS(olasılık; ortalama; standart_sapma)",
        syntaxEn: "NORM.INV(probability, mean, standard_dev)",
        exampleTr: "=NORM.TERS(0.95; 100; 15)",
        exampleEn: "=NORM.INV(0.95, 100, 15)"
    },
    {
        tr: "YÜZDELİK.DİLİM.HARİÇ",
        en: "PERCENTILE.EXC",
        category: "math",
        desc: "0 ile 1 arasındaki (uç noktalar hariç) k. yüzdelik dilim değerini döndürür. İstatistiksel kalite analizlerinde uç değer filtrelemede kullanılır.",
        syntaxTr: "YÜZDELİK.DİLİM.HARİÇ(dizi; k)",
        syntaxEn: "PERCENTILE.EXC(array, k)",
        exampleTr: "=YÜZDELİK.DİLİM.HARİÇ(A2:A100; 0.9)",
        exampleEn: "=PERCENTILE.EXC(A2:A100, 0.9)"
    },
    {
        tr: "DEVRİK_DÖNÜŞÜM",
        en: "TRANSPOSE",
        category: "search",
        desc: "Dikey hücre aralığını yatay, yatay hücre aralığını ise dikey konuma çevirir. Matris çarpımları ve tablo formatı düzenlemede dinamik dizi formülüdür.",
        syntaxTr: "DEVRİK_DÖNÜŞÜM(dizi)",
        syntaxEn: "TRANSPOSE(array)",
        exampleTr: "=DEVRİK_DÖNÜŞÜM(A2:D2)",
        exampleEn: "=TRANSPOSE(A2:D2)"
    },
    {
        tr: "ELEMAN",
        en: "CHOOSE",
        category: "search",
        desc: "Dizin numarasına göre değerler listesinden bir değer seçer. Senaryo analizleri ve dinamik aralık tanımlamalarında kullanılır.",
        syntaxTr: "ELEMAN(dizin_sayısı; değer1; [değer2]; ...)",
        syntaxEn: "CHOOSE(index_num, value1, [value2], ...)",
        exampleTr: "=ELEMAN(2; \"Düşük\"; \"Orta\"; \"Yüksek\")",
        exampleEn: "=CHOOSE(2, \"Low\", \"Medium\", \"High\")"
    },
    {
        tr: "SATIR",
        en: "ROW",
        category: "search",
        desc: "Bir başvurunun satır numarasını döndürür. Otomatik artan sıra numarası oluşturmada sıkça kullanılır.",
        syntaxTr: "SATIR([başvuru])",
        syntaxEn: "ROW([reference])",
        exampleTr: "=SATIR(A5)",
        exampleEn: "=ROW(A5)"
    },
    {
        tr: "SÜTUN",
        en: "COLUMN",
        category: "search",
        desc: "Belirtilen hücre başvurusunun sütun numarasını döndürür.",
        syntaxTr: "SÜTUN([başvuru])",
        syntaxEn: "COLUMN([reference])",
        exampleTr: "=SÜTUN(C1)",
        exampleEn: "=COLUMN(C1)"
    },
    {
        tr: "SATIRSAY",
        en: "ROWS",
        category: "search",
        desc: "Bir dizi veya başvurudaki toplam satır sayısını döndürür. Dinamik tablo boyutlandırmalarında kullanılır.",
        syntaxTr: "SATIRSAY(dizi)",
        syntaxEn: "ROWS(array)",
        exampleTr: "=SATIRSAY(A2:D50)",
        exampleEn: "=ROWS(A2:D50)"
    },
    {
        tr: "SÜTUNSAY",
        en: "COLUMNS",
        category: "search",
        desc: "Bir dizi veya başvurudaki toplam sütun sayısını döndürür.",
        syntaxTr: "SÜTUNSAY(dizi)",
        syntaxEn: "COLUMNS(array)",
        exampleTr: "=SÜTUNSAY(A1:F1)",
        exampleEn: "=COLUMNS(A1:F1)"
    },
    {
        tr: "EHATALIYSA",
        en: "ISERROR",
        category: "logical",
        desc: "Değerin herhangi bir hata (#N/A, #VALUE!, #REF!, #DIV/0!, #NUM!, #NAME?, #NULL!) olup olmadığını denetler ve DOĞRU ya da YANLIŞ döndürür.",
        syntaxTr: "EHATALIYSA(değer)",
        syntaxEn: "ISERROR(value)",
        exampleTr: "=EHATALIYSA(A2/B2)",
        exampleEn: "=ISERROR(A2/B2)"
    },
    {
        tr: "ESAYIYSA",
        en: "ISNUMBER",
        category: "logical",
        desc: "Hücre içeriğinin sayısal bir değer olup olmadığını denetler. Veri doğrulama ve temizleme filtrelerinde yaygın kullanılır.",
        syntaxTr: "ESAYIYSA(değer)",
        syntaxEn: "ISNUMBER(value)",
        exampleTr: "=ESAYIYSA(A2)",
        exampleEn: "=ISNUMBER(A2)"
    },
    {
        tr: "EMETİNSE",
        en: "ISTEXT",
        category: "logical",
        desc: "Hücre içeriğinin metin biçiminde olup olmadığını denetler.",
        syntaxTr: "EMETİNSE(değer)",
        syntaxEn: "ISTEXT(value)",
        exampleTr: "=EMETİNSE(A2)",
        exampleEn: "=ISTEXT(A2)"
    },
    {
        tr: "EBOŞSA",
        en: "ISBLANK",
        category: "logical",
        desc: "Hücrenin tamamen boş olup olmadığını denetler. Boş bırakılan zorunlu form alanlarını yakalamada kullanılır.",
        syntaxTr: "EBOŞSA(değer)",
        syntaxEn: "ISBLANK(value)",
        exampleTr: "=EBOŞSA(A2)",
        exampleEn: "=ISBLANK(A2)"
    },
    {
        tr: "DOĞRU",
        en: "TRUE",
        category: "logical",
        desc: "Mantıksal DOĞRU değerini döndürür. Mantık ve koşul karşılaştırmalarında doğrudan kullanılır.",
        syntaxTr: "DOĞRU()",
        syntaxEn: "TRUE()",
        exampleTr: "=EĞER(A2>50; DOĞRU(); YANLIŞ())",
        exampleEn: "=IF(A2>50, TRUE(), FALSE())"
    },
    {
        tr: "YANLIŞ",
        en: "FALSE",
        category: "logical",
        desc: "Mantıksal YANLIŞ değerini döndürür.",
        syntaxTr: "YANLIŞ()",
        syntaxEn: "FALSE()",
        exampleTr: "=EĞER(A2<0; YANLIŞ(); DOĞRU())",
        exampleEn: "=IF(A2<0, FALSE(), TRUE())"
    }
];
