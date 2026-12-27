# SKF Veritabanı Alan Analizi ve Devir

**Durum: Kısmi analiz.** Bu belge üretim için onaylanmış tasarım veya eksiksiz alan envanteri değildir. Tüm dosyalar satır satır doğrulanmadı; alan matrisi, bütün tablo kısıtları ve çekirdek tabloların Oracle DDL'si tamamlanmalıdır. Sürüm, `06-Haziran/app.py:29` uyarınca v1.3.11'dir. Aşağıdaki bulgular sentetiktir; gerçek müşteri veya fatura değerleri içermez.

## BÖLÜM 1: Uçtan uca veri akışı

```text
Dağıtım dosyaları + mapping → okuma ve normalizasyon → filtreleme
→ (normalize ETSO, bölge) agregasyonu → düzeltme → ENO zenginleştirme
→ dağıtım özeti ───────────────────────────────────────────────┐
Bizim fatura kaynakları + SKB → fatura karşılaştırma görünümü ─┤
Uzlaştırma tüketim ve GES üretimi ──────────────────────────────┘
→ karşılaştırma, tüketim raporu, diğer bedel aktarımı, Excel çıktıları
```

Kaynak: `extract_and_compare.py:1612-2003,2004-2653,2887-2996`, `app.py:2408-2444,2627-2896,3825-4097,5505-5665,6128-6718,6994-7357,9550-9738`. Ham satırdan dağıtımda ETSO ve bölge düzeyine geçilir; bölge fatura icmali ETSO düzeyinde agregasyon yapar. Bağımsız çalıştırma ve kaynakları birbirine bağlayan DB yapısı mevcut uygulama özelliği değil, tasarım önerisidir.

## BÖLÜM 2: Alan envanteri ve öncelik

Aşağıdaki tablo yalnız doğrulanmış örnek alanları içerir. T1 finansal çekirdek, T2 izlenebilirlik, T3 yapılandırma, T4 sunum/geçicidir. Tip ve nullable tercihleri öneridir. Boş ETSO mümkün olduğu için dağıtım özetinde NOT NULL varsayılmamalıdır.

| # | Kaynak Modül / Çıktı | Uygulamadaki Alan Adı | Önerilen DB Tablosu | Önerilen DB Kolon Adı (SNAKE_CASE) | Önerilen Veri Tipi (Oracle & ANSI SQL) | Nullable? | Öncelik (Tier 1-4) | Hesaplama / Dönüşüm Kuralı | Kod Referansı (Dosya:Fonksiyon) | Kritik Notlar / Edge-Case |
|---|---|---|---|---|---|---|---|---|---|---|
| 1 | Dağıtım | Dağıtım Bölgesi | SKF_DAGITIM_OZET | BOLGE_ADI | VARCHAR2(100) / VARCHAR(100) | Evet | T1 | Bölge normalizasyonu | extract_and_compare.py:process_all_regions:2311-2326 | Referans kimliği önerilir |
| 2 | Dağıtım | Etso Kodu | SKF_DAGITIM_OZET | ETSO_KAYNAK | VARCHAR2(128) / VARCHAR(128) | Evet | T1 | Normalize anahtar ayrı | extract_and_compare.py:normalize_etso_kodu:451-483 | Boş ve kök çakışmaları mümkün |
| 3 | ENO | Sayaç ID | SKF_DAGITIM_OZET | SAYAC_ID | VARCHAR2(128) / VARCHAR(128) | Evet | T1 | ENO eşlemesi | extract_and_compare.py:enrich_from_eno_file:2887-2986 | Eşleşmeyebilir |
| 4 | Dağıtım | Müşteri | SKF_DAGITIM_OZET | MUSTERI_ADI | VARCHAR2(512) / VARCHAR(512) | Evet | T1 | İlk dolu; ENO ile doldurulabilir | extract_and_compare.py:process_all_regions:2311-2539 | Hassas veri |
| 5 | Dağıtım | Tarife Grubu | SKF_DAGITIM_OZET | TARIFE_GRUBU | VARCHAR2(200) / VARCHAR(200) | Evet | T1 | Bölge ve mapping düzeltmeleri | extract_and_compare.py:process_all_regions:2339-2475 | Ham değer ayrıca korunmalı |
| 6 | Dağıtım | AG OG | SKF_DAGITIM_OZET | GERILIM_TIPI | VARCHAR2(100) / VARCHAR(100) | Evet | T1 | Düzeltme | extract_and_compare.py:process_all_regions:2358-2475 | Kaynak değeri korunmalı |
| 7 | Dağıtım | TERİM | SKF_DAGITIM_OZET | TERIM | VARCHAR2(100) / VARCHAR(100) | Evet | T1 | Bölgeye bağlı düzeltme | extract_and_compare.py:process_all_regions:2373-2475 | Boş olabilir |
| 8 | Dağıtım | Güç kW | SKF_DAGITIM_OZET | GUC_KW | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Grup maksimumu | extract_and_compare.py:process_all_regions:2490-2539 | Ölçek iş onayı gerektirir |
| 9 | Dağıtım | KURULU GÜÇ | SKF_DAGITIM_OZET | KURULU_GUC | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Grup maksimumu | extract_and_compare.py:process_all_regions:2490-2539 | Birim doğrulanmalı |
| 10 | Dağıtım | Aktif Enerji Tüketim (kWh) | SKF_DAGITIM_OZET | AKTIF_TUKETIM_KWH | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Grup toplamı | extract_and_compare.py:read_excel_content:1759-1795 | P + R bölgesel kuralı |
| 11 | Dağıtım | Dağıtım Bedeli(TL) | SKF_DAGITIM_OZET | DAGITIM_BEDELI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Grup toplamı | extract_and_compare.py:read_excel_content:1763-1785 | Negatif korunur |
| 12 | Dağıtım | Güç Bedeli(TL) | SKF_DAGITIM_OZET | GUC_BEDELI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Grup toplamı | extract_and_compare.py:process_all_regions:2490-2539 | |
| 13 | Dağıtım | Güç Aşım Bedeli (TL) | SKF_DAGITIM_OZET | GUC_ASIM_BEDELI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Grup toplamı | extract_and_compare.py:process_all_regions:2490-2539 | |
| 14 | Dağıtım | Reaktif Bedel (TL) | SKF_DAGITIM_OZET | REAKTIF_BEDEL_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Eşlenen reaktifleri topla | core/reactive_calculator.py:calculate_reactive_totals:15-62 | |
| 15 | Dağıtım | İlk Reaktif | SKF_DAGITIM_OZET | ILK_REAKTIF_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Sayı ile X bayrağı ayrılır | core/reactive_calculator.py:calculate_reactive_totals:15-62 | X kaynakta aynı alandadır |
| 16 | Dağıtım | Standart Dışı Tutar (TL) | SKF_DAGITIM_OZET | STANDART_DISI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Eşlenen alanların toplamı | extract_and_compare.py:add_extended_financial_fields:1453-1472 | Mapping özelliğine bağlı |
| 17 | Dağıtım | Tazminat Bedeli | SKF_DAGITIM_OZET | TAZMINAT_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Eşlenen tazminatlar toplamı | extract_and_compare.py:add_extended_financial_fields:1453-1472 | Mapping özelliğine bağlı |
| 18 | Dağıtım | FATURA_TURU | SKF_DAGITIM_HAM_SATIR | FATURA_TURU | VARCHAR2(100) / VARCHAR(100) | Evet | T2 | Kaynak hücre | extract_and_compare.py:read_excel_content:1738-1791 | XLSX yolunda yardımcı alan |
| 19 | Dağıtım | FATURA_NO | SKF_DAGITIM_HAM_SATIR | FATURA_NO | VARCHAR2(128) / VARCHAR(128) | Evet | T2 | Kaynak hücre | extract_and_compare.py:read_excel_content:1738-1791 | Nihai standart kolon değildir |
| 20 | Excel | KDV Matrahı (TL) | SKF_DAGITIM_OZET | KDV_MATRAHI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Dağıtım + güç + aşım + reaktif | extract_and_compare.py:save_to_excel:3052-3059 | Snapshot veya view kararı gerekli |
| 21 | Excel | KDV | SKF_DAGITIM_OZET | KDV_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Matrah × 0,2 | extract_and_compare.py:save_to_excel:3055-3057 | Oran kodda sabit |
| 22 | Excel | Toplam (TL) | SKF_DAGITIM_OZET | TOPLAM_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Matrah + KDV + ilk reaktif | extract_and_compare.py:save_to_excel:3055-3059 | X metin değerinin formül etkisi doğrulanmalı |
| 23 | UI | Maskeli ETSO | — | — | — | — | T4 | Gösterim | app.py:mask_etso:1590-1603 | DB anahtarı değildir |
| 24 | UI | Session state ve Excel renkleri | — | — | — | — | T4 | Sunum ve geçici durum | app.py:initialize_session_state:1871-1916 | İş verisi olarak saklanmaz |


Ek doğrulanmış rapor alanları:

| # | Kaynak Modül / Çıktı | Uygulamadaki Alan Adı | Önerilen DB Tablosu | Önerilen DB Kolon Adı (SNAKE_CASE) | Önerilen Veri Tipi (Oracle & ANSI SQL) | Nullable? | Öncelik (Tier 1-4) | Hesaplama / Dönüşüm Kuralı | Kod Referansı (Dosya:Fonksiyon) | Kritik Notlar / Edge-Case |
|---|---|---|---|---|---|---|---|---|---|---|
| 25 | Bizim bölge fatura | Aktif Enerji TL | SKF_BIZIM_FATURA_OZET | AKTIF_ENERJI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 26 | Bizim bölge fatura | Dağıtım Bedeli | SKF_BIZIM_FATURA_OZET | DAGITIM_BEDELI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 27 | Bizim bölge fatura | Güç Bedeli | SKF_BIZIM_FATURA_OZET | GUC_BEDELI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 28 | Bizim bölge fatura | Güç aşım Bedeli | SKF_BIZIM_FATURA_OZET | GUC_ASIM_BEDELI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 29 | Bizim bölge fatura | Reaktif Bedel | SKF_BIZIM_FATURA_OZET | REAKTIF_BEDEL_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 30 | Bizim bölge fatura | BTV | SKF_BIZIM_FATURA_OZET | BTV_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 31 | Bizim bölge fatura | Fiyat Farkı | SKF_BIZIM_FATURA_OZET | FIYAT_FARKI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 32 | Bizim bölge fatura | Kdv | SKF_BIZIM_FATURA_OZET | KDV_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 33 | Bizim bölge fatura | KDV Matrahı | SKF_BIZIM_FATURA_OZET | KDV_MATRAHI_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 34 | Bizim bölge fatura | TOPLAM | SKF_BIZIM_FATURA_OZET | TOPLAM_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | SUM | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 35 | Bizim bölge fatura | Kurulu Güç | SKF_BIZIM_FATURA_OZET | KURULU_GUC_KW | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | MAX | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 36 | Bizim bölge fatura | Sözleşme Gücü | SKF_BIZIM_FATURA_OZET | SOZLESME_GUC_KW | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | MAX | app.py:add_region_invoice_summary_worksheet:2695-2800 | Bölge icmalinde ETSO bazında; iptal tarihi dolu satırlar elenir. |
| 37 | Tüketim raporu | Düzenlenen Fatura Tüketimi (kWh) | SKF_TUKETIM_MUTABAKAT | BIZIM_TUKETIM_KWH | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | ETSO bazında | app.py:build_ges_consumption_difference_rows:5505-5543; build_ges_consumption_difference_report:5551-5633 | Eksikliği ayrı bayrakla koruyun. |
| 38 | Tüketim raporu | Dağıtımın İlettiği Tüketim (kWh) | SKF_TUKETIM_MUTABAKAT | DAGITIM_TUKETIM_KWH | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | ETSO bazında | app.py:build_ges_consumption_difference_rows:5505-5543; build_ges_consumption_difference_report:5551-5633 | Eksikliği ayrı bayrakla koruyun. |
| 39 | Tüketim raporu | Uzlaştırma Tüketimi (kWh) | SKF_TUKETIM_MUTABAKAT | UZLASTIRMA_KWH | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | MWh × 1000 | app.py:build_ges_consumption_difference_rows:5505-5543; build_ges_consumption_difference_report:5551-5633 | Eksikliği ayrı bayrakla koruyun. |
| 40 | Tüketim raporu | GES Üretimi (kWh) | SKF_TUKETIM_MUTABAKAT | GES_URETIM_KWH | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | ETSO bazında | app.py:build_ges_consumption_difference_rows:5505-5543; build_ges_consumption_difference_report:5551-5633 | Eksikliği ayrı bayrakla koruyun. |
| 41 | Tüketim raporu | Uzlaştırma - Dağıtım Farkı (kWh) | SKF_TUKETIM_MUTABAKAT | UZL_DAGITIM_FARK_KWH | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Uzlaştırma − dağıtım | app.py:build_ges_consumption_difference_rows:5505-5543; build_ges_consumption_difference_report:5551-5633 | Eksikliği ayrı bayrakla koruyun. |
| 42 | Tüketim raporu | Kalan Fark (kWh) | SKF_TUKETIM_MUTABAKAT | KALAN_FARK_KWH | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Uzlaştırma − dağıtım − GES | app.py:build_ges_consumption_difference_rows:5505-5543; build_ges_consumption_difference_report:5551-5633 | Eksikliği ayrı bayrakla koruyun. |
| 43 | Tüketim raporu | Açıklama | SKF_TUKETIM_MUTABAKAT | ACIKLAMA | VARCHAR2(1000) / VARCHAR(1000) | Evet | T1 | Kaynak eksiklik durumu | app.py:build_ges_consumption_difference_rows:5505-5543; build_ges_consumption_difference_report:5551-5633 | Eksikliği ayrı bayrakla koruyun. |
| 44 | Diğer bedel aktarımı | Pmum ID | SKF_DIGER_BEDEL_FARK | SAYAC_ID | VARCHAR2(128) / VARCHAR(128) | Evet | T1 | Dağıtım sayaç ID | app.py:build_fee_difference_transfer_workbook:7059-7116,7264-7340 | Şablon kalem eşlemesi ve eşleşen sayaç gereklidir. |
| 45 | Diğer bedel aktarımı | Kalem ID | SKF_DIGER_BEDEL_FARK | KALEM_ID | VARCHAR2(128) / VARCHAR(128) | Evet | T1 | ID sayfası | app.py:build_fee_difference_transfer_workbook:7059-7116,7264-7340 | Şablon kalem eşlemesi ve eşleşen sayaç gereklidir. |
| 46 | Diğer bedel aktarımı | Bedel Tipi | SKF_DIGER_BEDEL_FARK | BEDEL_TIPI | VARCHAR2(128) / VARCHAR(128) | Evet | T1 | ID sayfası | app.py:build_fee_difference_transfer_workbook:7059-7116,7264-7340 | Şablon kalem eşlemesi ve eşleşen sayaç gereklidir. |
| 47 | Diğer bedel aktarımı | Tuketim | SKF_DIGER_BEDEL_FARK | TUKETIM | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Bu aktarımda boş | app.py:build_fee_difference_transfer_workbook:7059-7116,7264-7340 | Şablon kalem eşlemesi ve eşleşen sayaç gereklidir. |
| 48 | Diğer bedel aktarımı | Birim Fiyat | SKF_DIGER_BEDEL_FARK | BIRIM_FIYAT | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Bu aktarımda boş | app.py:build_fee_difference_transfer_workbook:7059-7116,7264-7340 | Şablon kalem eşlemesi ve eşleşen sayaç gereklidir. |
| 49 | Diğer bedel aktarımı | Tutar | SKF_DIGER_BEDEL_FARK | TUTAR_TL | NUMBER(24,6) / DECIMAL(24,6) | Evet | T1 | Fark iki ondalığa yuvarlanır | app.py:build_fee_difference_transfer_workbook:7059-7116,7264-7340 | Şablon kalem eşlemesi ve eşleşen sayaç gereklidir. |
| 50 | Diğer bedel aktarımı | Aciklama | SKF_DIGER_BEDEL_FARK | ACIKLAMA | VARCHAR2(1000) / VARCHAR(1000) | Evet | T1 | Bu aktarımda boş | app.py:build_fee_difference_transfer_workbook:7059-7116,7264-7340 | Şablon kalem eşlemesi ve eşleşen sayaç gereklidir. |
| 51 | Diğer bedel aktarımı | Makbuz No | SKF_DIGER_BEDEL_FARK | MAKBUZ_NO | VARCHAR2(128) / VARCHAR(128) | Evet | T1 | Bu aktarımda boş | app.py:build_fee_difference_transfer_workbook:7059-7116,7264-7340 | Şablon kalem eşlemesi ve eşleşen sayaç gereklidir. |

Diğer bedel aktarımı dört fark tipini kullanır: dağıtım, güç, güç aşım ve reaktif. Eşleşmeyen kayıtlar ve sayaç ID'si bulunmayanlar atlanır; reaktif dışındaki farklarda iki ondalığa yuvarlama sonrası mutlak tutar 10 TL veya daha küçükse atlanır, reaktifte yalnız sıfır atlanır. Atlanma neden ve sayaçlarının ayrı T2 audit tablosunda saklanması önerilir (`app.py:build_fee_difference_transfer_workbook:7078-7116,7278-7327`).

## BÖLÜM 3: Önerilen mimari ve ERD

Öneri: `SKF_ISLEM_OTURUMU` → `SKF_GIRDI_DOSYA` → dağıtım ve bizim fatura ham satırları → ilgili özetler → mutabakat, tüketim ve diğer bedel sonuçları. ENO, SKB ve mapping dönem/versiyon snapshot'ları; uyarı ve bölge özetleri ayrı tutulmalıdır. Her tabloya surrogate PK, kaynaklara FK ve sorguya göre run/bölge/ETSO indeksleri gerekir. Boş ETSO ve kök çakışmaları nedeniyle doğal anahtara doğrudan UNIQUE konmamalıdır. Her karşılaştırma iki ayrı kaynak snapshot kimliğine bağlanmalıdır. Tablo bazında tam PK/FK/unique/index matrisi henüz doğrulanmamıştır.


### Önerilen anahtar ve indeks matrisi

Aşağıdaki tasarım öneridir; uygulamada DB nesneleri mevcut değildir. NULL ETSO kayıtlarının ve eşleşmeyen satırların ayrı kalması için teknik anahtarlar kullanılır. Dosya/sayfa/satır eşsizliği, aynı dosyanın birden çok formatta yorumlanması halinde işlem sürümünü de kapsamalıdır.

| Tablo | PK | FK | Önerilen UNIQUE | Önerilen indeks ve granülarite |
|---|---|---|---|---|
| SKF_ISLEM_OTURUMU | RUN_ID | — | Yok; bir dönem birden çok run alır | DONEM, CALISTIRMA_MODU, DURUM; run başına bir satır |
| SKF_GIRDI_DOSYA | DOSYA_ID | RUN_ID → işlem | Yok; aynı dosya birden çok rolde gelebilir | RUN_ID, KAYNAK_TURU; dosya başına |
| SKF_DAGITIM_HAM_SATIR | HAM_ID | DOSYA_ID → dosya | DOSYA_ID, SAYFA_ADI, SATIR_NO; kaynak satır kimliği biliniyorsa | RUN_ID yerine dosya FK; ham satır başına |
| SKF_BIZIM_FATURA_HAM | HAM_ID | DOSYA_ID → dosya | DOSYA_ID, SAYFA_ADI, SATIR_NO | ETSO_KAYNAK; kaynak satır başına |
| SKF_DAGITIM_OZET | DAGITIM_ID | RUN_ID → işlem | ETSO boşlukları ve olası kök çakışmaları nedeniyle doğal UNIQUE önerilmez | RUN_ID, BOLGE_ADI, ETSO_ANAHTAR; agrega başına |
| SKF_BIZIM_FATURA_OZET | BIZIM_ID | RUN_ID → işlem | Format ve kaynak satır granülaritesi onaylanana kadar yok | RUN_ID, ETSO_ANAHTAR; fatura görünüm satırı başına |
| SKF_MUTABAKAT_SONUC | MUTABAKAT_ID | RUN_ID, BIZIM_ID, DAGITIM_ID | Yok; birden çok eşleşme ve eşleşmeyen kayıt korunur | RUN_ID, ETSO_ANAHTAR; karşılaştırma satırı başına |
| SKF_DIGER_BEDEL_FARK | FARK_ID | MUTABAKAT_ID → sonuç | MUTABAKAT_ID, FARK_TURU; şablon tip sürümleme onayına bağlı | MUTABAKAT_ID; dört tipten biri başına |
| SKF_TUKETIM_MUTABAKAT | TUKETIM_ID | RUN_ID → işlem | Yok; birleşme ve kaynak çoğulluğu doğrulanmalı | RUN_ID, ETSO_ANAHTAR; tüketim raporu satırı başına |
| SKF_RUN_UYARI_ANOMALI | UYARI_ID | RUN_ID → işlem, DOSYA_ID → dosya opsiyonel | Yok; tekrarlanan bulgular ayrı kanıttır | RUN_ID, UYARI_TIPI; bulgu başına |
| SKF_RUN_BOLGE_OZET | OZET_ID | RUN_ID → işlem | RUN_ID, BOLGE_ADI | RUN_ID; bölge başına |
| SKF_REF_KESIN_LISTE_ENO | ENO_ID | DOSYA_ID → dosya | Yok; kaynak çakışmaları korunmalı | DOSYA_ID, EIC_KODU ve SAYAC_ID; kaynak satır başına |
| SKF_REF_SISTEM_KULLANIM_BEDELI | SKB_ID | DOSYA_ID → dosya | Kaynak satır kimliği ve tarife versiyonu kararlaştırılmalı | DOSYA_ID, TARIFE_GRUBU; fiyat satırı başına |

Konfigürasyon için bölge, bölge alias, kolon eşleme, değer düzeltme, Sayax tarifesi ve bölge kuralı önerilir. Bunların sürüm/geçerlilik anahtarları ve çakışma politikaları iş onayı gerektirdiğinden aşağıdaki DDL'ye dahil edilmemiştir.


Eklenen nesneler: `SKF_DAGITIM_SATIR_IZ` ve `SKF_BIZIM_FATURA_SATIR_IZ` için PK IZ_ID, ilgili ham ve özet FK'leri, üçlü UNIQUE ve özet FK indeksi; `SKF_KURAL_SNAPSHOT` için PK SNAPSHOT_ID, RUN_ID FK ve run/tür/hash UNIQUE; `SKF_KURAL_SNAPSHOT_DETAY` için PK DETAY_ID, snapshot FK ve tür indeksi; `SKF_AKTIF_YAYIN` için PK YAYIN_ID, RUN_ID FK ve dönem/veri kümesi UNIQUE; `SKF_YAYIN_GECMISI` için PK GECMIS_ID, eski/yeni RUN_ID FK'leri ve dönem/küme/zaman indeksi; `SKF_RUN_KAYNAK_SNAPSHOT` için PK BAG_ID, sonuç ve kaynak RUN_ID FK'leri ve rol bazlı UNIQUE önerilir. Genel kural detayında aynı hücreden türeyen birden fazla mantıksal kural olabileceğinden henüz doğal UNIQUE konmamıştır.


### Bölge izolasyonu için hedef mimari ve güvenlik sözleşmesi

**Kritik geçiş şartı:** Aşağıdaki izolasyon modeli mevcut 20 tablolu taslaktan daha sıkıdır. Önceki DDL'de birçok tabloda yalnız `BOLGE_ADI` vardır veya bölge alanı yoktur; o DDL doğrudan çok bölgeli üretimde kullanılmamalıdır. Buradaki ek SQL yalnız izolasyon iskeletidir, eski tabloların tümünü bölge anahtarıyla yeniden tanımlamaz.

**Sınıflandırma.** Bölgesel çalışma, girdi dosyası, ham satır, özet, karşılaştırma, tüketim, iz köprüsü, bölge özeti, uyarı ve yayın tablolarının her satırı tek bir `BOLGE_ID` sahibidir. Birden fazla bölge içeren fiziksel yükleme, ortak dosya nesnesi ve her bölgeye ayrılmış kaynak parçası olarak modellenir; global nesnenin içeriği bölgesel kullanıcıya doğrudan açılmaz. Merkezi kullanıcıya verilen çok bölge yetkisi açık üyeliklerle tanımlanır; merkez rolü tek başına tüm veriyi göstermez. SKB, mapping ve EPİAŞ referansları ancak gerçekten ortaksa global okunur; bölgeye özel veya kişisel/ticari veri içeren referanslar bölgesel korumaya alınır. Bir kişinin hesabı ve izin tablosu yalnız yetki yöneticisince okunabilir.

**Sahiplik ve bütünlük.** Bölgesel her tabloda `BOLGE_ID NOT NULL`, `DONEM CHAR(6) NOT NULL`, `RUN_ID NOT NULL` hedeflenir. Bölge adı görüntü alanıdır; join ve erişim anahtarı sabit teknik `BOLGE_ID` ve değişmez `BOLGE_KODU`dur. Run üzerinde `UNIQUE (BOLGE_ID,DONEM,RUN_ID)`; çocuk üzerinde aynı üçlüyle bileşik FK kurulur. Kaynak–özet köprüleri, her iki ebeveyne `(BOLGE_ID,DONEM,<ID>)` bileşik FK ile bağlanır; böylece farklı bölgelerin ID'leri aynı köprüye eklenemez. Bu kısıtlar gerçek hedef DDL'ye tablo tablo uygulanmalıdır; yalnız filtreli SELECT yeterli değildir.

**Karantina.** Bölge güvenilir biçimde saptanamıyorsa satır bölgesel iş tablosuna alınmaz. Üst düzey karantina deposu ve yükleme yöneticisi rolüyle işlem yapılır; ham dosya/konum, neden ve çözüm kararı kaydedilir. Tanımlı olmayan bir bölgeye veya bölgesel kullanıcıya geçici erişim verilmez. Kimliksiz fakat bölgesi bilinen satır bölgesel ham katmanda elenme nedeni ile tutulabilir. Boş ETSO ile boş bölge aynı sorun değildir.

**Yetki akışı.** Uygulama kimliği kurumsal kimlik sağlayıcıdan doğrulanır; sunucu, kullanıcı–bölge yetkisini yetki deposundan okur. İstemcinin gönderdiği bölge değeri tek başına yetki değildir. Veritabanı bağlantısı açılırken ve her havuz devrinde bağlam temizlenir, yetkili sunucu kodu kullanıcıyı ve seçilen yetkili bölgeyi kurar; iş bitince bağlam ve transaction temizlenir. Bölge yetkisi yoksa veya bağlam eksikse sorgu sıfır satır döndürür ve yazma reddedilir. Doğrudan tablo erişimi, VPD muafiyeti, sahibi üzerinden yetki zinciri, rapor servisi, batch hesabı, dışa aktarım ve BI servis hesapları ayrıca denetlenir. Cross-region rapor yalnız her kaynak bölgeye açık yetkili merkez hesabında ve denetimli özet görünümünde yapılır.

**Oracle VPD.** Bölgesel tabloların tamamına aynı fail-closed policy ailesi bağlanır; SELECT, INSERT, UPDATE ve DELETE kapsanır, `update_check => TRUE` ile yazılan satır da kontrol edilir. VPD policy işlevi yetkiyi güvenilir uygulama bağlamı ve bölge üyeliğinden üretir; istemci girdisi SQL parçası olarak birleştirilmez. Rol değişimi veya yetki iptali sonrası bağlantı havuzundaki bağlam güncellenmeli; policy önbellek tipi bu değişiklikleri göz ardı etmeyecek şekilde seçilmelidir. `EXEMPT ACCESS POLICY` ve şema sahibi ayrıcalıkları yalnız kontrol edilen yönetim hesaplarında bulunmalıdır. Denetim tablosuna kullanıcı, yetki bağlamı, bölge, run, işlem, sonuç ve zaman yazılmalı; erişim reddi ve dışa aktarma da denetlenmelidir. Denetim kayıtlarına bölgesel iş verisi kopyalamayın.

**Zorunlu güvenlik kabul testleri.** A kullanıcısı kendi bölgesindeki SELECT/INSERT/UPDATE/DELETE işlemlerinde yetkili, B bölgesinde ve boş bağlamda yetkisiz olmalı; köprüye A ham satırı ile B özeti FK nedeniyle yazılamamalı; havuzda önceki kullanıcının bağlamı temizlenmeli; kullanıcı izin iptali yeni sorguya yansımalı; çok bölgeli merkez kullanıcı yalnız açıkça yetkili olduğu bölgeleri görmeli; karantina ve global referans yetkileri ayrı denenmelidir. Testler gerçek Oracle ortamında, servis hesapları ve rapor bağlantıları dahil çalıştırılmalıdır.


### Güvenlik ve bütünlük için uygulanacak hedef anahtar sözleşmesi

1. `SKF_BOLGE` bölge kimliğinin tek kaynağıdır. Bölgesel `SKF_ISLEM_OTURUMU` satırı `BOLGE_ID`, `DONEM`, `RUN_ID` alanlarını zorunlu tutar ve `UNIQUE (BOLGE_ID,DONEM,RUN_ID)` sağlar. Birden fazla bölge içeren işlem, bölgesel alt run'lara ayrılır; merkezdeki orkestrasyon ayrı global kayıttır.
2. Girdi dosyası, ham satır, dağıtım ve fatura özetleri, sonuç, uyarı, iz köprüleri, dönemsel bölge referansı ve bölgesel yayın satırlarının tamamı aynı üç alanı taşır. Her biri run'a bu üç alanla FK verir. Dağıtım ham satır ve özet sırasıyla `UNIQUE (BOLGE_ID,DONEM,HAM_ID)` ve `UNIQUE (BOLGE_ID,DONEM,DAGITIM_ID)` taşır; iz köprüsünün her iki FK'si aynı `BOLGE_ID,DONEM` değerlerini kullanır. Aynı kural bizim fatura için uygulanır. Böylece VPD atlatılsa bile farklı bölge veya dönemin satırları bağlanamaz.
3. Karşılaştırma sonuç run'ı, dağıtım ve fatura kaynak run'larından ayrı olabilir. Bu yüzden sonuçta tek `RUN_ID` üzerinden her iki kaynak run'a aynı kimlikle FK zorlamak doğru değildir. Sonuç satırında `DAGITIM_RUN_ID` ve `FATURA_RUN_ID` ayrı tutulur; ebeveynlere `(BOLGE_ID,DONEM,DAGITIM_RUN_ID,DAGITIM_ID)` ve `(BOLGE_ID,DONEM,FATURA_RUN_ID,BIZIM_ID)` bileşik FK ile gidilir. Eşleşmeyen tarafta hem o tarafın run hem kayıt ID'si NULL olmalı; birinin dolu diğerinin boş olması CHECK ile reddedilmelidir.
4. Yayın işaretçisinin doğal UNIQUE anahtarı `(BOLGE_ID,DONEM,VERI_KUMESI)`dir. Güncelleme ve geçmiş satırı aynı transaction içindedir. İlk yayın UNIQUE çakışması yeniden deneme ile çözülür; seçilen run'ın başarılı, aynı bölge ve dönemde ve istenen veri kümesine uygun olması güvenilir işlem yordamınca doğrulanır. Aynı işaretçi için birden fazla aktif bayraklı satır tutmak gerekmez.
5. Ortak SKB/mapping sürümleri global tutulabilir; sayaç, abone ve ETSO içeren ENO/EPİAŞ verisi otomatik global kabul edilemez. Global snapshot ile bölgesel kaynağın ilişkisi açık tip ve erişim izniyle kurulmalıdır. Bölgesi saptanamayan kaynak için bölgesel tablolara NULL bölge yazılmaz; erişimi yalnız veri yöneticisine verilen karantinaya alınır.
6. Erişim kontrolü uygulama filtresine bırakılmaz. Güvenilir kimlik doğrulama ve yetki doğrulaması sonrası session context kurulur; havuz iadesinde ve devrinde context silinir. VPD her bölgesel tablo için SELECT, INSERT, UPDATE, DELETE ve yazılan değerin kontrolünü kapsar. Yönetici/şema sahibi/VPD muafiyeti ve rapor/ETL hesapları ayrıca denetlenir. İstemcinin verdiği bölge kodu tek başına güvenilir yetki değildir.

Bu sözleşme aşağıdaki eski DDL'de henüz tüm tablolara uygulanmamıştır; şema dönüşümü ve gerçek Oracle üzerinde pozitif/negatif güvenlik testleri tamamlanmadan çok bölgeli üretime açılmamalıdır.

## BÖLÜM 4: Edge-case ve kod kanıtları

- `filter_extracted_data` ETSO ve müşteri ikisi de boşsa kaydı eler; yalnız pozitif dağıtım bedeli 10 milyar TL'yi aşarsa bozuk olarak eler ve negatifleri korur (`extract_and_compare.py:1912-2001`). UI denetimindeki en az 10 milyon TL yüksek tutar değerlendirmesi ile 50 milyar TL başka audit sınırıdır (`app.py:99-101,1729-1862`).
- `normalize_etso_kodu` sayısal kök çıkarırken baş sıfırları kaldırır; `reconciliation_etso_key` alfanümerik değeri korur. Aynı anahtar değillerdir (`extract_and_compare.py:451-483`, `app.py:3810-3822`). Ham EIC, ETSO ve sayaç ID metin olarak korunmalı, normalize anahtar ve çakışma durumu ayrı tutulmalıdır.
- Sakarya'da reaktif alan gruplarından herhangi birinde X görülmesi ilk reaktifin X dönmesine yol açar (`core/reactive_calculator.py:15-62`). Sayısal değer, X bayrağı ve ham hücre ayrılmalıdır.
- Sayı temizleyici parantezli ve sondan eksili değerleri işler. Sayı biçimi belirsizliklerini çözmek için ham metni koruyun (`core/number_cleaner.py:34-103`).
- Akdeniz XLSX okuyucusu açma-kesme sütununu dağıtım bedeline ekler; mapping kitabındaki Başlıklar sayfasının Akdeniz satırı aynı başlığı Standart Dışı-1 konumunda içerir. Sütun harfi boş olsa da başlık üzerinden çözülürse standart dışı toplamına da girer (`new_mapping_parser.py:286-320`, `extract_and_compare.py:1363-1408,1453-1472,1729-1736,1763-1795`). Bu iki çıktıyı toplamak aynı bileşeni iki kez sayabilir. Mevcut KDV/Toplam formülü standart dışını ayrıca toplamaz.
- Mapping parser üç tazminat ve dokuz fiziksel standart dışı çifti tanımlar; 7a/7b/8 iç adları fiziksel 7/8/9'u temsil eder (`new_mapping_parser.py:286-303`).
- Çamlıbel'de birden çok Tarife sütunu örnek satırların düzeltme tablolarıyla eşleşme kapsamı, oranı, sayısı ve konuma uzaklığı üzerinden puanlanır. Müşteri işleme sırasında boşaltılır; ENO sonradan doldurabilir (`extract_and_compare.py:1317-1369,2414-2416,2887-2986`).
- Boğaziçi'nde tarife Boş ise veya aktif tüketim ve dağıtım bedeli mutlak değerce 0,0001 altında ise terim boşaltılır; sonraki düzeltmeler ayrıca uygulanır (`extract_and_compare.py:2373-2386,2418-2422`).
- Dicle alternatif formatı, çözümlenen sütun sayısı daha yüksekse seçilir; eşitlikte birincil kalır (`extract_and_compare.py:1659-1676`, `new_mapping_parser.py:334-342`).
- SEDAŞ Tarife ve AG/OG başlıkla çözülür; mapping satırındaki harfler boş ve kaynak başlıkları Tarife/Bağlantı Tipi'dir (`extract_and_compare.py:1251-1277`, `SKF Başlıkları.xlsx:Başlıklar!A18:K18`). Ekim 2026 UZ için özel sabit davranış bu incelemede doğrulanmadı.
- Excel matrahı dört bedel, KDV matrah × 0,2, toplam matrah + KDV + ilk reaktiftir. Standart dışı ve tazminat bu formüllere girmez; bunun vergi gerekçesi koddan çıkarılamaz (`extract_and_compare.py:3052-3059`).
- Fatura satırları statülerine bakılmadan karşılaştırmaya alınır; eksik kesin fatura listesi için Kesin statüsü kullanılır, bölge icmali bu amaçla kesin kabul edilir (`app.py:6235-6300`). Statüyü ham ve normalize olarak saklamak önerilir.
- Tüketim raporunda fark Uzlaştırma − Dağıtım, kalan fark bu sonuçtan GES çıkarılmasıdır. Eksik dağıtım raporda sıfır, eksik GES de sıfır gösterilir; eksiklik bayrağı DB'de korunmalıdır (`app.py:5505-5543,5578-5633`).

## BÖLÜM 5: Dönem ve tekrar çalıştırma

Her çalışma için ayrı RUN_ID ve değişmez girdi/kural snapshot'ı önerilir. Aynı dönemde yeni dosya yeni run oluşturmalı; doğrulama ve iş onayından sonra ilgili dönem ve veri kümesinin aktif snapshot'ı atomik değiştirilmelidir. MERGE ile üzerine yazma eski kanıtı kaybettirebilir. Farklı modların dağıtım ve fatura snapshot'ları karşılaştırma run'ına açık FK ile bağlanmalıdır.

## BÖLÜM 6: Güvenlik ve KVKK

Müşteri/unvan, ETSO/EIC, sayaç kimliği ve tutarları bağlama göre kişisel veri veya ticari hassasiyet olarak sınıflandırın. Ham değer yetkili DB katmanında saklanmalı; maskeleme rol bazlı uygulama veya Oracle redaction/VPD katmanında yapılmalıdır. TLS, şifreleme, en az yetki, erişim ve indirme denetimi, saklama/silme politikası ve Excel çıktılarının korunması ayrıca tasarlanmalıdır.

## BÖLÜM 7: Oracle DDL taslağı

Aşağıdaki taslak yalnız çalışma ve girdi dosyası ilişkisini gösterir; bütün Tier 1–2 tablolarını kapsamaz ve Oracle üzerinde çalıştırma testi yapılmamıştır.

```sql
CREATE TABLE SKF_ISLEM_OTURUMU (
  RUN_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
  DONEM CHAR(6) NOT NULL,
  CALISTIRMA_MODU VARCHAR2(30 CHAR) NOT NULL,
  UYGULAMA_VERSIYONU VARCHAR2(30 CHAR) NOT NULL,
  BASLANGIC_ZAMANI TIMESTAMP WITH TIME ZONE NOT NULL,
  BITIS_ZAMANI TIMESTAMP WITH TIME ZONE,
  DURUM VARCHAR2(20 CHAR) NOT NULL,
  KULLANICI VARCHAR2(256 CHAR),
  CONSTRAINT CK_SKF_RUN_DONEM CHECK
    (REGEXP_LIKE(DONEM, '^[0-9]{4}(0[1-9]|1[0-2])$')),
  CONSTRAINT CK_SKF_RUN_MOD CHECK
    (CALISTIRMA_MODU IN ('TAM','FATURA','DAGITIM')),
  CONSTRAINT CK_SKF_RUN_DURUM CHECK
    (DURUM IN ('BASLADI','BASARILI','HATALI'))
);
CREATE TABLE SKF_GIRDI_DOSYA (
  DOSYA_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
  RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
  KAYNAK_TURU VARCHAR2(40 CHAR) NOT NULL,
  DOSYA_ADI VARCHAR2(512 CHAR) NOT NULL,
  SHA256 CHAR(64 CHAR) NOT NULL,
  DOSYA_BOYUT NUMBER(19),
  CONSTRAINT CK_SKF_DOSYA_BOYUT CHECK (DOSYA_BOYUT >= 0)
);
CREATE INDEX IX_SKF_DOSYA_RUN ON SKF_GIRDI_DOSYA(RUN_ID, KAYNAK_TURU);
```

PostgreSQL karşılıklarında VARCHAR2 yerine VARCHAR, NUMBER yerine NUMERIC kullanılır; Oracle'ın boş string davranışı PostgreSQL'den farklıdır.


### Çekirdek ve izlenebilirlik tabloları için ek Oracle taslağı

Bu SQL, yukarıdaki iki tablo oluşturulduktan sonra çalıştırılmak üzere tasarlanmıştır. Alan ölçekleri örnek tasarım kararlarıdır; Oracle üzerinde derleme testi yapılmamıştır. Veri kaynağına bağlı olarak sayfa adı veya satır numarası bilinmeyebilir; UNIQUE bu nedenle yalnız her iki alan da mevcut olduğunda anlamlıdır. Run ile dosya arasındaki tutarlılık, uygulama işleminde veya bileşik FK ile ayrıca güvenceye alınmalıdır.

```sql
-- Kaynak satırları; JSON içeriği ham kanıt için önerilir.
CREATE TABLE SKF_DAGITIM_HAM_SATIR (
 HAM_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 DOSYA_ID NUMBER(19) NOT NULL REFERENCES SKF_GIRDI_DOSYA(DOSYA_ID),
 SAYFA_ADI VARCHAR2(128 CHAR), SATIR_NO NUMBER(10),
 ETSO_KAYNAK VARCHAR2(128 CHAR), MUSTERI_ADI VARCHAR2(512 CHAR),
 FATURA_TURU VARCHAR2(128 CHAR), FATURA_NO VARCHAR2(128 CHAR),
 HAM_VERI CLOB, ELENDI_MI NUMBER(1) DEFAULT 0 NOT NULL,
 ELENME_SEBEBI VARCHAR2(1000 CHAR),
 CONSTRAINT CK_SDH_ELENDI CHECK (ELENDI_MI IN (0,1)),
 CONSTRAINT UQ_SDH_KAYNAK UNIQUE (DOSYA_ID,SAYFA_ADI,SATIR_NO)
);
CREATE INDEX IX_SDH_DOSYA ON SKF_DAGITIM_HAM_SATIR(DOSYA_ID);
CREATE TABLE SKF_BIZIM_FATURA_HAM (
 HAM_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 DOSYA_ID NUMBER(19) NOT NULL REFERENCES SKF_GIRDI_DOSYA(DOSYA_ID),
 SAYFA_ADI VARCHAR2(128 CHAR), SATIR_NO NUMBER(10),
 ETSO_KAYNAK VARCHAR2(128 CHAR), FATURA_NO VARCHAR2(128 CHAR),
 KAYIT_STATU VARCHAR2(100 CHAR), IPTAL_TARIHI TIMESTAMP,
 HAM_VERI CLOB,
 CONSTRAINT UQ_SBFH_KAYNAK UNIQUE (DOSYA_ID,SAYFA_ADI,SATIR_NO)
);
CREATE INDEX IX_SBFH_ETSO ON SKF_BIZIM_FATURA_HAM(ETSO_KAYNAK);
-- Dağıtımın işlenmiş snapshot satırı.
CREATE TABLE SKF_DAGITIM_OZET (
 DAGITIM_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 BOLGE_ADI VARCHAR2(100 CHAR), ETSO_KAYNAK VARCHAR2(128 CHAR),
 ETSO_ANAHTAR VARCHAR2(128 CHAR), SAYAC_ID VARCHAR2(128 CHAR),
 MUSTERI_ADI VARCHAR2(512 CHAR), TARIFE_GRUBU VARCHAR2(200 CHAR),
 GERILIM_TIPI VARCHAR2(100 CHAR), TERIM VARCHAR2(100 CHAR),
 GUC_KW NUMBER(24,6), KURULU_GUC NUMBER(24,6),
 AKTIF_TUKETIM_KWH NUMBER(24,6), DAGITIM_BEDELI_TL NUMBER(24,6),
 GUC_BEDELI_TL NUMBER(24,6), GUC_ASIM_BEDELI_TL NUMBER(24,6),
 REAKTIF_BEDEL_TL NUMBER(24,6), ILK_REAKTIF_TL NUMBER(24,6),
 ILK_REAKTIF_X_MI NUMBER(1), KDV_MATRAHI_TL NUMBER(24,6),
 KDV_TL NUMBER(24,6), TOPLAM_TL NUMBER(24,6),
 STANDART_DISI_TL NUMBER(24,6), TAZMINAT_TL NUMBER(24,6),
 SAYAX_TARIFE VARCHAR2(200 CHAR),
 CONSTRAINT CK_SDO_X CHECK (ILK_REAKTIF_X_MI IN (0,1))
);
CREATE INDEX IX_SDO_RUN_ETSO ON SKF_DAGITIM_OZET(RUN_ID,BOLGE_ADI,ETSO_ANAHTAR);
-- Kaynak formatı ve statü korunarak fatura görünümü.
CREATE TABLE SKF_BIZIM_FATURA_OZET (
 BIZIM_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 ETSO_ANAHTAR VARCHAR2(128 CHAR), MUSTERI_ADI VARCHAR2(512 CHAR),
 BOLGE_ADI VARCHAR2(100 CHAR), TARIFE_GRUBU VARCHAR2(200 CHAR),
 ABONE_GRUBU VARCHAR2(200 CHAR), TERIM VARCHAR2(100 CHAR),
 GERILIM_TIPI VARCHAR2(100 CHAR), KAYIT_STATU VARCHAR2(100 CHAR),
 GUC_KW NUMBER(24,6), KURULU_GUC NUMBER(24,6),
 TUKETIM_KWH NUMBER(24,6), AKTIF_ENERJI_TL NUMBER(24,6),
 DAGITIM_TL NUMBER(24,6), GUC_TL NUMBER(24,6), ASIM_TL NUMBER(24,6),
 REAKTIF_TL NUMBER(24,6), BTV_TL NUMBER(24,6), FIYAT_FARKI_TL NUMBER(24,6),
 KDV_MATRAHI_TL NUMBER(24,6), KDV_TL NUMBER(24,6), TOPLAM_TL NUMBER(24,6)
);
CREATE INDEX IX_SBFO_RUN_ETSO ON SKF_BIZIM_FATURA_OZET(RUN_ID,ETSO_ANAHTAR);
-- Sonuç; eşleşmeyen taraf NULL kalabilir.
CREATE TABLE SKF_MUTABAKAT_SONUC (
 MUTABAKAT_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 BIZIM_ID NUMBER(19) REFERENCES SKF_BIZIM_FATURA_OZET(BIZIM_ID),
 DAGITIM_ID NUMBER(19) REFERENCES SKF_DAGITIM_OZET(DAGITIM_ID),
 ETSO_ANAHTAR VARCHAR2(128 CHAR), ESLESME_DURUMU VARCHAR2(100 CHAR),
 TUKETIM_FARK_KWH NUMBER(24,6), DAGITIM_FARK_TL NUMBER(24,6),
 GUC_FARK_TL NUMBER(24,6), ASIM_FARK_TL NUMBER(24,6), REAKTIF_FARK_TL NUMBER(24,6)
);
CREATE INDEX IX_SMS_RUN_ETSO ON SKF_MUTABAKAT_SONUC(RUN_ID,ETSO_ANAHTAR);
CREATE TABLE SKF_DIGER_BEDEL_FARK (
 FARK_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 MUTABAKAT_ID NUMBER(19) NOT NULL REFERENCES SKF_MUTABAKAT_SONUC(MUTABAKAT_ID),
 FARK_TURU VARCHAR2(32 CHAR) NOT NULL, SAYAC_ID VARCHAR2(128 CHAR),
 KALEM_ID VARCHAR2(128 CHAR), BEDEL_TIPI VARCHAR2(128 CHAR),
 TUKETIM NUMBER(24,6), BIRIM_FIYAT NUMBER(24,6), TUTAR_TL NUMBER(24,6),
 ACIKLAMA VARCHAR2(1000 CHAR), MAKBUZ_NO VARCHAR2(128 CHAR),
 CONSTRAINT CK_SDBF_TUR CHECK (FARK_TURU IN ('DAGITIM','GUC','ASIM','REAKTIF')),
 CONSTRAINT UQ_SDBF_TUR UNIQUE (MUTABAKAT_ID,FARK_TURU)
);
CREATE INDEX IX_SDBF_MUT ON SKF_DIGER_BEDEL_FARK(MUTABAKAT_ID);
CREATE TABLE SKF_TUKETIM_MUTABAKAT (
 TUKETIM_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 ETSO_ANAHTAR VARCHAR2(128 CHAR), BIZIM_TUKETIM_KWH NUMBER(24,6),
 DAGITIM_TUKETIM_KWH NUMBER(24,6), UZLASTIRMA_KWH NUMBER(24,6),
 GES_URETIM_KWH NUMBER(24,6), DAGITIM_EKSIK_MI NUMBER(1), GES_EKSIK_MI NUMBER(1),
 UZL_DAGITIM_FARK_KWH NUMBER(24,6), KALAN_FARK_KWH NUMBER(24,6),
 ACIKLAMA VARCHAR2(1000 CHAR),
 CONSTRAINT CK_STM_DAG_EKSIK CHECK (DAGITIM_EKSIK_MI IN (0,1)),
 CONSTRAINT CK_STM_GES_EKSIK CHECK (GES_EKSIK_MI IN (0,1))
);
CREATE INDEX IX_STM_RUN_ETSO ON SKF_TUKETIM_MUTABAKAT(RUN_ID,ETSO_ANAHTAR);
CREATE TABLE SKF_RUN_UYARI_ANOMALI (
 UYARI_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 DOSYA_ID NUMBER(19) REFERENCES SKF_GIRDI_DOSYA(DOSYA_ID),
 UYARI_TIPI VARCHAR2(100 CHAR) NOT NULL, SEVIYE VARCHAR2(30 CHAR),
 BOLGE_ADI VARCHAR2(100 CHAR), SAYFA_ADI VARCHAR2(128 CHAR),
 SATIR_NO NUMBER(10), ALAN_ADI VARCHAR2(200 CHAR),
 MESAJ VARCHAR2(2000 CHAR), OLUSMA_ZAMANI TIMESTAMP WITH TIME ZONE NOT NULL
);
CREATE INDEX IX_SRUA_RUN ON SKF_RUN_UYARI_ANOMALI(RUN_ID,UYARI_TIPI);
CREATE TABLE SKF_RUN_BOLGE_OZET (
 OZET_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 BOLGE_ADI VARCHAR2(100 CHAR) NOT NULL, OKUNDU_MU NUMBER(1) NOT NULL,
 DOSYA_SAYISI NUMBER(10), HAM_SATIR_SAYISI NUMBER(19),
 NIHAI_SATIR_SAYISI NUMBER(19), DAGITIM_TOPLAM_TL NUMBER(24,6),
 CONSTRAINT CK_SRBO_OKUNDU CHECK (OKUNDU_MU IN (0,1)),
 CONSTRAINT UQ_SRBO UNIQUE (RUN_ID,BOLGE_ADI)
);
CREATE INDEX IX_SRBO_RUN ON SKF_RUN_BOLGE_OZET(RUN_ID);
CREATE TABLE SKF_REF_KESIN_LISTE_ENO (
 ENO_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 DOSYA_ID NUMBER(19) NOT NULL REFERENCES SKF_GIRDI_DOSYA(DOSYA_ID),
 SAYAC_ID VARCHAR2(128 CHAR), EIC_KODU VARCHAR2(128 CHAR),
 ABONE_UNVANI VARCHAR2(512 CHAR), KAYNAK_SATIR_NO NUMBER(10)
);
CREATE INDEX IX_SRKL_EIC ON SKF_REF_KESIN_LISTE_ENO(DOSYA_ID,EIC_KODU);
CREATE INDEX IX_SRKL_SAYAC ON SKF_REF_KESIN_LISTE_ENO(DOSYA_ID,SAYAC_ID);
CREATE TABLE SKF_REF_SISTEM_KULLANIM_BEDELI (
 SKB_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 DOSYA_ID NUMBER(19) NOT NULL REFERENCES SKF_GIRDI_DOSYA(DOSYA_ID),
 TARIFE_GRUBU VARCHAR2(200 CHAR), TERIM VARCHAR2(100 CHAR),
 GERILIM_TIPI VARCHAR2(100 CHAR), DAGITIM_KR_KWH NUMBER(24,8),
 GUC_KR_KW_AY NUMBER(24,8), KAYNAK_SAYFA VARCHAR2(128 CHAR),
 KAYNAK_SATIR NUMBER(10), KAYNAK_SUTUN VARCHAR2(20 CHAR)
);
CREATE INDEX IX_SRSK_TARIFE ON SKF_REF_SISTEM_KULLANIM_BEDELI(DOSYA_ID,TARIFE_GRUBU);
```

Bu taslakta satırların özetlere çoktan çoğa izini bağlayan köprü tablo, mapping snapshot'ları, aktif yayın seçimi ve bazı rapor alanları henüz bulunmaz; üretim öncesi tamamlanmalıdır.


### İz, kural snapshot ve aktif yayın için Oracle ek taslağı

Bu ek, önceki DDL'den sonra çalıştırılmak üzere tasarlanmıştır. Aynı ham satırın birden çok özetle ilişkilendirilebilmesi için iki ayrı köprü kullanılır. Köprüdeki `KATKI_TURU` veya ağırlık, bir satırdan diğerine tüm sayısal değerlerin bire bir aktarıldığı anlamına gelmez: MAX, SUM ve ilk dolu metin için alan bazlı seçilme bilgisi ayrıca kaydedilmelidir. Mevcut uygulama bu bağları kalıcı tutmaz; bunlar önerilen yeni davranıştır.

```sql
-- Dağıtım kaynak-özet ilişkisi.
CREATE TABLE SKF_DAGITIM_SATIR_IZ (
 IZ_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 HAM_ID NUMBER(19) NOT NULL REFERENCES SKF_DAGITIM_HAM_SATIR(HAM_ID),
 DAGITIM_ID NUMBER(19) NOT NULL REFERENCES SKF_DAGITIM_OZET(DAGITIM_ID),
 KATKI_TURU VARCHAR2(30 CHAR) NOT NULL,
 KURAL_SURUMU VARCHAR2(100 CHAR),
 CONSTRAINT CK_SDI_KATKI CHECK (KATKI_TURU IN ('TOPLAM','MAX','METIN','DIGER')),
 CONSTRAINT UQ_SDI UNIQUE (HAM_ID,DAGITIM_ID,KATKI_TURU)
);
CREATE INDEX IX_SDI_OZET ON SKF_DAGITIM_SATIR_IZ(DAGITIM_ID);
-- Fatura kaynak-özet ilişkisi.
CREATE TABLE SKF_BIZIM_FATURA_SATIR_IZ (
 IZ_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 HAM_ID NUMBER(19) NOT NULL REFERENCES SKF_BIZIM_FATURA_HAM(HAM_ID),
 BIZIM_ID NUMBER(19) NOT NULL REFERENCES SKF_BIZIM_FATURA_OZET(BIZIM_ID),
 KATKI_TURU VARCHAR2(30 CHAR) NOT NULL,
 KURAL_SURUMU VARCHAR2(100 CHAR),
 CONSTRAINT CK_SBFI_KATKI CHECK (KATKI_TURU IN ('TOPLAM','MAX','METIN','DIGER')),
 CONSTRAINT UQ_SBFI UNIQUE (HAM_ID,BIZIM_ID,KATKI_TURU)
);
CREATE INDEX IX_SBFI_OZET ON SKF_BIZIM_FATURA_SATIR_IZ(BIZIM_ID);
-- Bir run'da kullanılan yapılandırmanın değişmez anlık görüntüsü.
CREATE TABLE SKF_KURAL_SNAPSHOT (
 SNAPSHOT_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 KAYNAK_TURU VARCHAR2(40 CHAR) NOT NULL,
 SHA256 CHAR(64 CHAR) NOT NULL,
 SURUM VARCHAR2(100 CHAR), KAYNAK_ADI VARCHAR2(512 CHAR),
 OLUSMA_ZAMANI TIMESTAMP WITH TIME ZONE NOT NULL,
 ICERIK CLOB,
 CONSTRAINT UQ_SKS UNIQUE (RUN_ID,KAYNAK_TURU,SHA256)
);
CREATE INDEX IX_SKS_RUN ON SKF_KURAL_SNAPSHOT(RUN_ID,KAYNAK_TURU);
-- Sürümlü, kaynak değer kaybına izin vermeyen genel kural satırı.
CREATE TABLE SKF_KURAL_SNAPSHOT_DETAY (
 DETAY_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 SNAPSHOT_ID NUMBER(19) NOT NULL REFERENCES SKF_KURAL_SNAPSHOT(SNAPSHOT_ID),
 KURAL_TURU VARCHAR2(40 CHAR) NOT NULL,
 BOLGE_ADI VARCHAR2(100 CHAR), FORMAT_ADI VARCHAR2(100 CHAR),
 KAYNAK_ALAN VARCHAR2(256 CHAR), HEDEF_ALAN VARCHAR2(256 CHAR),
 KAYNAK_DEGER VARCHAR2(1000 CHAR), HEDEF_DEGER VARCHAR2(1000 CHAR),
 SUTUN_HARFI VARCHAR2(20 CHAR), ONCELIK NUMBER(10),
 KAYNAK_SAYFA VARCHAR2(128 CHAR), KAYNAK_SATIR NUMBER(10),
 CONSTRAINT CK_SKSD_TUR CHECK (KURAL_TURU IN
   ('BOLGE','ALIAS','KOLON','DUZELTME','SAYAX','BOLGE_KURALI','DIGER'))
);
CREATE INDEX IX_SKSD_SNAP_TUR ON SKF_KURAL_SNAPSHOT_DETAY(SNAPSHOT_ID,KURAL_TURU);
-- Dönem ve veri kümesi başına tek yayın işaretçisi.
CREATE TABLE SKF_AKTIF_YAYIN (
 YAYIN_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 DONEM CHAR(6) NOT NULL, VERI_KUMESI VARCHAR2(40 CHAR) NOT NULL,
 RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 YAYIN_ZAMANI TIMESTAMP WITH TIME ZONE NOT NULL,
 YAYINLAYAN VARCHAR2(256 CHAR) NOT NULL,
 CONSTRAINT CK_SAY_DONEM CHECK
   (REGEXP_LIKE(DONEM,'^[0-9]{4}(0[1-9]|1[0-2])$')),
 CONSTRAINT CK_SAY_KUME CHECK
   (VERI_KUMESI IN ('DAGITIM','FATURA','MUTABAKAT','TUKETIM')),
 CONSTRAINT UQ_SAY_DONEM_KUME UNIQUE (DONEM,VERI_KUMESI)
);
CREATE INDEX IX_SAY_RUN ON SKF_AKTIF_YAYIN(RUN_ID);
-- Yayın geçişlerinin değişmez denetim izi.
CREATE TABLE SKF_YAYIN_GECMISI (
 GECMIS_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 DONEM CHAR(6) NOT NULL, VERI_KUMESI VARCHAR2(40 CHAR) NOT NULL,
 ONCEKI_RUN_ID NUMBER(19) REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 YENI_RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 ISLEM_ZAMANI TIMESTAMP WITH TIME ZONE NOT NULL,
 ISLEM_YAPAN VARCHAR2(256 CHAR) NOT NULL, ACIKLAMA VARCHAR2(1000 CHAR),
 CONSTRAINT CK_SYG_DONEM CHECK
   (REGEXP_LIKE(DONEM,'^[0-9]{4}(0[1-9]|1[0-2])$')),
 CONSTRAINT CK_SYG_KUME CHECK
   (VERI_KUMESI IN ('DAGITIM','FATURA','MUTABAKAT','TUKETIM'))
);
CREATE INDEX IX_SYG_DONEM ON SKF_YAYIN_GECMISI(DONEM,VERI_KUMESI,ISLEM_ZAMANI);
```

Aktif işaretçi güncellemesi ve geçmiş satırı aynı işlemde yazılmalı, mevcut işaretçi satırı kilitlenmeli; ilk yayın için UNIQUE çakışması yakalanarak işlem yeniden denenmelidir. Yalnız başarılı ve dönemi/veri kümesi uyumlu run'ın yayınlanması uygulama veya saklı yordam tarafından doğrulanmalıdır; FK tek başına bunu sağlamaz. Kaynak snapshot çiftinin ve dönemlerinin sonuç run'ına açık bağlanması için aşağıdaki yapı önerilir.

```sql
CREATE TABLE SKF_RUN_KAYNAK_SNAPSHOT (
 BAG_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 SONUC_RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 KAYNAK_RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 KAYNAK_ROLU VARCHAR2(40 CHAR) NOT NULL,
 CONSTRAINT CK_SRKS_ROL CHECK (KAYNAK_ROLU IN
   ('DAGITIM','FATURA','UZLASTIRMA','GES','ENO','SKB')),
 CONSTRAINT CK_SRKS_FARKLI CHECK (SONUC_RUN_ID <> KAYNAK_RUN_ID),
 CONSTRAINT UQ_SRKS UNIQUE (SONUC_RUN_ID,KAYNAK_ROLU,KAYNAK_RUN_ID)
);
CREATE INDEX IX_SRKS_KAYNAK ON SKF_RUN_KAYNAK_SNAPSHOT(KAYNAK_RUN_ID);
```

Bu örnek, bir sonuca aynı rolde birden çok kaynak run bağlanmasına izin verir; iş kuralı her rol için tek snapshot gerektiriyorsa UNIQUE `(SONUC_RUN_ID,KAYNAK_ROLU)` tercih edilmelidir. Aynı run içinde üretilen kaynaklar için öz referans yasağı uygun olmayabilir; uygulama tasarımı netleşmeden bu CHECK gözden geçirilmelidir. SQL Oracle ortamında çalıştırılmamıştır.


### Bölge kimliği ve izin yapısı — Oracle tasarım iskeleti

Bu SQL, önceki 20 tabloyla birlikte eksiksiz çok bölgeli kurulum değildir. Mevcut tablolar yeniden oluşturulurken bölge/dönem/run alanları ve bileşik FK'ler yukarıdaki sözleşmeye göre uygulanmalıdır. VPD bağlamını yalnız güvenilir paket kurabilir; paket sahibi, kullanıcı doğrulama ve havuz entegrasyonu sisteme özgü olduğundan burada varsayımsal yetki veren bir paket veya politika fonksiyonu sunulmamıştır.

```sql
CREATE TABLE SKF_BOLGE (
 BOLGE_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 BOLGE_KODU VARCHAR2(32 CHAR) NOT NULL,
 BOLGE_ADI VARCHAR2(200 CHAR) NOT NULL,
 AKTIF_MI NUMBER(1) DEFAULT 1 NOT NULL,
 CONSTRAINT UQ_SKF_BOLGE_KOD UNIQUE (BOLGE_KODU),
 CONSTRAINT CK_SKF_BOLGE_AKTIF CHECK (AKTIF_MI IN (0,1))
);
CREATE TABLE SKF_KULLANICI_BOLGE_YETKI (
 YETKI_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 KULLANICI_KIMLIK VARCHAR2(256 CHAR) NOT NULL,
 BOLGE_ID NUMBER(19) NOT NULL REFERENCES SKF_BOLGE(BOLGE_ID),
 OKUMA_MI NUMBER(1) DEFAULT 0 NOT NULL,
 YAZMA_MI NUMBER(1) DEFAULT 0 NOT NULL,
 GECERLI_BASLANGIC TIMESTAMP WITH TIME ZONE NOT NULL,
 GECERLI_BITIS TIMESTAMP WITH TIME ZONE,
 CONSTRAINT CK_SKF_KBY_OKUMA CHECK (OKUMA_MI IN (0,1)),
 CONSTRAINT CK_SKF_KBY_YAZMA CHECK (YAZMA_MI IN (0,1)),
 CONSTRAINT CK_SKF_KBY_ZAMAN CHECK
   (GECERLI_BITIS IS NULL OR GECERLI_BITIS > GECERLI_BASLANGIC),
 CONSTRAINT UQ_SKF_KBY UNIQUE (KULLANICI_KIMLIK,BOLGE_ID,GECERLI_BASLANGIC)
);
CREATE INDEX IX_SKF_KBY_KULLANICI
 ON SKF_KULLANICI_BOLGE_YETKI(KULLANICI_KIMLIK,BOLGE_ID);
CREATE TABLE SKF_ERISIM_DENETIM (
 DENETIM_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 ISLEM_ZAMANI TIMESTAMP WITH TIME ZONE NOT NULL,
 KULLANICI_KIMLIK VARCHAR2(256 CHAR) NOT NULL,
 BOLGE_ID NUMBER(19) REFERENCES SKF_BOLGE(BOLGE_ID),
 RUN_ID NUMBER(19) REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 ISLEM_TURU VARCHAR2(40 CHAR) NOT NULL,
 HEDEF_TURU VARCHAR2(100 CHAR), SONUC VARCHAR2(30 CHAR) NOT NULL,
 IZ_KIMLIGI VARCHAR2(128 CHAR),
 CONSTRAINT CK_SKF_ED_SONUC CHECK (SONUC IN ('IZIN','RED','HATA'))
);
CREATE INDEX IX_SKF_ED_BOLGE_ZAMAN ON SKF_ERISIM_DENETIM(BOLGE_ID,ISLEM_ZAMANI);
```

Oracle VPD taslağı yalnız güvenilir `SKF_GUVENLIK_PKG` ve `SKF_VPD_PREDICATE` kurulduktan, işlev fail-closed testleri geçtikten ve politika her bölgesel tabloya uygulandıktan sonra kullanılabilir:

```sql
-- Örnek çağrı; işlevi ve güvenilir context paketini ekibin geliştirmesi gerekir.
BEGIN
 DBMS_RLS.ADD_POLICY(
   object_schema => 'SKF_OWNER', object_name => 'SKF_DAGITIM_OZET',
   policy_name => 'SKF_DAGITIM_BOLGE_RLS',
   function_schema => 'SKF_OWNER', policy_function => 'SKF_VPD_PREDICATE',
   statement_types => 'SELECT,INSERT,UPDATE,DELETE',
   update_check => TRUE, enable => TRUE
 );
END;
/
```

DDL uygulanmadan önce sürüm, Oracle yetkileri, lisanslama/kurumsal yapılandırma ve politika kapsamı DBA ile doğrulanmalıdır. Bir politika çağrısının diğer tabloları koruduğu varsayılmamalıdır.


### Bölge ve ayrı kaynak run'ları için somut FK örneği

Aşağıdaki parça bağımsız şema örneğidir; yukarıdaki mevcut tablolarla aynı isimlerde çalıştırılacak bir geçiş betiği değildir. Bölgesel snapshot ebeveynleri gerekli bileşik UNIQUE anahtarları sağlamalıdır. Bölge/dönem eşitliği CHECK yerine FK üzerinden sağlanır; kaynak run'larının sonuç run'ından farklı olmasına izin verilir.

```sql
-- Örnek ebeveyn anahtarları: tablolar yeniden tasarlandığında eklenir.
ALTER TABLE SKF_DAGITIM_OZET ADD (
 BOLGE_ID NUMBER(19), DONEM CHAR(6)
);
ALTER TABLE SKF_BIZIM_FATURA_OZET ADD (
 BOLGE_ID NUMBER(19), DONEM CHAR(6)
);
-- Mevcut veriler için bölge ve dönem doldurulup doğrulandıktan sonra:
ALTER TABLE SKF_DAGITIM_OZET MODIFY (BOLGE_ID NOT NULL, DONEM NOT NULL);
ALTER TABLE SKF_BIZIM_FATURA_OZET MODIFY (BOLGE_ID NOT NULL, DONEM NOT NULL);
ALTER TABLE SKF_DAGITIM_OZET ADD CONSTRAINT UQ_SDO_BDRI
 UNIQUE (BOLGE_ID,DONEM,RUN_ID,DAGITIM_ID);
ALTER TABLE SKF_BIZIM_FATURA_OZET ADD CONSTRAINT UQ_SBFO_BDRI
 UNIQUE (BOLGE_ID,DONEM,RUN_ID,BIZIM_ID);

CREATE TABLE SKF_MUTABAKAT_BOLGE_ORNEK (
 MUTABAKAT_ID NUMBER(19) GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
 BOLGE_ID NUMBER(19) NOT NULL REFERENCES SKF_BOLGE(BOLGE_ID),
 DONEM CHAR(6) NOT NULL,
 SONUC_RUN_ID NUMBER(19) NOT NULL REFERENCES SKF_ISLEM_OTURUMU(RUN_ID),
 DAGITIM_RUN_ID NUMBER(19), DAGITIM_ID NUMBER(19),
 FATURA_RUN_ID NUMBER(19), BIZIM_ID NUMBER(19),
 CONSTRAINT CK_SMB_DAG_CIFT CHECK
   ((DAGITIM_RUN_ID IS NULL AND DAGITIM_ID IS NULL) OR
    (DAGITIM_RUN_ID IS NOT NULL AND DAGITIM_ID IS NOT NULL)),
 CONSTRAINT CK_SMB_FAT_CIFT CHECK
   ((FATURA_RUN_ID IS NULL AND BIZIM_ID IS NULL) OR
    (FATURA_RUN_ID IS NOT NULL AND BIZIM_ID IS NOT NULL)),
 CONSTRAINT CK_SMB_TARAF CHECK
   (DAGITIM_ID IS NOT NULL OR BIZIM_ID IS NOT NULL),
 CONSTRAINT FK_SMB_DAG FOREIGN KEY
   (BOLGE_ID,DONEM,DAGITIM_RUN_ID,DAGITIM_ID)
   REFERENCES SKF_DAGITIM_OZET(BOLGE_ID,DONEM,RUN_ID,DAGITIM_ID),
 CONSTRAINT FK_SMB_FAT FOREIGN KEY
   (BOLGE_ID,DONEM,FATURA_RUN_ID,BIZIM_ID)
   REFERENCES SKF_BIZIM_FATURA_OZET(BOLGE_ID,DONEM,RUN_ID,BIZIM_ID)
);
CREATE INDEX IX_SMB_DAG ON SKF_MUTABAKAT_BOLGE_ORNEK
 (BOLGE_ID,DONEM,DAGITIM_RUN_ID,DAGITIM_ID);
CREATE INDEX IX_SMB_FAT ON SKF_MUTABAKAT_BOLGE_ORNEK
 (BOLGE_ID,DONEM,FATURA_RUN_ID,BIZIM_ID);
```

**Sınır:** Buradaki sonuç run FK'si bölge/dönem uyumunu tek başına doğrulamaz. Nihai şemada run tablosuna bölge ve dönem eklenmeli ve sonuç run FK'si `(BOLGE_ID,DONEM,SONUC_RUN_ID)` olmalıdır. Eski DDL'nin yerinde ALTER edilmesi, mevcut verilerin güvenilir bölge atamasına ve ek FK'lerin kurulmasına bağlıdır. Örnek Oracle üzerinde çalıştırılmamıştır.

## BÖLÜM 8: Gelecek entegrasyonlar

CCB_ACCOUNT_ID, ETTN, Uyumsoft fatura numarası, Sayax tarife kodu ve AOPT birim fiyatı iş onayıyla ayrı entegrasyon eşlemesinde veya nullable köprü alanlarında değerlendirilebilir. Bunlar mevcut kodda doğrulanmış kullanım değildir.

## BÖLÜM 9: Açık karar noktaları

- Ham dosya ve satır saklama süreleri, geçmiş dönem migrasyonu ve veri sahipliği?
- KDV ve farklar fiziksel snapshot mı view mı; oran ve yuvarlama versiyonları nasıl onaylanacak?
- Akdeniz açma-kesme ve standart dışı kalemlerin iş anlamı ve çift sayım kararı?
- Boş ETSO, kök çakışması ve eşleştirilemeyen satırların kimliği?
- Kesin/taslak/iptal statüleri ve farklı modlardaki snapshot'ların onay süreci?
- Eksik GES veya uzlaştırma değerlerinin gösterimi ve fark yönü?

## BÖLÜM 10: Yönetici özeti

| Faz | Önerilen kapsam | Durum |
|---|---|---|
| 1. Sprint / MVP | Run ve girdi dosyası, dağıtım ve bizim fatura özetleri, mutabakat; dönem, kimlik, tutar, durum ve kaynak sürümü | Alan envanteri ve kararlar tamamlanmalı |
| 2. Sprint / Kurumsal | Ham satır izleri, ENO/SKB snapshot, tüketim/GES, diğer bedel, kalite ve yönetilen mapping | Ayrıntılı tasarım ve DDL tamamlanmalı |

Tüm aktif dosyaların ve testlerin satır satır taranması, bütün alanların sınıflandırılması, tablo kısıtları ve Tier 1–2 DDL hâlâ gereklidir.
