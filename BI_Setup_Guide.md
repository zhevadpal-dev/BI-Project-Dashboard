# BI Dashboard Setup Guide (Power BI & Tableau)
**Proje:** Business Intelligence for Managerial Decision-Making  
**Veri Kaynağı:** `cleaned_sales_data.csv` (2.823 satır × 32 sütun, UTF-8)  
**Dashboard Yapısı:** 3 Sayfa (*Executive Overview*, *Regional & Customer Analysis*, *Order Operations*)

Bu rehber, hocanıza teslim edeceğiniz `.pbix` (Power BI Desktop) veya `.twbx` (Tableau Desktop / Tableau Public) dosyasını sıfırdan, hatasız ve kurumsal standartlarda oluşturmanız için tüm veri tiplerini, formülleri (DAX & Calculated Fields) ve sürükle-bırak grafik eşleştirmelerini adım adım sunar.

---

## 1. Veri Aktarımı ve Veri Tipi Kontrolleri

### Power BI Desktop
1. **Home → Get Data → Text/CSV** yolunu izleyin ve `cleaned_sales_data.csv` dosyasını seçin.
2. **File Origin:** `65001: Unicode (UTF-8)` ve **Delimiter:** `Comma` olduğundan emin olun → **Transform Data** (Power Query) açın.
3. Sütun veri tiplerini doğrulayın:
   - `ORDERDATE` → **Date** (`YYYY-MM-DD`)
   - `SALES`, `PRICEEACH`, `CALCULATED_SALES`, `SALES_DIFF`, `EFFECTIVE_UNIT_PRICE` → **Decimal Number** (Model görünümünde Format: Currency `$`)
   - `QUANTITYORDERED`, `MSRP`, `ORDERNUMBER`, `ORDERLINENUMBER`, `YEAR_ID`, `MONTH_ID`, `QTR_ID` → **Whole Number** (`ORDERNUMBER` ve `YEAR_ID` için *Summarization: Don't summarize* seçin)
   - `IS_PRICEEACH_CAPPED` → **True/False**
   - `COUNTRY`, `CITY`, `STATE`, `POSTALCODE` → **Text** (Model görünümünde *Data Category* sırasıyla Country/Region, City, State or Province, Postal Code yapılabilir)
4. **Close & Apply** ile modeli yükleyin.
5. **Sıralama Düzeltmesi (Önemli):** `ORDER_MONTH_NAME` sütununu seçin → **Column Tools → Sort by Column → `MONTH_ID`** seçin (böylece aylar alfabetik değil Jan–Dec sıralanır). Aynı şekilde `DEALSIZE` için sıralama gerekiyorsa özel sıralama veya `Small / Medium / Large` sıralaması kullanın.

### Tableau Desktop / Public
1. **Connect → Text file** → `cleaned_sales_data.csv` dosyasını seçin.
2. Veri tiplerini kontrol edin:
   - `ORDERDATE` → Date (takvim ikonu)
   - `ORDERNUMBER`, `YEAR_ID`, `QTR_ID`, `MONTH_ID` → **Dimensions** bölümüne sürükleyin (Measure olarak toplanmaması için).
   - `COUNTRY`, `CITY`, `STATE`, `POSTALCODE` → Geographic Role atamalarını doğrulayın.
   - `SALES`, `QUANTITYORDERED`, `EFFECTIVE_UNIT_PRICE`, `CALCULATED_SALES`, `SALES_DIFF` → **Measures** altında kalsın.

---

## 2. Kurumsal Renk Paleti (Tema)
Power BI (**View → Themes → Customize current theme**) veya Tableau renk paletinde tutarlılık için:
- **Ana Lacivert (Primary):** `#1B365D`
- **Çelik Mavi (Secondary):** `#2E6B9E`
- **Turkuaz (Pozitif/Büyüme):** `#2A9D8F`
- **Kehribar (Uyarı/Kısmi Yıl):** `#D97706`
- **Kırmızı (Risk/İptal):** `#C0392B`
- **Nötr Gri:** `#64748B`

---

## 3. KPI Formülleri (Power BI DAX & Tableau Calculated Fields)

Power BI'da **Modeling → New Measure** ile bir `_Measures` tablosu altında aşağıdaki DAX formüllerini; Tableau'da **Analysis → Create Calculated Field** ile karşılık gelen formülleri oluşturun.

| # | Metrik Adı | Power BI (DAX) | Tableau (Calculated Field) | Format |
|---|---|---|---|---|
| 1 | **Total Sales** | `Total Sales = SUM(cleaned_sales_data[SALES])` | `SUM([SALES])` | `$#,##0` |
| 2 | **Unique Orders** | `Unique Orders = DISTINCTCOUNT(cleaned_sales_data[ORDERNUMBER])` | `COUNTD([ORDERNUMBER])` | `#,##0` |
| 3 | **Average Order Value (AOV)** | `AOV = DIVIDE([Total Sales], [Unique Orders], 0)` | `SUM([SALES]) / COUNTD([ORDERNUMBER])` | `$#,##0` |
| 4 | **Total Units Sold** | `Total Units = SUM(cleaned_sales_data[QUANTITYORDERED])` | `SUM([QUANTITYORDERED])` | `#,##0` |
| 5 | **Active Customers** | `Active Customers = DISTINCTCOUNT(cleaned_sales_data[CUSTOMERNAME])` | `COUNTD([CUSTOMERNAME])` | `#,##0` |
| 6 | **Avg Line-Item Sales** | `Avg Line Sales = AVERAGE(cleaned_sales_data[SALES])` | `AVG([SALES])` | `$#,##0` |
| 7 | **Avg Lines per Order** | `Avg Lines per Order = DIVIDE(COUNTROWS(cleaned_sales_data), [Unique Orders], 0)` | `COUNT([ORDERLINENUMBER]) / COUNTD([ORDERNUMBER])` | `0.0` |
| 8 | **Shipped Revenue** | `Shipped Sales = CALCULATE([Total Sales], cleaned_sales_data[STATUS] = "Shipped")` | `SUM(IF [STATUS] = "Shipped" THEN [SALES] ELSE 0 END)` | `$#,##0` |
| 9 | **Fulfillment Rate (%)** | `Fulfillment Rate % = DIVIDE([Shipped Sales], [Total Sales], 0)` | `[Shipped Sales] / SUM([SALES])` | `0.0%` |
| 10 | **Non-Shipped Revenue** | `Non-Shipped Sales = CALCULATE([Total Sales], cleaned_sales_data[STATUS] <> "Shipped")` | `SUM(IF [STATUS] <> "Shipped" THEN [SALES] ELSE 0 END)` | `$#,##0` |
| 11 | **Non-Shipped Orders** | `Non-Shipped Orders = CALCULATE([Unique Orders], cleaned_sales_data[STATUS] <> "Shipped")` | `COUNTD(IF [STATUS] <> "Shipped" THEN [ORDERNUMBER] END)` | `#,##0` |
| 12 | **YTD Jan–May Sales** | `YTD Jan-May Sales = CALCULATE([Total Sales], cleaned_sales_data[MONTH_ID] <= 5)` | `SUM(IF [MONTH_ID] <= 5 THEN [SALES] ELSE 0 END)` | `$#,##0` |
| 13 | **Revenue Share (%)** | `Revenue Share % = DIVIDE([Total Sales], CALCULATE([Total Sales], ALLSELECTED(cleaned_sales_data)), 0)` | `SUM([SALES]) / TOTAL(SUM([SALES]))` | `0.0%` |
| 14 | **Price-Capped Lines (%)** | `Price Capped % = DIVIDE(CALCULATE(COUNTROWS(cleaned_sales_data), cleaned_sales_data[IS_PRICEEACH_CAPPED] = TRUE()), COUNTROWS(cleaned_sales_data), 0)` | `SUM(IF [IS_PRICEEACH_CAPPED] THEN 1 ELSE 0 END) / COUNT([ORDERNUMBER])` | `0.0%` |
| 15 | **Sales Reconciliation Gap** | `Sales Gap = SUM(cleaned_sales_data[SALES_DIFF])` | `SUM([SALES_DIFF])` | `$#,##0` |

> **Doğrulama Değerleri (Filtresiz Tüm Veri):**  
> `Total Sales` = **\$10,032,628.85** | `Unique Orders` = **307** | `AOV` = **\$32,679.57** | `Total Units` = **99,067** | `Active Customers` = **92** | `Fulfillment Rate %` = **92.61%** | `Non-Shipped Sales` = **\$741,127.77**

---

## 4. Global Filtreler / Slicers (Tüm 3 Sayfada Senkronize)
Her sayfanın üst şeridine veya sol paneline aşağıdaki 4–5 Slicer / Filter ekleyin (Power BI'da **View → Sync Slicers** ile tüm sayfalara senkronize edin; Tableau'da her filtreye sağ tıklayıp **Apply to Worksheets → All Using This Data Source** seçin):
1. `YEAR_ID` (Dropdown / Tile)
2. `TERRITORY` (Dropdown / Tile)
3. `PRODUCTLINE` (Dropdown)
4. `DEALSIZE` (Tile: Small, Medium, Large)
5. `STATUS` (Dropdown)

---

## 5. Sayfa 1: Executive Overview (Yönetici Özeti)

### Üst Şerit — 5 KPI Kartı (Card Visual / Single KPI Sheet)
1. **Total Sales** (`[Total Sales]` → \$10.03M)
2. **Unique Orders** (`[Unique Orders]` → 307)
3. **Average Order Value** (`[AOV]` → \$32,680)
4. **Total Units Sold** (`[Total Units]` → 99,067)
5. **Active Customers** (`[Active Customers]` → 92)

### Grafikler ve Sürükle-Bırak Eşleştirmeleri

#### Grafik 1.1: Aylık Satış Mevsimselliği (2003–2005)
- **Grafik Türü:** Line Chart
- **Power BI:**
  - *X-axis:* `ORDER_MONTH_NAME` (`MONTH_ID`'ye göre sıralı)
  - *Y-axis:* `[Total Sales]`
  - *Legend:* `YEAR_ID`
  - *Tooltips:* `[Unique Orders]`, `[Total Units]`
- **Tableau:**
  - *Columns:* `MONTH_ID` (Discrete) veya `ORDER_MONTH_NAME` (manuel Jan–Dec sıralı)
  - *Rows:* `[Total Sales]`
  - *Color:* `YEAR_ID`
  - *Tooltip:* `[Unique Orders]`, `[Total Units]`

#### Grafik 1.2: Yıllık Satış ve Ocak–Mayıs YTD Karşılaştırması
- **Grafik Türü:** Clustered Column Chart
- **Power BI:**
  - *X-axis:* `YEAR_ID`
  - *Y-axis:* `[Total Sales]` ve `[YTD Jan-May Sales]`
  - *Data Labels:* On (2005'in yalnızca Ocak–Mayıs olduğunu gösteren metin kutusu/dipnot ekleyin)
- **Tableau:**
  - *Columns:* `YEAR_ID`, `Measure Names`
  - *Rows:* `Measure Values` (filtrede yalnızca `Total Sales` ve `YTD Jan-May Sales` seçili)
  - *Color:* `Measure Names`

#### Grafik 1.3: Ürün Hattı Performansı
- **Grafik Türü:** Clustered Bar Chart (Yatay, büyükten küçüğe sıralı)
- **Power BI:**
  - *Y-axis:* `PRODUCTLINE`
  - *X-axis:* `[Total Sales]`
  - *Tooltips:* `[Revenue Share %]`, `[Avg Line Sales]`, `[Total Units]`
- **Tableau:**
  - *Rows:* `PRODUCTLINE` (Sort Descending by `Total Sales`)
  - *Columns:* `[Total Sales]`
  - *Label:* `[Total Sales]` ve `[Revenue Share %]`

#### Grafik 1.4: Çeyreklik Satış Trendi
- **Grafik Türü:** Clustered Column Chart (veya Area Chart)
- **Power BI:**
  - *X-axis:* `ORDER_QUARTER_LABEL`
  - *Y-axis:* `[Total Sales]`
  - *Tooltips:* `[Unique Orders]`
- **Tableau:**
  - *Columns:* `ORDER_QUARTER_LABEL`
  - *Rows:* `[Total Sales]`

---

## 6. Sayfa 2: Regional & Customer Analysis (Bölge ve Müşteri Analizi)

### Üst Şerit — 4 KPI Kartı
1. **Top Territory Sales** (EMEA — \$4.98M)
2. **Top Country Sales** (USA — \$3.63M)
3. **Top Customer Sales** (Euro Shopping Channel — \$912.3K)
4. **Global AOV** (`[AOV]` → \$32,680)

### Grafikler ve Sürükle-Bırak Eşleştirmeleri

#### Grafik 2.1: Bölgesel (Territory) Gelir ve AOV Karşılaştırması
- **Grafik Türü:** Line and Clustered Column Chart (Power BI) / Dual Axis Bar + Circle (Tableau)
- **Power BI:**
  - *X-axis:* `TERRITORY`
  - *Column y-axis:* `[Total Sales]`
  - *Line y-axis:* `[AOV]`
  - *Tooltips:* `[Unique Orders]`, `[Active Customers]`, `[Revenue Share %]`
- **Tableau:**
  - *Columns:* `TERRITORY`
  - *Rows:* `[Total Sales]` (Bar) ve `[AOV]` (Circle/Line, Dual Axis)

#### Grafik 2.2: En Yüksek Gelirli İlk 10 Ülke (veya Harita)
- **Grafik Türü:** Horizontal Bar Chart (**Top N = 10** filtresi ile) *veya* Filled Map
- **Power BI:**
  - *Y-axis:* `COUNTRY` (Filters panelinde `COUNTRY` → Filter type: **Top N**, Show items: **Top 10**, By value: `[Total Sales]`)
  - *X-axis:* `[Total Sales]`
  - *Tooltips:* `[Unique Orders]`, `[Active Customers]`, `[AOV]`
- **Tableau:**
  - *Rows:* `COUNTRY` (Filter → Top 10 by `SUM([SALES])`)
  - *Columns:* `[Total Sales]`
  - *Color:* `TERRITORY`

#### Grafik 2.3: En Büyük 10–15 Müşteri (Key Accounts)
- **Grafik Türü:** Horizontal Bar Chart (**Top N = 10 veya 15**)
- **Power BI:**
  - *Y-axis:* `CUSTOMERNAME` (Top 15 by `[Total Sales]`)
  - *X-axis:* `[Total Sales]`
  - *Legend:* `TERRITORY` (isteğe bağlı)
  - *Tooltips:* `COUNTRY`, `[Unique Orders]`, `[AOV]`, `[Revenue Share %]`
- **Tableau:**
  - *Rows:* `CUSTOMERNAME` (Top 15 by `SUM([SALES])`)
  - *Columns:* `[Total Sales]`
  - *Color:* `TERRITORY`

#### Grafik 2.4: Bölge × Ürün Hattı Gelir Matrisi (Heatmap)
- **Grafik Türü:** Matrix + Conditional Formatting Background Color (Power BI) / Highlight Table (Tableau)
- **Power BI:**
  - *Rows:* `PRODUCTLINE`
  - *Columns:* `TERRITORY`
  - *Values:* `[Total Sales]` → Conditional Formatting → Background color (Açık Mavi → Lacivert)
- **Tableau:**
  - *Rows:* `PRODUCTLINE`
  - *Columns:* `TERRITORY`
  - *Marks:* Square | *Color:* `[Total Sales]` | *Label:* `[Total Sales]`

---

## 7. Sayfa 3: Order Operations (Sipariş Operasyonları ve Veri Kalitesi)

### Üst Şerit — 4 KPI Kartı
1. **Fulfillment Rate (%)** (`[Fulfillment Rate %]` → %92.61)
2. **Non-Shipped Revenue** (`[Non-Shipped Sales]` → \$741.1K)
3. **Non-Shipped Orders** (`[Non-Shipped Orders]` → 21)
4. **Price-Capped Line Items (%)** (`[Price Capped %]` → %46.2)

### Grafikler ve Sürükle-Bırak Eşleştirmeleri

#### Grafik 3.1: Sipariş Statüsü Dağılımı (Genel Pay)
- **Grafik Türü:** Donut Chart
- **Power BI:**
  - *Legend:* `STATUS`
  - *Values:* `[Total Sales]`
  - *Tooltips:* `[Unique Orders]`, `[Revenue Share %]`
- **Tableau:**
  - Pie / Donut Chart → *Angle:* `[Total Sales]`, *Color:* `STATUS`

#### Grafik 3.2: Sevk Dışı Siparişler Risk Kırılımı
- **Grafik Türü:** Horizontal Bar Chart (Filtre: `STATUS` ≠ `"Shipped"`)
- **Power BI:**
  - *Y-axis:* `STATUS` (Visual Filter: `Shipped` hariç)
  - *X-axis:* `[Total Sales]`
  - *Tooltips:* `[Unique Orders]`, `[Revenue Share %]`
- **Tableau:**
  - *Rows:* `STATUS` (Filter: Exclude `Shipped`)
  - *Columns:* `[Total Sales]`
  - *Label:* `[Total Sales]` ve `[Unique Orders]`

#### Grafik 3.3: Deal Size Bazında Gelir ve Ortalama Satır Değeri
- **Grafik Türü:** Clustered Column Chart (veya Combo Chart)
- **Power BI:**
  - *X-axis:* `DEALSIZE`
  - *Column y-axis:* `[Total Sales]`
  - *Line y-axis:* `[Avg Line Sales]`
  - *Tooltips:* `[Revenue Share %]`, `[Total Units]`
- **Tableau:**
  - *Columns:* `DEALSIZE` (sıralama: Small, Medium, Large)
  - *Rows:* `[Total Sales]` ve `[Avg Line Sales]` (Dual Axis)

#### Grafik 3.4: Fiyat Sınırı (PRICEEACH = \$100) Gelir Mutabakat Grafiği
- **Grafik Türü:** Clustered Column Chart
- **Power BI:**
  - *X-axis:* `PRODUCTLINE`
  - *Y-axis:* `[Total Sales]` ve `SUM(CALCULATED_SALES)`
  - *Tooltips:* `[Sales Gap]`
- **Tableau:**
  - *Columns:* `PRODUCTLINE`, `Measure Names`
  - *Rows:* `Measure Values` (`Total Sales` vs `SUM([CALCULATED_SALES])`)

#### Tablo 3.5: Aksiyon Gerektiren Sevk Dışı Siparişler Listesi
- **Grafik Türü:** Table Visual (Filtre: `STATUS` ≠ `"Shipped"`)
- **Sütunlar:** `ORDERNUMBER`, `ORDERDATE`, `STATUS`, `CUSTOMERNAME`, `COUNTRY`, `TERRITORY`, `[Total Sales]`, `[Total Units]`
- **Sıralama:** `[Total Sales]` büyükten küçüğe.

---

## 8. Teslim Öncesi Kontrol Listesi (Task 4 — 30 Puan)
- [ ] Tüm 3 sayfa için tutarlı kurumsal renk paleti ve sayfa başlıkları eklendi.
- [ ] Slicer/Filtreler tüm sayfalarda senkronize çalışıyor.
- [ ] Sayı formatları (para birimi `$`, yüzde `%`, binlik ayırıcı `,`) eksiksiz ayarlandı.
- [ ] 2005 yılının Ocak–Mayıs kısmi verisi olduğu ve `PRICEEACH` \$100 tavanı dipnot olarak eklendi.
- [ ] Dosya Power BI için `.pbix`, Tableau için **Packaged Workbook (`.twbx`)** olarak kaydedildi.
