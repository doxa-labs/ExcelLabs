<p align="right"><a href="README.md">English</a> · <b>Türkçe</b></p>

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/brand/logo-white.svg">
    <source media="(prefers-color-scheme: light)" srcset="docs/brand/logo-dark.svg">
    <img src="docs/brand/logo-dark.svg" height="120" alt="ExcelLabs">
  </picture>
</p>

<h3 align="center">C# ile Excel dosyaları oluşturun.<br>Bağımlılık yok, tek küçük DLL, her .NET sürümü.</h3>

<p align="center">
  <a href="https://github.com/doxa-labs/ExcelLabs/actions/workflows/workflow.yml"><img src="https://github.com/doxa-labs/ExcelLabs/actions/workflows/workflow.yml/badge.svg?branch=master" alt="Derleme ve test"></a>
  <a href="https://github.com/doxa-labs/ExcelLabs/actions/workflows/codeql.yml"><img src="https://github.com/doxa-labs/ExcelLabs/actions/workflows/codeql.yml/badge.svg?branch=master" alt="CodeQL"></a>
  <br>
  <a href="https://www.nuget.org/packages/Excel.Labs"><img src="https://badgen.net/nuget/v/Excel.Labs?label=NuGet&color=004880" alt="NuGet sürümü"></a>
  <a href="https://www.nuget.org/packages/Excel.Labs"><img src="https://badgen.net/nuget/dt/Excel.Labs?label=indirme&color=004880" alt="NuGet indirme sayısı"></a>
  <img src="https://badgen.net/badge/.NET%20Standard/2.0/512BD4" alt=".NET Standard 2.0">
  <img src="https://badgen.net/badge/ba%C4%9F%C4%B1ml%C4%B1l%C4%B1k/0/2ea44f" alt="Sıfır bağımlılık">
  <a href="LICENSE"><img src="https://badgen.net/badge/lisans/MIT/2ea44f" alt="MIT lisansı"></a>
</p>

<table align="center">
  <tr>
    <td align="center" width="170"><b>164 test</b><br><sub>.NET 10, .NET 8 ve .NET Framework 4.7.2'de</sub></td>
    <td align="center" width="170"><b>Milyonlarca satır</b><br><sub>akışla yazma, sabit bellek</sub></td>
    <td align="center" width="170"><b>~100 KB</b><br><sub>tek DLL, OpenXml yok</sub></td>
    <td align="center" width="170"><b>.NET Framework 4.6.2'den .NET 11'e</b><br><sub>tek .NET Standard 2.0 derlemesi</sub></td>
  </tr>
</table>

<p align="center">
  <a href="#kurulum">Kurulum</a> ·
  <a href="#özellikler">Özellikler</a> ·
  <a href="#platform-desteği">Platform desteği</a> ·
  <a href="#release-notes">Sürüm notları</a> ·
  <a href="https://github.com/sponsors/doxa-labs">Sponsor ol</a>
</p>

***

### Özellikler

Bu kütüphaneyle karmaşık kod yazmadan C# ile Excel dosyası oluşturursunuz. Android, iOS, Linux, macOS ve Windows'ta çalışır.

- **Sıfır bağımlılık** (v4.0.0'dan beri): Paket .xlsx biçimini kendisi yazar. DocumentFormat.OpenXml ve System.IO.Packaging gerekmez.
- **Küçük:** Yaklaşık 100 KB'lık tek bir DLL. v3, her uygulamaya yaklaşık 8,5 MB OpenXml derlemesi ekliyordu.
- **.NET Standard 2.0'ın çalıştığı her yerde çalışır:** .NET Framework 4.6.2+, .NET Core 2.0+, .NET 5'ten .NET 11'e, Mono, Xamarin ve Unity.
- **Stil ve düzen:** yazı tipi, renk, kenarlık, sayı biçimi, birleştirilmiş başlık, sabit bölme, otomatik sütun genişliği.
- **Veri:** birden çok sayfa, `List<T>` ya da `DataTable`'dan Excel tablosu, tipli değerler, formüller, bağlantılar.
- **Kurallar ve çıktı:** koşullu biçimlendirme, açılır liste, not, yazdırma, sayfa koruması ve milyonlarca satır için akışla yazma.

### Platform desteği
Microsoft her .NET sürümünün desteğini belirli bir tarihte bitirir. Birçok uygulama bu sürümlerde yıllarca çalışmaya devam eder. Bu yüzden **Excel.Labs bu sürümleri desteklemeyi sürdürür**. Paket .NET Standard 2.0'ı hedefler. CI, testleri .NET Framework 4.7.2, .NET 8 ve .NET 10'da çalıştırır. .NET 5, 6 ve 7 demo uygulamalarını da derler.

Grafikte her bölümün iki çubuğu var. **Microsoft** çubuğu, Microsoft'un destek süresini gösterir. Soluk çubuk, desteğin bittiği anlamına gelir. **Excel.Labs** çubuğu bizim desteğimizdir ve Microsoft'un desteği bitince de sürer. 2029 sonuna uzanan çubukların kesin bitiş tarihi yok. 2029 yalnızca grafiğin sınırıdır.

```mermaid
gantt
    title Microsoft desteği ve Excel.Labs desteği
    dateFormat YYYY-MM-DD
    axisFormat %Y
    todayMarker stroke-width:3px,stroke:#d33

    section .NET Framework 4.6.2
    Microsoft      :        2016-08-02, 2027-01-12
    Excel.Labs     :active, 2019-09-02, 2029-12-31
    section .NET Framework 4.7.2 / 4.8
    Microsoft (Windows ile sürer, bitiş tarihi yok) : 2018-04-30, 2029-12-31
    Excel.Labs     :active, 2019-09-02, 2029-12-31
    section .NET Core 2.1 / 3.1
    Microsoft      :done,   2018-05-30, 2022-12-13
    Excel.Labs (.NET Standard 2.0 sürümünden beri) :active, 2019-09-02, 2029-12-31
    section .NET 5
    Microsoft      :done,   2020-11-10, 2022-05-10
    Excel.Labs     :active, 2021-02-22, 2029-12-31
    section .NET 6
    Microsoft      :done,   2021-11-08, 2024-11-12
    Excel.Labs     :active, 2021-11-30, 2029-12-31
    section .NET 7
    Microsoft      :done,   2022-11-08, 2024-05-14
    Excel.Labs     :active, 2023-03-28, 2029-12-31
    section .NET 8
    Microsoft      :done,   2023-11-14, 2026-11-10
    Excel.Labs     :active, 2024-06-11, 2029-12-31
    section .NET 9
    Microsoft      :done,   2024-11-12, 2026-11-10
    Excel.Labs     :active, 2024-11-12, 2029-12-31
    section .NET 10
    Microsoft      :        2025-11-11, 2028-11-14
    Excel.Labs     :active, 2026-06-03, 2029-12-31
    section .NET 11
    Microsoft      :        2026-11-10, 2028-11-14
    Excel.Labs     :active, 2026-11-10, 2029-12-31
```

| Çalışma ortamı | Microsoft desteğinin bitişi | Excel.Labs | Nasıl kontrol ediyoruz |
| :-- | :-- | :-- | :-- |
| .NET Framework 4.6.2 | 12 Ocak 2027 | ✅ Destekleniyor | 4.7.2 ile aynı derleme |
| .NET Framework 4.7.2 / 4.8 / 4.8.1 | Windows ile birlikte | ✅ Destekleniyor | net472'de testler, demo uygulama |
| .NET Core 2.1 / 3.1 | 2021 / 2022'de bitti | ✅ .NET Standard 2.0 sürümünden beri destekleniyor (Eylül 2019) | .NET Standard 2.0 derlemesi |
| .NET 5 | Mayıs 2022'de bitti | ✅ Destekleniyor | Demo uygulama |
| .NET 6 | Kasım 2024'te bitti | ✅ Destekleniyor | Demo uygulama |
| .NET 7 | Mayıs 2024'te bitti | ✅ Destekleniyor | Demo uygulama |
| .NET 8 (LTS) | Kasım 2026'da bitti | ✅ Destekleniyor | net8.0'da testler, demo uygulama |
| .NET 9 | Kasım 2026'da bitti | ✅ Destekleniyor | .NET Standard 2.0 derlemesi |
| .NET 10 (LTS) | Kasım 2028 | ✅ Destekleniyor | net10.0'da testler, demo uygulama |
| .NET 11 | Kasım 2028 | ✅ Destekleniyor | .NET Standard 2.0 derlemesi |

Yıllar içinde Excel.Labs sürümleri: v1 (2019, ilk .NET Standard 2.0 sürümü), v2 (2021, .NET 5), v3 (2024, OpenXml 3, .NET 8), v3.0.4 (Haziran 2026, .NET 10), v4 (Aralık 2026, bağımlılıksız).

### Kurulum

#### NuGet Paket Yöneticisi
```C#
PM> Install-Package Excel.Labs
```

#### .NET CLI
```C#
> dotnet add package Excel.Labs
```

<a name="release-notes"></a>

#### Sürüm notları - v4.3.1 - Aralık 2026
- **Paket ikonu:** Visual Studio ve nuget.org artık paketin yanında Excel.Labs logosunu gösterir.
- **Yeni logo:** tablo ızgarası üstünde bir X. Bu README koyu temada beyaz, açık temada lacivert logoyu gösterir.
- Kod değişikliği yok. Kütüphane 4.3.0 ile aynıdır.

#### Sürüm notları - v4.3.0 - Aralık 2026
- **Yeni:** `ExcelStreamWriter`, milyonlarca satırı sabit bellekle yazar (100.000 satır yaklaşık yarım saniye sürer).
- **Yeni:** koşullu biçimlendirme: `AddDataBar`, `AddColorScale`, `AddHighlight`.
- **Yeni:** veri doğrulama: `AddDropdown`, `AddDropdownFromRange`, `AddNumberRule`.
- **Yeni:** `Cellx.Note` ile hücre notları.
- **Yeni:** `Protect(password)` ile sayfa koruması (Excel'in sakladığı gibi tuzlu SHA-512). Düzenlenebilir hücreler için `CellStyle.Locked = false`.
- **Yeni:** yazdırma: yatay sayfa, kâğıt boyutu, sayfa genişliğine sığdırma, her sayfada tekrarlanan başlık satırları, üst ve alt bilgi. Temiz raporlar için `ShowGridLines = false`.
- **Yeni:** `ExcelWorkbook.Properties` ile belge özellikleri (başlık, yazar, şirket...).
- **Yeni ad:** `Formula` → `ExcelFormula` ve `Link` → `ExcelLink`. Böylece `DocumentFormat.OpenXml` türleriyle çakışmazlar.
- **Paket:** nuget.org sayfasında README, SourceLink ve sembol paketi (`.snupkg`). Hata ayıklarken kütüphanenin kaynak koduna girebilirsiniz. Paket bağımlılığı hâlâ yok.

#### Sürüm notları - v4.2.0 - Aralık 2026
- **Yeni:** birden çok sayfalı çalışma kitapları için `ExcelWorkbook` ve `ExcelSheet`.
- **Yeni:** `ExcelSheet.AddTable`, bir `List<T>` ya da `DataTable`'ı filtre düğmeli ve şeritli satırlı bir Excel tablosu olarak yazar. `[ExcelColumn]` özellikleri yeniden adlandırır, sıralar, biçimlendirir ya da atlar.
- **Yeni:** `ExcelLabs.SaveList` ve `ExcelLabs.ListToBytes`: bütün bir liste tek satırda.
- **Yeni:** tipli değerler. `new Cellx(row, value)` sayıları, `bool`, `DateTime`, `DateTimeOffset` ve `TimeSpan` değerlerini kabul eder. Tarihler kullanıcının kısa tarih biçimiyle görünür.
- **Yeni:** dosya açılınca Excel'in hesapladığı `ExcelFormula` hücreleri. Web, e-posta ve çalışma kitabı içi bağlantılar için `ExcelLink` hücreleri.

#### Sürüm notları - v4.1.0 - Aralık 2026
- **Yeni:** `CellStyle` ile `Cellx.Style`: kalın, italik, altı çizili, üstü çizili, yazı tipi adı, boyutu ve rengi, dolgu rengi, kenarlık, hizalama, metni kaydırma ve sayı biçimleri.
- **Yeni:** `SheetOptions`: sütun genişliği, otomatik sütun genişliği, satır yüksekliği, birleştirilmiş hücreler, sabit satır ve sütunlar.
- Aynı stil, kaç hücre kullanırsa kullansın dosyada bir kez saklanır.
- Boş değerler boş hücre olarak yazılır. Böylece stilli boş bir hücre, birleştirilmiş başlığı doldurabilir.

#### Sürüm notları - v4.0.0 - Aralık 2026
- **Paket bağımlılığı yok:** DocumentFormat.OpenXml kaldırıldı. Uygulamanız artık ~8,5 MB'lık dolaylı paket indirmez.
- **Düzeltme:** sütun adı olmayan hücreler, geçersiz `-1` yerine gerçek bir başvuru alır (A1, B1, ...).
- **Düzeltme:** sayılar artık makinenin kültür ayarına bağlı değil. `1500.75` sayıdır, `1,500` metin kalır. Böylece Excel dosyayı onarmak istemez.
- **Düzeltme:** hücreleri istediğiniz sırada ekleyebilirsiniz. Kütüphane satır ve sütunları sıralar.
- **Daha güvenli:** başlık düz bir dosya adı olmalıdır (`..` ya da yol ayırıcı içeremez). Kütüphane geçersiz sayfa adlarını düzeltir, dosya bozulmaz.
- **Yeni:** web API'lerinden diske dokunmadan dosya döndürmek için `SaveToStream` ve `ToBytes`.
- **Yeni:** `ColumnIndexToColumnLetter`'ın tersi olan `ColumnLetterToColumnIndex`.
- Public API değişmedi. Mevcut kod önceki gibi derlenir ve çalışır.

#### Sürüm notları - v3.0.4 - Haziran 2026
- .NET 10 desteği
- DocumentFormat.OpenXml 3.5.1
- Geçici dosyaların paylaşılabilir kalması ve kapanınca silinmemesi düzeltildi
- SaveFileWithCleanXmlText, CleanTextForXml ve ColumnIndexToColumnLetter fonksiyonları eklendi

### Tanım

#### Model
```C#
public class Cellx
{
   public int RowIndex { get; set; }
   public string ColumnName { get; set; }
   public string Value { get; set; }
}
```

#### Kullanım
```markdown
1. Bir hücre listesi oluşturun
2. Veri ekleyin
3. SaveFile fonksiyonunu çağırın

Haziran 2024 v3.0.3 güncellemesiyle gelen isteğe bağlı adımlar
4. XML açısından güvenli SaveFileWithCleanXmlText fonksiyonunu çağırın
5. XML'de izin verilmeyen karakterleri temizlemek için CleanTextForXml'i çağırın
6. Bir sayıyı Excel sütun harfine çevirmek için ColumnIndexToColumnLetter'ı çağırın (1 → A)

Aralık 2026 v4.0.0 güncellemesiyle gelenler
7. Dosyayı diske yazmadan almak için ToBytes ya da SaveToStream'i çağırın
8. Excel sütun harfini sayıya çevirmek için ColumnLetterToColumnIndex'i çağırın (AB → 28)
```

```C#
string title = "Excel Labs NuGet";
string sheetName = "Simple and Fast";
string path = AppDomain.CurrentDomain.BaseDirectory;

// 1. create a cell list
List<Cellx> cells = new List<Cellx>();

// 2. values as an array
List<string> languages = new List<string>() {
    "Java", // A
    "C#", // B
    "Javascript", // C
    "Swift", // D
    "Php", // E
    "Python", // F
    "Go", // G
    "Swift", // H
    "", // I
    "", // J
    "", // K
    "Objective-C", // L
    "C++", // M
    "F#", // N
    "2024 June" // O
};
    
foreach (string lang in languages)
{
    // no column name for ordered columns
    cells.Add(new Cellx(1, lang));
}

// 3. single value with column name
cells.Add(new Cellx(2, "Fortran", "A"));
cells.Add(new Cellx(2, "Cobol", "D"));
cells.Add(new Cellx(2, "Pascal", "I"));

// 4. single value without column name
cells.Add(new Cellx(3, "Visual Studio"));
cells.Add(new Cellx(3, "Webstorm"));
cells.Add(new Cellx(3, "Xcode"));
cells.Add(new Cellx(3, "Notepad"));

// call save function
ExcelLabs.SaveFile(title, path, sheetName, cells);

// call safe save function
ExcelLabs.SaveFileWithCleanXmlText(title, path, sheetName, cells);

// clean not-allowed XML characters
string safeToWriteText = ExcelLabs.CleanTextForXml(title + " safe");
Console.WriteLine("Safe text: " + safeToWriteText);

// convert integer to Excel Column Letter like 1 to A
string excelColumnLetter1 = ExcelLabs.ColumnIndexToColumnLetter(1);
Console.WriteLine("1 to column letter: " + excelColumnLetter1); // A

// convert integer to Excel Column Letter like 1 to G
string excelColumnLetter7 = ExcelLabs.ColumnIndexToColumnLetter(7);
Console.WriteLine("7 to column letter: " + excelColumnLetter7); // G

// v4.0.0: get the file as bytes, for example in an ASP.NET Core controller
byte[] bytes = ExcelLabs.ToBytes(sheetName, cells);
// return File(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "report.xlsx");

// v4.0.0: or write it straight into any stream
using (var stream = File.Create(Path.Combine(path, "report.xlsx")))
{
    ExcelLabs.SaveToStream(stream, sheetName, cells);
}

// v4.0.0: convert Excel Column Letter to integer like AB to 28
int columnIndex = ExcelLabs.ColumnLetterToColumnIndex("AB"); // 28
```

#### Stil ve düzen (v4.1.0)
![Stilli rapor](docs/images/styled-report.png)

```C#
var title = new CellStyle { Bold = true, FontSize = 16, FontColor = "#FFFFFF", FillColor = "#1F4E78", HorizontalAlign = HorizontalAlign.Center };
var header = new CellStyle { Bold = true, FillColor = "#DDEBF7", Border = BorderLine.Thin, HorizontalAlign = HorizontalAlign.Center };
var money = new CellStyle { NumberFormat = "#,##0.00", Border = BorderLine.Thin };
var percent = new CellStyle { NumberFormat = "0.0%", FontColor = "#375623" };

var cells = new List<Cellx>
{
    new Cellx(1, "Sales Report 2026") { Style = title },
    new Cellx(2, "Region") { Style = header }, new Cellx(2, "Q1") { Style = header }, new Cellx(2, "Growth") { Style = header },
    new Cellx(3, "Europe"), new Cellx(3, "120500.5") { Style = money }, new Cellx(3, "0.1137") { Style = percent },
};

var layout = new SheetOptions { FreezeRows = 2, AutoFitColumns = true }
    .Merge("A1:C1")          // title across three columns
    .SetRowHeight(1, 28)
    .SetColumnWidth("A", 20); // manual widths win over auto-fit

ExcelLabs.SaveFile("report", path, "Sales", cells, layout);
```

| `CellStyle` | Değerler |
| :-- | :-- |
| `Bold`, `Italic`, `Underline`, `Strikethrough`, `WrapText` | `true` / `false` |
| `FontName`, `FontSize` | `"Arial"`, `12` (varsayılan Calibri 11) |
| `FontColor`, `FillColor`, `BorderColor` | `"#C00000"`, `"C00000"` ya da `"FFC00000"` |
| `Border` | `BorderLine.Thin`, `Medium`, `Thick`, `Dashed`, `Dotted`, `Double` |
| `HorizontalAlign`, `VerticalAlign` | `Left`, `Center`, `Right`, `Justify` / `Top`, `Center`, `Bottom` |
| `NumberFormat` | Herhangi bir Excel biçimi: `"#,##0.00"`, `"0%"`, `"dd.mm.yyyy"`, `"#,##0 \"₺\""` |

#### Listeler, tablolar ve çalışma kitapları (v4.2.0)
![Excel tablosu](docs/images/excel-table.png)

```C#
public class Product
{
    [ExcelColumn(Order = 0)] public int Id { get; set; }
    public string Name { get; set; }
    [ExcelColumn(NumberFormat = "#,##0.00")] public decimal Price { get; set; }
    public DateTime Added { get; set; }
    public bool InStock { get; set; }
    [ExcelColumn(Ignore = true)] public string InternalCode { get; set; }
}

// one line: an Excel table with a frozen header and fitted columns
ExcelLabs.SaveList("products", path, "Products", products);

// several sheets, formulas and links
var workbook = new ExcelWorkbook();
workbook.AddSheet("Products").AddTable(products, "A1", new TableOptions { Name = "Products", Style = "TableStyleMedium2" });

workbook.AddSheet("Summary")
    .Add(new Cellx(1, "Total price"))
    .Add(new Cellx(1, new ExcelFormula("SUM(Products[Price])")))
    .Add(new Cellx(2, "Created"))
    .Add(new Cellx(2, DateTime.Today))
    .Add(new Cellx(3, new ExcelLink("https://github.com/doxa-labs/ExcelLabs", "ExcelLabs on GitHub")))
    .Add(new Cellx(4, new ExcelLink("#Products!A1", "Back to the list")));

workbook.SaveFile("report", path);            // or workbook.ToBytes() / workbook.SaveToStream(stream)
```

![Formüller ve bağlantılar](docs/images/formulas-links.png)

`AddTable` bir `DataTable` da kabul eder. Kalın başlıklı düz hücreler için `TableOptions.AsExcelTable = false` kullanın.

#### Kurallar, notlar, yazdırma ve koruma (v4.3.0)
![Koşullu biçimlendirme](docs/images/conditional-formats.png)

```C#
var workbook = new ExcelWorkbook();
workbook.Properties.Title = "Targets 2026";
workbook.Properties.Author = "Doxa Labs";

ExcelSheet sheet = workbook.AddSheet("Targets");
sheet.Add(new Cellx(1, "Status") { Note = "Pick a status from the list" });
// ... rows ...
sheet.Add(new Cellx(2, "Open", "D") { Style = new CellStyle { Locked = false } }); // stays editable

sheet.Options
    .AddDataBar("B2:B5")
    .AddColorScale("C2:C5")
    .AddHighlight("C2:C5", HighlightCondition.LessThan, 50, new CellStyle { FontColor = "#9C0006", Bold = true })
    .AddDropdown("D2:D5", new[] { "Open", "Done", "Late" }, "Use Open, Done or Late.")
    .AddNumberRule("E2:E5", 0, 100, wholeNumbersOnly: true)
    .Protect("password");

sheet.Options.ShowGridLines = false;
sheet.Options.Print.Landscape = true;
sheet.Options.Print.PaperSize = PaperSize.A4;
sheet.Options.Print.FitToPageWidth = true;
sheet.Options.Print.RepeatHeaderRows = 1;
sheet.Options.Print.Footer = "Page &P of &N";

workbook.SaveFile("targets", path);
```

#### Milyonlarca satır (v4.3.0)
`ExcelStreamWriter` her satırı doğrudan dosyaya yazar. Bellek kullanımı sabit kalır. Bu yüzden bir milyon satır sorun olmaz.

```C#
using (var writer = ExcelStreamWriter.CreateFile("orders", path, "Orders"))   // or new ExcelStreamWriter(stream)
{
    writer.Options.FreezeRows = 1;
    writer.Options.SetColumnWidth("D", 18);   // set widths before the first row
    writer.WriteHeader("Id", "Customer", "Amount", "Date");
    foreach (var order in orders)
    {
        writer.WriteRow(order.Id, order.Customer, order.Amount, order.Date);
    }
}
```

`WriteRow` metni hiçbir zaman sayıya çevirmez, `"007"` olduğu gibi kalır. Satırlar bellekte tutulmaz. Bu yüzden `AutoFitColumns` burada dikkate alınmaz.

#### Değerler nasıl yazılır
| Değer | Yazıldığı biçim |
| :-- | :-- |
| `"1500"`, `"-2.5"`, `"1e3"` | Sayı |
| `"1,500"`, `"1,5"`, `"12abc"` | Metin (sayılar, makinenin kültür ayarından bağımsız olarak invariant biçimi kullanır) |
| `null` ya da `""` | Boş hücre (`SaveFileWithCleanXmlText`'te `"-"`) |
| Sütun adı olmayan hücre | Aynı satırda son kullanılan sütundan sonraki sütun |
| Aynı hücre iki kez | Son değer geçerli olur |
| `int`, `long`, `decimal`, `double`... | Sayı |
| `object` olarak verilen `string` ya da `AddTable`'daki string özellik | Olduğu gibi metin: `"007"` sıfırlarını korur |
| `bool` | TRUE / FALSE |
| `DateTime`, `DateTimeOffset` | Kullanıcının kısa tarih biçiminde tarih (1900 öncesi: metin) |
| `TimeSpan` | 26:30:00 gibi bir süre |
| `ExcelFormula` | Excel dosyayı açınca hesaplanan formül |
| `ExcelLink` | Tıklanabilir bağlantı metni |

#### Ekran görüntüsü
![labs](https://user-images.githubusercontent.com/602600/108699615-7f46aa80-7516-11eb-9d46-ff845187ae87.jpg)

### Destek ve iletişim

https://github.com/doxa-labs/ExcelLabs ya da http://doxalabs.co.uk adresini ziyaret edin.

### Lisans

Excel Labs, [MIT lisansı](LICENSE) ile yayımlanır.
