# ExcelLabs — Güvenlik ve Güncelleme Raporu

**Tarih:** 17 Temmuz 2026
**Kapsam:** `Excel.Labs` kütüphanesi (NuGet paketi), demo projeleri, CI workflow ve repo yapısı
**Kullanılan araçlar:** `dotnet list package --vulnerable --include-transitive`, `dotnet list package --outdated`, Release build uyarı analizi, manuel kod incelemesi

> **Durum (9 Aralık 2026):** v4.0–v4.3 ve sonraki repo PR'ları maddelerin çoğunu kapattı. Her maddenin güncel durumu [6. bölümdeki tablonun](#6-öncelikli-aksiyon-tablosu) **Durum** sütununda yazar. Aşağıdaki 1–5. bölümler Temmuz 2026'daki durumu anlatır ve değiştirilmedi.
>
> - Kütüphanenin artık hiç paket bağımlılığı yok (v4.0.0). 2.1'deki `DocumentFormat.OpenXml` yalnız test projesinde, çıktıyı resmi şemayla doğrulamak için kalır.
> - Raporun tabloda olmayan maddeleri: 3.4 ✅ (v4.0.0: hücre tipi temizlenmiş metinden hesaplanır), 3.6 🟡 (boş metin → `"-"` davranışı belgelendi, değişikliği bir sonraki major sürüme kaldı), 2.2'deki EOL notu ✅ (README "Platform support" bölümü).
> - Açık kalanlar: GitHub'da private vulnerability reporting ayarı, nuget.org 2FA ve prefix reservation kontrolü (madde 11).

---

## 1. Özet

Paketin bağımlılık tarafı temiz durumda: **bilinen bir güvenlik açığı (CVE) tespit edilmedi** ve `DocumentFormat.OpenXml 3.5.1` şu an yayında olan en güncel sürüm. Build sıfır warning ile geçiyor; `Close()` yerine `Dispose()` kullanımı zaten doğru şekilde yapılmış.

Ancak kod düzeyinde **2 önemli bug** (culture kaynaklı bozuk dosya üretimi ve geçersiz `CellReference`), **1 güvenlik sertleştirme ihtiyacı** (path traversal riski) ve açık kaynak bir proje için **eksik repo dosyaları** (LICENSE, SECURITY.md, Dependabot) tespit edildi. Detaylar aşağıda, öncelik sırasına göre bir aksiyon tablosu en sondadır.

---

## 2. Bağımlılık Taraması Sonuçları

### 2.1. Kütüphane (`Excel.Labs`) — Temiz ✅

| Kontrol | Sonuç |
| :-- | :-- |
| `dotnet list package --vulnerable --include-transitive` | Açık yok (transitive bağımlılıklar dahil) |
| `dotnet list package --outdated` | Güncelleme yok — `DocumentFormat.OpenXml 3.5.1` en güncel sürüm |
| Release build | 0 warning, 0 error |

Tek doğrudan bağımlılık `DocumentFormat.OpenXml` ve güncel. Bu iyi bir durum: bağımlılık yüzeyi ne kadar küçükse, paketi kullananlara taşınan risk o kadar az.

### 2.2. Demo projeleri — Küçük tutarsızlıklar ⚠️

- `Excel.Labs.Demo` (net472, eski tip csproj): `packages.config` içinde sadece `System.IO.FileSystem.Primitives 4.3.0` ve `System.IO.Packaging 10.0.8` var; `DocumentFormat.OpenXml` referansı **yok**. `packages/` klasöründe ise eski `DocumentFormat.OpenXml.Framework 3.0.2` duruyor. Kütüphane 3.5.1 kullandığı için bu demo çalışma zamanında (runtime) assembly bulamama hatası verebilir. `packages.config` tabanlı projeler `dotnet list package --vulnerable` taramasına da girmiyor — yani bu proje tarama kapsamı dışında kalıyor.
- .NET 5, 6 ve 7 destek süresi dolmuş (end-of-life) sürümler. Demo olarak kalmalarında sakınca yok ama README'de "bu demolar tarihsel amaçlıdır, güncel örnek NET10Demo'dur" gibi bir not düşülmesi kullanıcıları doğru örneğe yönlendirir.

---

## 3. Kod Düzeyinde Bulgular

### 3.1. 🔴 Culture (yerel ayar) kaynaklı bozuk dosya üretimi — `ResolveCellDataTypeOnValue`

`Excel.Labs/Models/ExcelLabs.cs:248`

```csharp
if (int.TryParse(text, out intVal) || double.TryParse(text, out doubleVal))
    return CellValues.Number;
```

`double.TryParse` varsayılan olarak çalışan makinenin culture ayarını kullanır. Türkçe (`tr-TR`) bir sistemde `"1,5"` değeri sayı olarak parse edilir ve hücre `Number` tipiyle yazılır — ama xlsx formatında sayılar **invariant** biçimde (`1.5`, nokta ile) olmak zorundadır. Sonuç: Excel'in "onarım" uyarısı verdiği veya yanlış okuduğu bozuk dosya. Ayrıca `"007"` gibi öndeki sıfırları anlamlı değerler `Number` sayıldığı için sıfırlarını kaybeder.

**Öneri:**

```csharp
double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out _)
```

kullanılmalı; böylece davranış makineden bağımsız ve xlsx spesifikasyonuyla uyumlu olur.

### 3.2. 🔴 Geçersiz `CellReference` — `"-1"` değeri XML'e yazılıyor

`Excel.Labs/Models/ExcelLabs.cs:80-87` (aynısı `SaveFileWithCleanXmlText` içinde de var)

`ColumnName` verilmediğinde (constructor varsayılanı `"-1"`) kod, hücreye `r="-1"` şeklinde bir `CellReference` yazıyor. `-1` geçerli bir hücre referansı değildir (spesifikasyona göre `A1`, `B2` gibi olmalı). Excel dosyayı çoğu zaman tolere etse de, katı davranan okuyucular (bazı third-party parser'lar, LibreOffice'in eski sürümleri) dosyayı geçersiz sayabilir.

**Öneri:** "Sıralı kolon" (ordered) modunda `CellReference` hiç set edilmemeli (`null` bırakılmalı). OpenXml, referanssız hücreleri satır içindeki sıralarına göre zaten doğru yerleştirir.

### 3.3. 🟠 Path traversal / dosya üzerine yazma riski — `SaveFile` parametreleri

`Excel.Labs/Models/ExcelLabs.cs:38`

```csharp
string fullPath = Path.Combine(path, title + ".xlsx");
```

`title` doğrudan dosya adına gidiyor. Bu bir kütüphane olduğu için `title` çoğu zaman uygulama geliştiricisinin kontrolünde; ancak paketi kullanan bir uygulama `title` alanına **son kullanıcı girdisi** geçirirse:

- `title = "..\\..\\web.config"` gibi bir değer hedef klasörün dışına yazar (path traversal),
- `Path.Combine` ikinci parametre rooted ise (`C:\...`) ilk parametreyi tamamen yok sayar — yani mutlak yol verilirse `path` parametresi devre dışı kalır.

Bu, kütüphanenin kendisinde bir açık değil ama herkese açık bir NuGet paketinde **savunmacı davranış** beklenir.

**Öneri:** `title` içinde `Path.GetInvalidFileNameChars()` karakterleri ve yol ayracı varsa exception fırlatılmalı; oluşan `fullPath`'in `Path.GetFullPath` ile çözümlenip `path` altında kaldığı doğrulanmalı. Aynı kontrol `sheetName` için de yapılmalı (bkz. 3.5).

### 3.4. 🟠 `SaveFileWithCleanXmlText` içinde tip/değer tutarsızlığı

`Excel.Labs/Models/ExcelLabs.cs:177`

```csharp
CellValue = new CellValue(CleanTextForXml(item.Value)),
DataType = ResolveCellDataTypeOnValue(item.Value).Value
```

Hücre değeri **temizlenmiş** metinden, hücre tipi ise **ham** metinden hesaplanıyor. Temizlik değeri değiştirirse (örneğin boş string `"-"` olur) tip ile değer birbirini tutmaz: ham değer boş → tip `Number` değil sorun yok; ama ham değer `"12\0"` (NUL karakteri) gibi bir şeyse tip `String`, temizlenmiş değer `"12"` olur ve tutarsızlık oluşur. `DataType` da `CleanTextForXml` sonucundan hesaplanmalı.

### 3.5. 🟡 `sheetName` doğrulanmıyor

Excel sayfa adları en fazla 31 karakter olabilir ve `: \ / ? * [ ]` karakterlerini içeremez. Geçersiz bir `sheetName` şu an sessizce yazılıyor ve Excel'de "dosya bozuk" uyarısına yol açıyor. Kaydetmeden önce doğrulanıp anlamlı bir exception fırlatılması (mevcut `ZeroIndexException` / `NullCellListException` desenine uygun şekilde) kullanıcı deneyimini iyileştirir.

### 3.6. 🟡 `CleanTextForXml` boş metni `"-"` yapıyor

`Excel.Labs/Models/ExcelLabs.cs:203-206` — boş veya null metin `"-"` olarak dönüyor. Bu, kullanıcının verisini sessizce değiştiren şaşırtıcı bir davranış: boş hücre bekleyen biri `-` görüyor. En azından XML dokümantasyon yorumunda açıkça belirtilmeli; bir sonraki major sürümde boş string döndürmek daha doğru olur (davranış değişikliği olduğu için minor sürümde yapılmamalı). Aynı şekilde `catch { return "-"; }` bloğu hatayı yutuyor — hangi durumda buraya düşüleceği belirsiz ve veri kaybını gizliyor.

### 3.7. 🟢 `Dispose()` konusu — zaten doğru, küçük bir sadeleştirme kalmış

`Close()` obsolete sorunu zaten çözülmüş durumda; ek bir aksiyon gerekmiyor. Tek not: `using` bloğu zaten `Dispose()` çağırdığı için `ExcelLabs.cs:102` ve `:192`'deki **açık `spreadsheetDocument.Dispose()` çağrıları gereksiz** (zararsız ama kafa karıştırıcı — `Dispose` iki kez çalışıyor). `using` bırakılıp açık çağrılar ve ilgili yorum blokları silinebilir.

### 3.8. 🟢 Kod tekrarı — `SaveFile` ve `SaveFileWithCleanXmlText`

İki metod ~70 satırlık birebir kopya; tek fark hücre değerinin temizlenip temizlenmediği. Ortak bir private core metoda (`SaveFileCore(..., bool cleanXmlText)`) indirilmesi, 3.1 ve 3.2 gibi düzeltmelerin iki yerde birden yapılma (ve birinin unutulma) riskini ortadan kaldırır.

---

## 4. Paket ve Build İyileştirmeleri

### 4.1. 🟠 Hardcoded `DocumentationFile` yolları

`Excel.Labs/Excel.Labs.csproj:25-31` — Debug ve Release için `C:\Users\fatih\...` şeklinde makineye özel mutlak yollar tanımlı. Repoyu clone'layan herhangi biri için bu yollar geçersiz. Her iki blok silinip yerine tek satır:

```xml
<GenerateDocumentationFile>true</GenerateDocumentationFile>
```

konulmalı. Ayrıca üretilen `Excel.Labs.xml` dosyası git'te takip ediliyor; generated dosya olduğu için `.gitignore`'a eklenip repodan çıkarılabilir.

### 4.2. 🟡 NuGet paket metadata eksikleri

Herkese açık bir paket için nuget.org sayfasını ve güvenilirliği doğrudan etkileyen eksikler:

- **`PackageReadmeFile`** yok → nuget.org'da paket sayfası README göstermiyor. `README.md` pakete gömülmeli.
- **`PackageIcon`** yok (sadece `ApplicationIcon` var, o exe icon'udur) → nuget.org'da logo çıkmıyor.
- **SourceLink** yok → `Microsoft.SourceLink.GitHub` + `PublishRepositoryUrl` + `EmbedUntrackedSources` eklenmesi, kullanıcıların debug sırasında kaynak koda inebilmesini sağlar ve paketin gerçekten bu repodan build edildiğini doğrulanabilir kılar.
- **Symbol paketi** yok → `<IncludeSymbols>true</IncludeSymbols>` + `<SymbolPackageFormat>snupkg</SymbolPackageFormat>`.
- **`ContinuousIntegrationBuild`** → CI'da `-p:ContinuousIntegrationBuild=true` ile deterministic build işaretlenmeli.

### 4.3. 🟢 Target framework

`netstandard2.0` doğru tercih — .NET Framework 4.6.2+'dan .NET 10'a kadar her şeyi kapsıyor. Değiştirmeye gerek yok.

---

## 5. Repo ve Açık Kaynak Süreç Güvenliği

### 5.1. 🔴 `LICENSE` dosyası yok

README "MIT license" diyor ve csproj'da `PackageLicenseExpression` MIT olarak tanımlı, ama repoda **LICENSE dosyası yok**. Bu hukuken belirsizlik yaratır (GitHub da repoyu "lisanssız" sayar) ve kurumsal kullanıcıların license tarama araçları projeyi reddedebilir. Repo köküne standart MIT metniyle `LICENSE` dosyası eklenmelidir. **En hızlı kazanım budur.**

### 5.2. 🟠 `SECURITY.md` yok

Herkese açık bir pakette, güvenlik açığı bulan birinin bunu nasıl özel olarak bildireceği tanımlı olmalı. Kısa bir `SECURITY.md` (desteklenen sürümler + bildirim adresi) ve GitHub'ın **Private Vulnerability Reporting** özelliğinin repo ayarlarından açılması önerilir.

### 5.3. 🟠 Otomatik bağımlılık ve kod taraması yok

- **Dependabot:** `.github/dependabot.yml` eklenerek hem NuGet bağımlılıkları hem GitHub Actions sürümleri için otomatik güncelleme PR'ları açılması sağlanmalı. Bugün açık yok, ama yarın `DocumentFormat.OpenXml`'de bir CVE çıkarsa haberdar olmanın otomatik yolu şu an mevcut değil.
- **CodeQL:** GitHub'ın ücretsiz code scanning workflow'u (`codeql.yml`) eklenebilir; C# için hazır şablon var.

### 5.4. 🟡 CI'da `dotnet test` var ama test projesi yok

`workflow.yml` `dotnet test` çalıştırıyor fakat solution'da hiç test projesi olmadığı için adım her zaman "başarılı" geçiyor — yanıltıcı bir yeşil tik. Küçük bir xUnit projesi ile en azından şunlar test edilmeli: culture bağımsız sayı tespiti (3.1), geçersiz `sheetName`/`title` reddi (3.3, 3.5), `CleanTextForXml` davranışı, üretilen dosyanın OpenXml validator'dan (`OpenXmlValidator`) geçmesi. Bu son madde 3.2'deki gibi hataları CI'da otomatik yakalar.

### 5.5. 🟡 NuGet yayınlama güvenliği

Rapor kapsamında doğrulanamayan ama kontrol edilmesi gereken hesap tarafı ayarlar:

- nuget.org hesabında **2FA** açık olmalı.
- API key yerine nuget.org'un **Trusted Publishing** (GitHub Actions OIDC) desteğine geçilmesi, sızdırılabilecek uzun ömürlü key riskini ortadan kaldırır.
- Paket ID'si için **Package ID prefix reservation** (`Excel.Labs` / `Doxa.*`) başvurusu, taklit paket (typosquatting) riskini azaltır.

---

## 6. Öncelikli Aksiyon Tablosu

| # | Öncelik | Aksiyon | Etki | Durum |
| :-- | :-- | :-- | :-- | :-- |
| 1 | 🔴 Yüksek | `LICENSE` dosyası ekle (5.1) | Hukuki netlik, 2 dakikalık iş | ✅ Yapıldı: MIT `LICENSE` ([#27](https://github.com/doxa-labs/ExcelLabs/pull/27)) |
| 2 | 🔴 Yüksek | `double.TryParse`'a `InvariantCulture` ekle (3.1) | tr-TR gibi sistemlerde bozuk dosya üretimini engeller | ✅ Yapıldı: v4.0.0 ([#23](https://github.com/doxa-labs/ExcelLabs/pull/23)). Sayı yalnız invariant xsd:double biçiminde sayı olur, `"1,500"` metin kalır |
| 3 | 🔴 Yüksek | `CellReference = "-1"` yerine `null` bırak (3.2) | Spesifikasyona uygun, geçerli xlsx | ✅ Yapıldı: v4.0.0 ([#23](https://github.com/doxa-labs/ExcelLabs/pull/23)). Kolonsuz hücre gerçek referans alır (A1, B1...) |
| 4 | 🟠 Orta | `title` / `path` / `sheetName` doğrulaması (3.3, 3.5) | Path traversal sertleştirmesi + bozuk dosya önleme | ✅ Yapıldı: v4.0.0 ([#23](https://github.com/doxa-labs/ExcelLabs/pull/23)). `title` düz dosya adı olmalı, geçersiz sayfa adı geçerli hâle getirilir |
| 5 | 🟠 Orta | `SECURITY.md` + Dependabot + CodeQL (5.2, 5.3) | Gelecek açıklardan otomatik haberdar olma | ✅ Yapıldı: `SECURITY.md` ([#28](https://github.com/doxa-labs/ExcelLabs/pull/28)), Dependabot ([#29](https://github.com/doxa-labs/ExcelLabs/pull/29)), CodeQL ([#30](https://github.com/doxa-labs/ExcelLabs/pull/30)). ⚠️ Repo ayarında private vulnerability reporting açılmalı |
| 6 | 🟠 Orta | Hardcoded `DocumentationFile` → `GenerateDocumentationFile` (4.1) | Herkes build alabilir | ✅ Yapıldı: `GenerateDocumentationFile` ([#22](https://github.com/doxa-labs/ExcelLabs/pull/22)). Eski `Excel.Labs.xml` repodan silindi ve `.gitignore`'a eklendi ([#34](https://github.com/doxa-labs/ExcelLabs/pull/34)) |
| 7 | 🟠 Orta | net472 demosunun `packages.config`'ini düzelt veya demoyu SDK-style'a taşı (2.2) | Demo gerçekten çalışır hale gelir | ✅ Yapıldı: v4.0.0 ([#23](https://github.com/doxa-labs/ExcelLabs/pull/23)). Bağımlılık kalmadığı için `packages.config` silindi, demo yalnız proje referansı kullanır |
| 8 | 🟡 Düşük | `PackageReadmeFile`, `PackageIcon`, SourceLink, snupkg (4.2) | nuget.org görünürlüğü ve doğrulanabilirlik | ✅ Yapıldı: README, SourceLink, snupkg, deterministic build ([#32](https://github.com/doxa-labs/ExcelLabs/pull/32)). `PackageIcon` v4.3.1 ile geldi |
| 9 | 🟡 Düşük | Test projesi ekle, `OpenXmlValidator` ile doğrula (5.4) | CI'daki `dotnet test` anlamlı olur | ✅ Yapıldı: `Excel.Labs.Tests` ([#22](https://github.com/doxa-labs/ExcelLabs/pull/22)). net10.0, net8.0 ve net472 üzerinde çalışır, her dosya resmi şemayla doğrulanır |
| 10 | 🟢 Düşük | Kod tekrarını tek core metoda indir, gereksiz `Dispose()` çağrılarını sil (3.7, 3.8) | Bakım kolaylığı | ✅ Yapıldı: v4.0.0 ([#23](https://github.com/doxa-labs/ExcelLabs/pull/23)). Bütün giriş noktaları `SheetBuilder` + `XlsxWriter` yolundan geçer, OpenXml kodu kalmadı |
| 11 | 🟢 Düşük | nuget.org 2FA / Trusted Publishing / prefix reservation kontrolü (5.5) | Tedarik zinciri (supply chain) güvenliği | 🟡 Kısmen: yayın Trusted Publishing ile yapılır (`release.yml`, saklanan API key yok). 2FA ve prefix reservation nuget.org hesap ayarıdır, paket sahibi kontrol eder |

**Not:** 3.6'daki `CleanTextForXml` boş metin → `"-"` davranışı bir breaking change olacağı için ancak bir sonraki major sürümde (4.0) değiştirilmelidir; şimdilik sadece dokümante edilmesi yeterli.

**Durum notu (8 Aralık 2026):** v4.0.0 public API'yi değiştirmedi, bu yüzden `"-"` davranışı kaldı. XML dokümantasyonu ve README bu davranışı yazar. Değişiklik bir sonraki major sürüme (v5) kaldı.
