# xlsx-split

Çok sekmeli Excel (`.xlsx`) dosyalarını stil, birleştirilmiş hücre, sütun genişliği, sayı formatı ve yazdırma ayarlarını koruyarak her sekme için ayrı bir `.xlsx` dosyasına bölen Python CLI aracı.

- **Saf `openpyxl` + `rich`:** `pandas`, `tqdm` veya `xlsxwriter` bağımlılığı yoktur.
- **Kayıpsız kopyalama stratejisi:** Kaynak dosya belleğe (`io.BytesIO`) bir kez okunur; her sekme için taze bir kopya açılıp diğer sekmeler silinir.
- **Güvenli çıktı adları:** Türkçe karakterler korunur, işletim sisteminin yasakladığı karakterler ve fazla boşluklar temizlenir, çakışmada üzerine yazmak yerine `_2`, `_3` eklenir.
- **Sekmeler arası formül uyarısı:** `--values-only` kapalıyken başka sekmelere referans veren formüller (`=Sayfa1!A1`, `='KDV 2026'!B2` vb.) regex ile yakalanıp özet tablosunda raporlanır.
- **Gizli sekme koruması:** Varsayılan olarak gizli sekmeler atlanır; `--include-hidden` verildiğinde Excel'de sorun çıkarmaması için `visible` yapılarak dışa aktarılır.

---

## Kurulum

### CachyOS / Arch Linux (Fish shell)

```fish
sudo pacman -S git uv
uv tool install git+https://github.com/taragay-mk/xlsx-split.git
xlsx-split --help
```

*(Komut bulunamazsa `uv tool update-shell` çalıştırıp terminali yeniden açın.)*

### Windows 11 (PowerShell)

```powershell
winget install --id Git.Git -e --source winget
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
uv tool install git+https://github.com/taragay-mk/xlsx-split.git
xlsx-split --help
```

*(Kurulum sonrası PowerShell penceresini kapatıp yeniden açın.)*

---

## Kullanım

### CachyOS / Arch Linux (Fish)

```fish
# Tüm görünür sekmeleri kaynak dosyanın klasörüne böl
xlsx-split ~/Belgeler/mali_rapor.xlsx

# Belirli klasöre ve önek ekleyerek dışa aktar
xlsx-split ~/Belgeler/mali_rapor.xlsx -o ./cikti --prefix 2026_11_

# Sadece seçili sekmeleri al (virgülle veya tekrarlı)
xlsx-split ~/Belgeler/mali_rapor.xlsx --sheets "KDV 2026,Özet"

# Belirli sekmeleri hariç tut
xlsx-split ~/Belgeler/mali_rapor.xlsx --exclude "Taslak,Notlar"

# Gizli sekmeleri görünür olarak dahil et
xlsx-split ~/Belgeler/mali_rapor.xlsx --include-hidden

# Formüller yerine önbelleğe alınmış hesaplanmış değerleri yaz
xlsx-split ~/Belgeler/mali_rapor.xlsx --values-only
```

### Windows 11 (PowerShell)

```powershell
xlsx-split C:\Raporlar\mali_rapor.xlsx -o C:\Raporlar\cikti --prefix 2026_11_
xlsx-split C:\Raporlar\mali_rapor.xlsx --sheets "KDV 2026,Özet" --values-only
xlsx-split C:\Raporlar\mali_rapor.xlsx --include-hidden
```

### CLI Seçenekleri

| Seçenek | Açıklama |
| --- | --- |
| `input` | Bölünecek kaynak `.xlsx` dosyası |
| `-o`, `--output-dir` | Çıktı klasörü (varsayılan: kaynak dosyanın klasörü) |
| `--sheets` | Sadece belirtilen sekmeleri dışa aktar (virgülle veya tekrarlı) |
| `--exclude` | Hariç tutulacak sekmeler (virgülle veya tekrarlı) |
| `--include-hidden` | Gizli (`hidden` / `veryHidden`) sekmeleri görünür olarak dışa aktar |
| `--values-only` | Formüller yerine önbellekteki hesaplanmış değerleri yaz (`data_only=True`) |
| `--prefix` | Çıktı dosya adlarının başına eklenecek önek |
| `--version` | Sürüm bilgisini göster |

---

## Önemli Notlar

- **`openpyxl` OOXML uyumluluğu:** `openpyxl`, standart stilleri, birleştirilmiş hücreleri, sütun genişliklerini, sayı formatlarını ve yazdırma ayarlarını korur; ancak desteklemediği bazı gelişmiş OOXML eklentilerini (ör. bazı şekiller, Sparkline grafikleri veya gelişmiş Data Validation uzantıları) dosyayı kaydederken düşürebilir.
- **`--values-only` ve boş önbellek:** Bu seçenek `openpyxl`'in `data_only=True` modunu kullanır ve formülleri kendisi hesaplamaz. Kaynak dosya Excel/LibreOffice tarafından kaydedilmediyse veya formül önbelleği boşsa ilgili hücreler **`None` (boş)** olarak yazılabilir.

---

## Geliştirme

```bash
git clone https://github.com/taragay-mk/xlsx-split.git
cd xlsx-split
git config core.hooksPath .githooks
uv sync --locked
uv run ruff check .
uv run ruff format --check .
uv run pytest
```

`.github/workflows/ci.yml` ve `.githooks/pre-push` birebir aynı kontrol sırasını çalıştırır (`uv sync --locked` → `ruff check .` → `ruff format --check .` → `pytest`).

## Lisans

Bu proje [MIT Lisansı](LICENSE) ile lisanslanmıştır.
