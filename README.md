# xlsx-split

**[Türkçe](#türkçe) · [English](#english)**

---

## Türkçe

Çok sekmeli Excel (`.xlsx`) dosyalarını stil, birleştirilmiş hücre, sütun genişliği, sayı formatı ve yazdırma ayarlarını koruyarak her sekme için ayrı bir `.xlsx` dosyasına bölen Python CLI aracı.

- **Saf `openpyxl` + `rich`:** `pandas`, `tqdm` veya `xlsxwriter` bağımlılığı yoktur.
- **Kayıpsız kopyalama stratejisi:** Kaynak dosya belleğe (`io.BytesIO`) bir kez okunur; her sekme için taze bir kopya açılıp diğer sekmeler silinir.
- **Güvenli çıktı adları:** Türkçe karakterler korunur, işletim sisteminin yasakladığı karakterler ve fazla boşluklar temizlenir, çakışmada üzerine yazmak yerine `_2`, `_3` eklenir.
- **Sekmeler arası formül uyarısı:** `--values-only` kapalıyken başka sekmelere referans veren formüller (`=Sayfa1!A1`, `='KDV 2026'!B2` vb.) regex ile yakalanıp özet tablosunda raporlanır.
- **Gizli sekme koruması:** Varsayılan olarak gizli sekmeler atlanır; `--include-hidden` verildiğinde Excel'de sorun çıkarmaması için `visible` yapılarak dışa aktarılır.

### Kurulum

#### CachyOS / Arch Linux (Fish shell)

```fish
sudo pacman -S git uv
uv tool install git+https://github.com/taragay-mk/xlsx-split.git
xlsx-split --help
```

*(Komut bulunamazsa `uv tool update-shell` çalıştırıp terminali yeniden açın.)*

#### Windows 11 (PowerShell)

```powershell
winget install --id Git.Git -e --source winget
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
uv tool install git+https://github.com/taragay-mk/xlsx-split.git
xlsx-split --help
```

*(Kurulum sonrası PowerShell penceresini kapatıp yeniden açın.)*

### Kullanım

#### CachyOS / Arch Linux (Fish)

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

#### Windows 11 (PowerShell)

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

### Önemli Notlar

- **`openpyxl` OOXML uyumluluğu:** `openpyxl`, standart stilleri, birleştirilmiş hücreleri, sütun genişliklerini, sayı formatlarını ve yazdırma ayarlarını korur; ancak desteklemediği bazı gelişmiş OOXML eklentilerini (ör. bazı şekiller, Sparkline grafikleri veya gelişmiş Data Validation uzantıları) dosyayı kaydederken düşürebilir.
- **`--values-only` ve boş önbellek:** Bu seçenek `openpyxl`'in `data_only=True` modunu kullanır ve formülleri kendisi hesaplamaz. Kaynak dosya Excel/LibreOffice tarafından kaydedilmediyse veya formül önbelleği boşsa ilgili hücreler **`None` (boş)** olarak yazılabilir.

### Geliştirme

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

### Lisans

Bu proje [MIT Lisansı](LICENSE) ile lisanslanmıştır.

---

## English

A Python CLI tool that splits multi-sheet Excel (`.xlsx`) workbooks into standalone `.xlsx` files while preserving styles, merged cells, column widths, number formats, and print settings.

- **Pure `openpyxl` + `rich`:** No `pandas`, `tqdm`, or `xlsxwriter` dependencies.
- **Lossless copy strategy:** Reads the source workbook into memory (`io.BytesIO`) once, then opens a fresh copy per sheet and removes all other sheets.
- **Safe output filenames:** Preserves Turkish characters, cleans OS-forbidden characters and excess whitespace, and appends `_2`, `_3` on collisions instead of overwriting.
- **Cross-sheet formula warnings:** When `--values-only` is off, formulas referencing other sheets (e.g. `=Sayfa1!A1`, `='KDV 2026'!B2`) are detected via regex and reported in the summary table.
- **Hidden sheet handling:** Hidden sheets are skipped by default; when `--include-hidden` is set, they are exported with `sheet_state = "visible"` so Excel opens them cleanly.

### Installation

#### CachyOS / Arch Linux (Fish shell)

```fish
sudo pacman -S git uv
uv tool install git+https://github.com/taragay-mk/xlsx-split.git
xlsx-split --help
```

*(If the command is not found, run `uv tool update-shell` and restart your terminal.)*

#### Windows 11 (PowerShell)

```powershell
winget install --id Git.Git -e --source winget
powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
uv tool install git+https://github.com/taragay-mk/xlsx-split.git
xlsx-split --help
```

*(Close and reopen PowerShell after installation.)*

### Usage

#### CachyOS / Arch Linux (Fish)

```fish
# Split all visible sheets into the source file's directory
xlsx-split ~/Belgeler/mali_rapor.xlsx

# Export to a target directory with a filename prefix
xlsx-split ~/Belgeler/mali_rapor.xlsx -o ./cikti --prefix 2026_11_

# Export only selected sheets (comma-separated or repeated)
xlsx-split ~/Belgeler/mali_rapor.xlsx --sheets "KDV 2026,Özet"

# Exclude specific sheets
xlsx-split ~/Belgeler/mali_rapor.xlsx --exclude "Taslak,Notlar"

# Include hidden sheets as visible workbooks
xlsx-split ~/Belgeler/mali_rapor.xlsx --include-hidden

# Write cached calculated values instead of formulas
xlsx-split ~/Belgeler/mali_rapor.xlsx --values-only
```

#### Windows 11 (PowerShell)

```powershell
xlsx-split C:\Raporlar\mali_rapor.xlsx -o C:\Raporlar\cikti --prefix 2026_11_
xlsx-split C:\Raporlar\mali_rapor.xlsx --sheets "KDV 2026,Özet" --values-only
xlsx-split C:\Raporlar\mali_rapor.xlsx --include-hidden
```

### CLI Options

| Option | Description |
| --- | --- |
| `input` | Source `.xlsx` workbook to split |
| `-o`, `--output-dir` | Output directory (default: source file's directory) |
| `--sheets` | Export only the listed sheets (comma-separated or repeated) |
| `--exclude` | Sheets to exclude (comma-separated or repeated) |
| `--include-hidden` | Export hidden (`hidden` / `veryHidden`) sheets as visible |
| `--values-only` | Write cached calculated values instead of formulas (`data_only=True`) |
| `--prefix` | Prefix added to output filenames |
| `--version` | Show version information |

### Important Notes

- **`openpyxl` OOXML compatibility:** `openpyxl` preserves standard styles, merged cells, column widths, number formats, and print settings, but may drop unsupported advanced OOXML extensions (such as certain shapes, Sparklines, or extended Data Validation rules) when saving.
- **`--values-only` and empty caches:** This flag uses `openpyxl`'s `data_only=True` mode and does not evaluate formulas itself. If the source file was not saved by Excel/LibreOffice or has empty formula caches, those cells may be written as **`None` (blank)**.

### Development

```bash
git clone https://github.com/taragay-mk/xlsx-split.git
cd xlsx-split
git config core.hooksPath .githooks
uv sync --locked
uv run ruff check .
uv run ruff format --check .
uv run pytest
```

`.github/workflows/ci.yml` and `.githooks/pre-push` run the exact same check sequence (`uv sync --locked` → `ruff check .` → `ruff format --check .` → `pytest`).

### License

Licensed under the [MIT License](LICENSE).
