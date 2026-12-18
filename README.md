# luca-muavin

Luca Full Muavin (`.xlsx`) çıktısını ayrıştırarak **KDV-1 / KDV-2 ön kontrol çalışma kağıdı** ve iki bloklu **6xx Gelir/Gider** raporu üreten Python CLI ve kütüphanesi.

## Özellikler

- **Otomatik Ay Algılama:** Dosyadaki en son ayı otomatik seçer (`--month YYYY-MM` ile değiştirilebilir).
- **`KDV_Kontrol` Sekmesi:**
  - Canlı `SUMIFS` / `IF` formüllü **KDV Ön Hesaplama** (Tahakkuk/Mahsup fişlerini otomatik hariç tutar).
  - **Otomatik Kontrol Matrisi (`K1–K5`):** Tahakkuk fişi, ters kayıt, `191 ↔ 360` KDV-2 eşleşmesi, `391 / KDV İlgili 6xx` etkin oran ve `190` devir kontrolü.
  - **Alt Hesap Kırılım Özeti** ve alt alta `190 → 191 → 391` birleşik hareket tablosu (`SUBTOTAL` + `AutoFilter`).
- **`6xx_Gelir_Gider` Sekmesi (İki Ayrı Blok):**
  - **Üst Blok (KDV İlgili):** `600–612` + aynı fişte `191/391` bulunan `646/656/649/679` kayıtları (`AutoFilter` + `SUBTOTAL`).
  - **Alt Blok (KDV İlgisiz):** `620–632`, `660–661` yansıtmaları ve KDV'siz kur değerleme kayıtları.

## Kurulum ve Kullanım

```bash
uv run luca-muavin full_muavin.xlsx
uv run luca-muavin full_muavin.xlsx --month 2026-11 -o kdv_kontrol.xlsx
```

## Geliştirme

```bash
uv sync --all-extras
uv run ruff check .
uv run pytest -v
```
