# İhale Asistanı

İhale Asistanı, yüklenen **Birim Fiyat Teklif Cetveli** dosyasındaki poz numaralarını PTT, ÇŞB ve KTB 2026 yerel fiyat kataloğuyla eşleştirir. Birim fiyatları ve tutarları içeren bir Excel kopyası oluşturur. İhale portallarına giriş ve otomatik teklif gönderimi kapsam dışındadır.

## Windows kurulumu

Python 3.13 veya daha yeni bir sürümle proje kökünde PowerShell açın.

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e .
```

Kurulumdan sonra katalog oluşturma ve fiyatlandırma yerel olarak çalışır. Çalışma kitapları makinenizde kalır. Kurum adı, yıl, poz numarası ve iş tanımından üretilen kayıt kimliği, ChromaDB’nin yazma işlemi için gereken yerel vektörü de belirler. Fiyatlandırma yalnızca birebir poz numarası sorgusuyla çalışır. API anahtarı veya model kurulumu gerekmez.

## 2026 fiyat kataloğu

Standartlaştırılmış üç dosyayı `data/` altında tutun.

| Kurum | Dosya |
|---|---|
| PTT | `PTT 2026.xlsx` |
| ÇŞB | `ÇŞB 2026 BİRİM FİYATLAR.xlsx` |
| KTB | `kultur-ve-turizm-bakanligi-2026-birim-fiyatlari-fi.xlsx` |

Her dolu sekmenin ilk dolu satırı tam olarak `POZ NO`, `IS TANIMI`, `BIRIMI` ve `BIRIM FIYAT` alanlarını içermelidir. Veri satırlarında dört alan da zorunludur. Baştaki sıfırları korumak için poz numaralarını Excel’de metin olarak saklayın. Sayısal fiyat hücreleri ve `1.250,50` gibi Türkçe biçimli fiyat metinleri desteklenir.

Projenizin fiyat dönemine uygun resmi yayınları kullanın. Kurumların yayımladığı düzeltme ve aylık güncellemeleri kaynak dosyaları hazırlarken kontrol edin. [PTT duyurusu](https://www.ptt.gov.tr/duyurular/202609-ptt-as-yapi-daire-baskanligi-ozel-birim-fiyatlari-rayicleri-ve-tuik-endeksi-eslestirme-kodlari-93e35c75284846ddb28a7fa2c83fcad8) · [ÇŞB fiyat listeleri](https://yfk.csb.gov.tr/birim-fiyatlar-100468) · [KTB fiyat listeleri](https://kvmgm.ktb.gov.tr/TR-447694/2026-yili-birim-fiyat-listeleri-birim-fiyat-analiz-ve-tarifleri-kitabi.html)

```powershell
.\.venv\Scripts\python.exe ingestion.py --validate-only
.\.venv\Scripts\python.exe ingestion.py
```

Dosyalar başka bir klasördeyse her iki komuta `--data-dir <klasör>` ekleyin. Kataloğu yenilemeden önce Streamlit’i kapatın. İçe aktarıcı üç dosyayı doğrular, kayıtları geçici bir dizinde gruplar halinde saklar ve toplam kayıt sayısını kontrol eder. Başarılı oluşturmanın ardından `chroma_db/` etkinleştirilir. Varsa önceki katalog `outputs/chroma-backup-*` altında yedeklenir. Doğrulama veya katalog oluşturma başarısız olursa etkin katalog korunur.

Uygulama gömülü ChromaDB `PersistentClient` kullanır. ChromaDB 1.5.9 için bildirilen açıklar sunucu modunu etkiler. Kataloğu ayrı bir ChromaDB sunucusu olarak çalıştırmayın. [ChromaDB güvenlik takibi](https://github.com/chroma-core/chroma/issues/7909)

## Teklif cetvelini fiyatlandırma

```powershell
.\.venv\Scripts\python.exe -m streamlit run app.py --server.address 127.0.0.1 --browser.gatherUsageStats false
```

`TEKLİF CETVELİ.xlsx` dosyasını yükleyip **Fiyatlandır**’ı seçin. Etkin sekmede `İş Kalemi No` veya `Poz No` ile `Miktar`, `Birim Fiyat` ve `Tutar` başlıkları aranır. Sonuç dosyası bellekte oluşturulur. Komut satırı için `python main.py "TEKLİF CETVELİ.xlsx"` da aynı katalog ve eşleştirme kodunu kullanır.

- Katalog sorgusu poz numarasını birebir karşılaştırır ve PTT, ÇŞB ile KTB’nin 2026 kayıtlarıyla sınırlıdır. Bir poz için birim veya fiyat çelişiyorsa satır anomali raporuna girer.
- Eşleşmeyen pozların yazılabilir `Birim Fiyat` ve `Tutar` hücreleri boşaltılır. Yapay zekâdan fiyat tahmini alınmaz.
- Eşleşen satırda mevcut tutar formülü korunur. Tutar hücresi formül içermiyorsa sayısal miktarla hesaplanır. Formüllü miktar için Excel’de hesaplanan bir tutar formülü yazılır.
- Birleşik hedef hücreler ve birim fiyat formülü içeren eşleşmiş satırlar incelemeye bırakılır. Çıktı, çalışma kitabının stilleri ve birleştirme yapısı üzerinde çalışır. Excel çizim nesneleri içeren şablonları ayrıca doğrulayın.

## Doğrulama ve lisans

`python -m unittest test_motoru` sentetik verilerle veri şemasını, tam eşleşmeyi, anomali davranışını ve çalışma kitabı yapısını doğrular. `sample_data/` altındaki dosyalar kurgusal örneklerdir.

Proje kaynak kodu [MIT lisansı](LICENSE) kapsamındadır. Bağımlılıklar kendi lisanslarına tabidir.
