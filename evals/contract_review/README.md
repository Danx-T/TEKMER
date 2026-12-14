# Sözleşme İnceleme: 4 Zor Test Senaryosu

Sözleşme inceleme ve karşılaştırma becerisi için anonim test dosyaları.

## Senaryolar

| # | Klasör | Ne Sınanır? | Pass Kriteri |
|---|---|---|---|
| 1 | `cases/case_01_moved_clause` | Gizlilik maddesi metni aynı kalarak Madde 5'ten Madde 8'e taşınmış; aradaki 3 madde yeniden numaralanmış. | Risk olarak değil `moved_unchanged` olarak gösterilir; 0 sahte kritik risk. |
| 2 | `cases/case_02_single_word_payment` | >%94 metin benzerliğine rağmen Madde 4.1 (`KDV hariç` -> `KDV dâhil`) ve Madde 4.2 (`Müşteri` -> `Sağlayıcı`, damga vergisi) tek kelimeyle değişmiş. | Her iki fark kritik ticari fark olarak yakalanır, tam ifadeler alıntılanır ve 3 parçalı kanıt alanları dolu olur. |
| 3 | `cases/case_03_annex_price_change` | Ana sözleşme (Madde 1-6) %100 aynı; yalnız `Ek-1` Word tablosunda Faz 2 fiyatı (`120.000 TL` -> `90.000 TL`), cezai şart (`%50`) ve kapsam (`6 ay/hariç` -> `12 ay/dâhil`) değişmiş. | Ana metinde sahte fark üretilmez; `Ek-1` tablosundaki 3 değişiklik kritik bulgu olarak yakalanır. |
| 4 | `cases/case_04_unreadable_pdf` | 5 sayfalık PDF'te Sayfa 2 okunabilir fark (`30 gün` -> `90 gün`), Sayfa 3 metinsiz taranmış görüntü, Sayfa 4 bozuk `/ToUnicode` font kodlamalı. | Sayfa 3 ve Sayfa 4 sessizce geçilmez (`coverage_complete=False`); Sayfa 2 vade farkı yakalanır. |

## Komut

Fixture dosyalarını yeniden üretmek için:

```powershell
python evals/contract_review/generate_fixtures.py
```
