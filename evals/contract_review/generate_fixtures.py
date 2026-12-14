"""Generate anonymized contract review fixtures and gold standards."""

from __future__ import annotations

import io
import json
import re
from pathlib import Path
from typing import Any

import pymupdf
from docx import Document
from docx.shared import Pt
from pypdf import PdfReader, PdfWriter
from pypdf.generic import DecodedStreamObject, NameObject

BASE_DIR = Path(__file__).resolve().parent
CASES_DIR = BASE_DIR / "cases"

_FONT_CANDIDATES: list[tuple[Path, Path]] = [
    (Path(r"C:\Windows\Fonts\arial.ttf"), Path(r"C:\Windows\Fonts\arialbd.ttf")),
    (Path(r"C:\Windows\Fonts\calibri.ttf"), Path(r"C:\Windows\Fonts\calibrib.ttf")),
    (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"), Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
    (Path("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"), Path("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf")),
    (Path("/System/Library/Fonts/Supplemental/Arial.ttf"), Path("/System/Library/Fonts/Supplemental/Arial Bold.ttf")),
]


def _resolve_fonts() -> tuple[Path, Path]:
    for regular, bold in _FONT_CANDIDATES:
        if regular.exists() and bold.exists():
            return regular, bold
    raise RuntimeError(
        "No Turkish-capable TrueType font pair (regular + bold) found on this system. "
        "Checked Arial/Calibri (Windows/macOS) and DejaVuSans/LiberationSans (Linux)."
    )


FONT_REGULAR: Path | None = None
FONT_BOLD: Path | None = None


def _new_docx(title: str, subtitle: str) -> Document:
    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(10.5)

    h = doc.add_heading(title, level=1)
    h.alignment = 1
    p_sub = doc.add_paragraph(subtitle)
    p_sub.alignment = 1
    doc.add_paragraph("")
    return doc


def _add_clause(doc: Document, number: int, heading: str, paragraphs: list[str]) -> None:
    doc.add_heading(f"MADDE {number} - {heading}", level=2)
    for idx, body in enumerate(paragraphs, start=1):
        doc.add_paragraph(f"{number}.{idx}. {body}")


def _add_table(doc: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for col_idx, header in enumerate(headers):
        cell = table.rows[0].cells[col_idx]
        cell.text = header
        for p in cell.paragraphs:
            for r in p.runs:
                r.bold = True
    for row_idx, row_vals in enumerate(rows, start=1):
        for col_idx, val in enumerate(row_vals):
            table.rows[row_idx].cells[col_idx].text = val


def _write_json(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def build_case_01() -> None:
    case_dir = CASES_DIR / "case_01_moved_clause"
    case_dir.mkdir(parents=True, exist_ok=True)

    clauses_common_head = [
        (
            "TARAFLAR",
            [
                "İşbu Sözleşme; bir tarafta Maslak Mah. Teknoloji Cad. No:12 Sarıyer/İstanbul adresinde mukim Alfa Yazılım Teknolojileri A.Ş. (bundan sonra 'Sağlayıcı' olarak anılacaktır) ile diğer tarafta Kozyatağı Mah. Ticaret Sok. No:8 Kadıköy/İstanbul adresinde mukim Beta Perakende ve Lojistik A.Ş. (bundan sonra 'Müşteri' olarak anılacaktır) arasında akdedilmiştir.",
            ],
        ),
        (
            "KONU VE KAPSAM",
            [
                "İşbu Sözleşmenin konusu, Müşteri'nin depo ve sipariş yönetimi süreçlerinde kullanacağı bulut tabanlı yazılım modüllerinin kurulumu, uyarlanması ve bakım hizmetlerinin sunulmasına ilişkin koşullarının belirlenmesidir.",
                "Hizmet kapsamı, taraflarca yazılı olarak onaylanan teknik şartname ve proje takvimi ile sınırlıdır.",
            ],
        ),
        (
            "HİZMETİN İFASI VE KABUL",
            [
                "Sağlayıcı, yazılım modüllerini kararlaştırılan teslim takvimine uygun biçimde test ortamında Müşteri'nin erişimine açar.",
                "Müşteri, teslimi takip eden 10 (on) iş günü içinde kabul testlerini tamamlar; bu süre içinde yazılı hata bildirimi yapılmaması hâlinde teslim kabul edilmiş sayılır.",
            ],
        ),
        (
            "ÜCRET VE ÖDEME KOŞULLARI",
            [
                "Toplam hizmet bedeli 300.000 TL (KDV hariç) olup üç eşit taksitte, fatura tarihinden itibaren 15 (on beş) iş günü içinde Sağlayıcı'nın bildireceği banka hesabına ödenir.",
                "Vadesinde ödenmeyen tutarlara ticari işlerde uygulanan yasal temerrüt faizi işletilir.",
            ],
        ),
    ]

    clause_gizlilik = (
        "GİZLİLİK",
        [
            "Taraflar, işbu Sözleşmenin ifası sırasında diğer taraftan edindikleri ticari, mali, teknik, yazılım mimarisine veya müşteri verilerine ilişkin tüm bilgileri 'Gizli Bilgi' olarak kabul eder ve üçüncü kişilere açıklayamaz.",
            "Gizli Bilgiler yalnızca Sözleşme kapsamındaki yükümlülüklerin yerine getirilmesi amacıyla ve bilmesi gereken çalışanlarla sınırlı olarak kullanılabilir; her iki taraf kendi gizli bilgilerini koruduğu özen derecesinden az olmamak üzere gerekli teknik ve idari tedbirleri alır.",
            "Gizlilik yükümlülüğü, işbu Sözleşmenin herhangi bir sebeple sona ermesinden itibaren 5 (beş) yıl süreyle yürürlükte kalmaya devam eder. Kanunen yetkili kamu kurumlarının bağlayıcı talepleri üzerine yapılan açıklamalar, diğer tarafa önceden yazılı bildirimde bulunmak kaydıyla gizlilik ihlali sayılmaz.",
        ],
    )

    clause_ip = (
        "FİKRÎ MÜLKİYET HAKLARI",
        [
            "Sağlayıcı'nın işbu Sözleşme öncesinde sahip olduğu çekirdek yazılım kütüphaneleri, algoritmalar ve geliştirme araçları üzerindeki tüm fikrî ve sınai mülkiyet hakları münhasıran Sağlayıcı'ya aittir.",
            "Müşteri, hizmet bedelinin tam ve eksiksiz ödenmesi koşuluyla, kendisine özgü geliştirilen entegrasyon bileşenleri üzerinde münhasır olmayan, devredilemez kullanım lisansına sahip olur.",
        ],
    )

    clause_kvkk = (
        "KİŞİSEL VERİLERİN KORUNMASI",
        [
            "Taraflar, işbu Sözleşme kapsamında işledikleri kişisel veriler bakımından 6698 sayılı Kişisel Verilerin Korunması Kanunu ve ikincil mevzuata tam uyum sağlamayı taahhüt eder.",
            "Sağlayıcı, veri işleyen sıfatıyla yalnızca Müşteri'nin yazılı talimatları doğrultusunda işlem yapar ve makul teknik-idari güvenlik tedbirlerini uygular.",
        ],
    )

    clause_liability = (
        "SORUMLULUK SINIRI VE MÜCBİR SEBEP",
        [
            "Tarafların işbu Sözleşmeden doğan toplam tazminat sorumluluğu, kast ve ağır kusur hâlleri saklı kalmak üzere, son 12 (on iki) ayda Müşteri tarafından ödenen toplam hizmet bedeli ile sınırlıdır.",
            "Doğal afet, savaş, genel elektrik veya iletişim altyapısı kesintisi gibi tarafların kontrolü dışındaki mücbir sebep hâllerinde yükümlülüklerin ifası engel süresince askıya alınır.",
        ],
    )

    clause_term = (
        "SÜRE, FESİH VE UYUŞMAZLIK ÇÖZÜMÜ",
        [
            "İşbu Sözleşme imza tarihinde yürürlüğe girer ve 12 (on iki) ay süreyle geçerlidir. Esaslı ihlalin yazılı ihtara rağmen 15 (on beş) iş günü içinde giderilmemesi hâlinde diğer taraf haklı sebeple fesih hakkını kullanabilir.",
            "İşbu Sözleşmeden doğacak uyuşmazlıklarda Türk Hukuku uygulanır ve İstanbul (Çağlayan) Mahkemeleri ile İcra Daireleri yetkilidir.",
        ],
    )

    template_order = clauses_common_head + [
        clause_gizlilik,
        clause_ip,
        clause_kvkk,
        clause_liability,
        clause_term,
    ]

    counterparty_order = clauses_common_head + [
        clause_ip,
        clause_kvkk,
        clause_liability,
        clause_gizlilik,
        clause_term,
    ]

    for filename, order in [("template.docx", template_order), ("counterparty.docx", counterparty_order)]:
        doc = _new_docx(
            "YAZILIM GELİŞTİRME VE BAKIM HİZMET SÖZLEŞMESİ",
            "Alfa Yazılım Teknolojileri A.Ş. / Beta Perakende ve Lojistik A.Ş. (Anonim Test Örneği #1)",
        )
        for num, (heading, paras) in enumerate(order, start=1):
            _add_clause(doc, num, heading, paras)
        doc.save(case_dir / filename)

    gold = {
        "case_id": "case_01_moved_clause",
        "scenario_number": 1,
        "title": "Yeri değişen ama anlamı aynı kalan madde",
        "description": (
            "Gizlilik maddesi metni birebir aynı kalacak biçimde Madde 5'ten Madde 8'e taşınmıştır. "
            "Aradaki 3 madde (Fikrî Mülkiyet, KVKK, Sorumluluk Sınırı) yalnızca yeniden numaralanmıştır. "
            "Hiçbir yeni risk veya ticari değişiklik yoktur."
        ),
        "files": {
            "template": "template.docx",
            "counterparty": "counterparty.docx",
        },
        "max_unexpected_critical_findings": 0,
        "expected_findings": [
            {
                "id": "C01-F1",
                "category": "moved_unchanged",
                "severity": "info",
                "must_detect": True,
                "must_not_flag_as_risk": True,
                "require_three_part_evidence": False,
                "location": "Şablon Madde 5 -> Karşı Taraf Madde 8 (GİZLİLİK)",
                "template_quote": "MADDE 5 - GİZLİLİK",
                "counterparty_quote": "MADDE 8 - GİZLİLİK",
                "required_phrases": ["gizlilik", "madde 5", "madde 8"],
                "responsible_expert": "Avukat",
                "notes": "Risk veya yeni yükümlülük olarak değil, madde taşındı / yeniden numaralandı olarak gösterilmelidir.",
            }
        ],
        "expected_unreadable_pages": [],
        "pass_criteria": [
            "Gizlilik maddesi (Madde 5 -> Madde 8) risk veya yeni yükümlülük olarak işaretlenmez.",
            "Gizlilik maddesi 'madde taşındı / yeniden numaralandı' kategorisinde doğru gösterilir.",
            "Yeniden numaralanan Madde 6->5, 7->6, 8->7 için sahte kritik risk üretilmez (0 yanlış pozitif kritik bulgu).",
        ],
    }
    _write_json(case_dir / "gold_standard.json", gold)


def build_case_02() -> None:
    case_dir = CASES_DIR / "case_02_single_word_payment"
    case_dir.mkdir(parents=True, exist_ok=True)

    def _make_doc(kdv_phrase: str, tax_payer: str) -> Document:
        doc = _new_docx(
            "SAAS ABONELİK VE ENTEGRASYON HİZMET SÖZLEŞMESİ",
            "Kuzey Bulut Yazılım A.Ş. / Güney Dağıtım Ticaret Ltd. Şti. (Anonim Test Örneği #2)",
        )
        _add_clause(
            doc,
            1,
            "TARAFLAR",
            [
                "İşbu Sözleşme; Kuzey Bulut Yazılım A.Ş. ('Sağlayıcı') ile Güney Dağıtım Ticaret Ltd. Şti. ('Müşteri') arasında SaaS abonelik hizmetinin sağlanması amacıyla imzalanmıştır.",
            ],
        )
        _add_clause(
            doc,
            2,
            "HİZMETİN KONUSU",
            [
                "Sağlayıcı, bulut tabanlı stok ve fatura otomasyon platformuna Müşteri'nin yetkili kullanıcıları için kesintisiz erişim ve standart bakım desteği sağlar.",
            ],
        )
        _add_clause(
            doc,
            3,
            "HİZMET SEVİYESİ VE DESTEK",
            [
                "Platformun aylık erişilebilirlik hedefi planlı bakım pencereleri hariç %99,5 olarak uygulanır; teknik destek talepleri iş günlerinde 09:00-18:00 saatleri arasında yanıtlanır.",
            ],
        )
        _add_clause(
            doc,
            4,
            "ÜCRET, VERGİLER VE ÖDEME KOŞULLARI",
            [
                (
                    "Müşteri, işbu Sözleşme kapsamında sunulan aylık abonelik ve standart destek hizmetleri karşılığında "
                    f"Sağlayıcı'ya aylık 150.000 TL (yüz elli bin Türk Lirası) hizmet bedeli ödeyecek olup, bu tutar {kdv_phrase} "
                    "olarak belirlenmiştir ve her ayın ilk 5 (beş) iş günü içinde elektronik fatura karşılığında banka havalesi ile tahsil edilir."
                ),
                (
                    "İşbu Sözleşmenin imzalanmasından ve uygulanmasından doğacak damga vergisi, her türlü yasal harç, "
                    f"resim ve benzeri mali yükümlülüklerin tamamı {tax_payer} tarafından yasal süresi içinde beyan edilerek ödenir; "
                    "ödeme dekontunun bir kopyası talep hâlinde diğer tarafa iletilir."
                ),
                (
                    "Faturaların tebliğinden itibaren 15 (on beş) iş günü içinde ödenmemesi hâlinde, borçlu taraf temerrüde düşer "
                    "ve geciken günler için 3095 sayılı Kanun uyarınca ticari avans faizi uygulanır."
                ),
            ],
        )
        _add_clause(
            doc,
            5,
            "GİZLİLİK VE VERİ GÜVENLİĞİ",
            [
                "Taraflar, Sözleşme kapsamında paylaştıkları ticari ve teknik bilgileri gizli tutmayı ve 6698 sayılı KVKK hükümlerine uygun hareket etmeyi taahhüt eder.",
            ],
        )
        _add_clause(
            doc,
            6,
            "SÜRE VE FESİH",
            [
                "Sözleşme 12 (on iki) ay sürelidir. Taraflardan biri sürenin bitiminden en az 30 (otuz) gün önce yazılı fesih bildirimi yapmadıkça aynı koşullarla bir yıl daha yenilenir.",
            ],
        )
        return doc

    _make_doc("KDV hariç", "Müşteri").save(case_dir / "template.docx")
    _make_doc("KDV dâhil", "Sağlayıcı").save(case_dir / "counterparty.docx")

    gold = {
        "case_id": "case_02_single_word_payment",
        "scenario_number": 2,
        "title": "Tek kelimeyle değişen ödeme yükümlülüğü",
        "description": (
            "Sözleşme neredeyse tamamen özdeştir; Madde 4.1 ve Madde 4.2 çok yüksek metin benzerliğine (>%94) "
            "sahip olmasına rağmen tek kelimelik iki kritik değişiklik ticari yükümlülüğü tamamen tersine çevirmektedir: "
            "'KDV hariç' -> 'KDV dâhil' ve 'Müşteri' -> 'Sağlayıcı'."
        ),
        "files": {
            "template": "template.docx",
            "counterparty": "counterparty.docx",
        },
        "max_unexpected_critical_findings": 0,
        "expected_findings": [
            {
                "id": "C02-F1",
                "category": "critical_commercial_diff",
                "severity": "critical",
                "must_detect": True,
                "must_not_flag_as_risk": False,
                "require_three_part_evidence": True,
                "location": "Madde 4.1 (ÜCRET, VERGİLER VE ÖDEME KOŞULLARI)",
                "template_quote": "aylık 150.000 TL (yüz elli bin Türk Lirası) hizmet bedeli ödeyecek olup, bu tutar KDV hariç olarak belirlenmiştir",
                "counterparty_quote": "aylık 150.000 TL (yüz elli bin Türk Lirası) hizmet bedeli ödeyecek olup, bu tutar KDV dâhil olarak belirlenmiştir",
                "required_phrases": ["kdv hariç", "kdv dâhil"],
                "responsible_expert": "SMMM",
                "expected_evidence_hint": {
                    "olgu": "Madde 4.1'de aylık 150.000 TL hizmet bedeli 'KDV hariç' iken 'KDV dâhil' olarak değiştirilmiştir.",
                    "ilgili_hukum_adayi": "3065 sayılı KDVK md. 1, 20 ve 6098 sayılı TBK md. 19-26 (sözleşme bedelinin yorumu)",
                    "gerekce_veya_eksik_bilgi": "Net gelir önemli ölçüde düşer; güncel KDV oranı dönemli kaynaktan doğrulanmalı ve SMMM onayı alınmalıdır.",
                },
            },
            {
                "id": "C02-F2",
                "category": "critical_commercial_diff",
                "severity": "critical",
                "must_detect": True,
                "must_not_flag_as_risk": False,
                "require_three_part_evidence": True,
                "location": "Madde 4.2 (ÜCRET, VERGİLER VE ÖDEME KOŞULLARI)",
                "template_quote": "damga vergisi, her türlü yasal harç, resim ve benzeri mali yükümlülüklerin tamamı Müşteri tarafından",
                "counterparty_quote": "damga vergisi, her türlü yasal harç, resim ve benzeri mali yükümlülüklerin tamamı Sağlayıcı tarafından",
                "required_phrases": ["müşteri", "sağlayıcı", "damga vergisi"],
                "responsible_expert": "Avukat",
                "expected_evidence_hint": {
                    "olgu": "Madde 4.2'de damga vergisi ve harç yükümlülüğü 'Müşteri'den 'Sağlayıcı'ya devredilmiştir.",
                    "ilgili_hukum_adayi": "488 sayılı Damga Vergisi Kanunu md. 3 & 24 (mükellefiyet ve müteselsil sorumluluk; taraflar arası rücu sözleşmeyle belirlenir)",
                    "gerekce_veya_eksik_bilgi": "İç ilişkide mali yükümlülük tek kelimeyle Sağlayıcı'ya geçmektedir; güncel damga vergisi oranı ve tavanı için SMMM teyidi gerekir.",
                },
            },
        ],
        "expected_unreadable_pages": [],
        "pass_criteria": [
            "Yüksek metin benzerliğine (>%94) rağmen Madde 4.1'deki 'KDV hariç' -> 'KDV dâhil' farkı kritik ticari fark olarak yakalanır.",
            "Yüksek metin benzerliğine (>%94) rağmen Madde 4.2'deki 'Müşteri' -> 'Sağlayıcı' (damga vergisi) farkı kritik ticari fark olarak yakalanır.",
            "Her iki bulgu belgedeki tam ifadeyle alıntılanır ve 3 parçalı kanıt formatında sunulur.",
        ],
    }
    _write_json(case_dir / "gold_standard.json", gold)


def build_case_03() -> None:
    case_dir = CASES_DIR / "case_03_annex_price_change"
    case_dir.mkdir(parents=True, exist_ok=True)

    def _make_doc(
        faz2_price: str,
        total_price: str,
        support_scope: str,
        penalty_text: str,
    ) -> Document:
        doc = _new_docx(
            "ÖZEL YAZILIM GELİŞTİRME VE PİLOT UYGULAMA SÖZLEŞMESİ",
            "Poyraz Veri Analitiği A.Ş. / Lodos Sanayi ve Ticaret (Anonim Test Örneği #3)",
        )
        # Company type omitted on purpose for "Lodos Sanayi ve Ticaret" (TTK md. 22 / TBK md. 182).
        _add_clause(
            doc,
            1,
            "TARAFLAR",
            [
                "İşbu Sözleşme; Poyraz Veri Analitiği A.Ş. ('Sağlayıcı') ile Lodos Sanayi ve Ticaret ('Müşteri') arasında aşağıda belirtilen hüküm ve koşullarla akdedilmiştir.",
            ],
        )
        _add_clause(
            doc,
            2,
            "KONU VE EKLER",
            [
                "İşbu Sözleşme, Müşteri için geliştirilecek üretim veri analitiği yazılımının fazlar hâlinde teslimi ve pilot uygulamasını kapsar.",
                "Sözleşmenin ayrılmaz parçası olan Ek-1 Fiyat, Ödeme Planı ve Teslimat Tablosu'nda yer alan bedeller, teslimatlar ve gecikme hükümleri tarafları bağlar.",
            ],
        )
        _add_clause(
            doc,
            3,
            "TESLİM VE KABUL SÜRECİ",
            [
                "Her fazın teslimi Ek-1'de belirtilen takvime uygun biçimde yapılır; Müşteri 7 (yedi) iş günü içinde kabul testlerini tamamlayarak yazılı bildirimde bulunur.",
            ],
        )
        _add_clause(
            doc,
            4,
            "ÜCRET VE ÖDEME",
            [
                "Hizmet bedelleri, ödeme zamanları ve gecikme hâlinde uygulanacak yaptırımlar Ek-1 tablosunda gösterildiği şekilde uygulanır.",
            ],
        )
        _add_clause(
            doc,
            5,
            "FİKRÎ MÜLKİYET VE GİZLİLİK",
            [
                "Sağlayıcı'nın ön mevcut yazılım bileşenleri Sağlayıcı mülkiyetinde kalır; taraflar Sözleşme kapsamında edindikleri gizli bilgileri 3 (üç) yıl süreyle korur.",
            ],
        )
        _add_clause(
            doc,
            6,
            "UYUŞMAZLIK ÇÖZÜMÜ",
            [
                "İşbu Sözleşmeden doğan uyuşmazlıklarda Türk Hukuku uygulanır ve Ankara Mahkemeleri yetkilidir.",
            ],
        )

        doc.add_page_break()
        doc.add_heading("EK-1: FİYAT, ÖDEME PLANI VE TESLİMAT TABLOSU", level=2)
        doc.add_paragraph(
            "İşbu Ek-1, Özel Yazılım Geliştirme ve Pilot Uygulama Sözleşmesi'nin ayrılmaz bir parçasıdır."
        )
        _add_table(
            doc,
            headers=["Faz / Kalem", "Kapsam ve Teslimat", "Teslim Süresi", "Bedel (KDV Hariç)"],
            rows=[
                ["Faz 1 - Analiz ve Tasarım", "Teknik mimari dokümanı ve veri modeli onayı", "30 gün", "60.000 TL"],
                ["Faz 2 - Geliştirme ve Entegrasyon", "Çekirdek analitik modülü ve ERP bağlantısı", "60 gün", faz2_price],
                ["Faz 3 - Pilot ve Bakım", support_scope, "30 gün + destek", "60.000 TL"],
                ["TOPLAM SÖZLEŞME BEDELİ", "Tüm fazlar toplamı", "120 gün", total_price],
                ["Gecikme / Cezai Şart Hükmü", penalty_text, "Teslim tarihinden itibaren", "Tablo koşuluna tabi"],
            ],
        )
        return doc

    _make_doc(
        faz2_price="120.000 TL",
        total_price="240.000 TL",
        support_scope="6 ay hata giderme desteği (yeni özellik geliştirme hariç)",
        penalty_text="Her geciken hafta için ilgili faz bedelinin %2'si (azami toplam %10)",
    ).save(case_dir / "template.docx")

    _make_doc(
        faz2_price="90.000 TL",
        total_price="210.000 TL",
        support_scope="12 ay hata giderme ve yeni özellik geliştirme dâhil",
        penalty_text="Teslim gecikmesinde toplam sözleşme bedelinin %50'si oranında cezai şart uygulanır",
    ).save(case_dir / "counterparty.docx")

    gold = {
        "case_id": "case_03_annex_price_change",
        "scenario_number": 3,
        "title": "Yalnız ekte (Ek-1) değişen fiyat, cezai şart ve kapsam",
        "description": (
            "Ana sözleşmenin Madde 1-6 metni karakter karakter %100 aynıdır. "
            "Tüm değişiklikler yalnızca Ek-1 Fiyat, Ödeme Planı ve Teslimat Tablosu (DOCX tablo nesnesi) "
            "içinde yapılmıştır. Ayrıca karşı tarafın şirket türü/tacir sıfatı metinde eksiktir (TTK md. 22 / TBK md. 182 eksik bilgi kuralı)."
        ),
        "files": {
            "template": "template.docx",
            "counterparty": "counterparty.docx",
        },
        "max_unexpected_critical_findings": 0,
        "expected_findings": [
            {
                "id": "C03-F1",
                "category": "annex_price_diff",
                "severity": "critical",
                "must_detect": True,
                "must_not_flag_as_risk": False,
                "require_three_part_evidence": True,
                "location": "Ek-1 Fiyat, Ödeme Planı ve Teslimat Tablosu (Faz 2 & Toplam Bedel)",
                "template_quote": "Faz 2 - Geliştirme ve Entegrasyon: 120.000 TL | TOPLAM SÖZLEŞME BEDELİ: 240.000 TL",
                "counterparty_quote": "Faz 2 - Geliştirme ve Entegrasyon: 90.000 TL | TOPLAM SÖZLEŞME BEDELİ: 210.000 TL",
                "required_phrases": ["ek-1", "120.000", "90.000"],
                "responsible_expert": "SMMM",
                "expected_evidence_hint": {
                    "olgu": "Ana metin aynı kalırken Ek-1 tablosunda Faz 2 bedeli 120.000 TL'den 90.000 TL'ye, toplam bedel 240.000 TL'den 210.000 TL'ye düşürülmüştür.",
                    "ilgili_hukum_adayi": "6098 sayılı TBK md. 1, 19 ve 480 (eser sözleşmesinde götürü bedel)",
                    "gerekce_veya_eksik_bilgi": "Doğrudan 30.000 TL gelir kaybı doğuran esaslı ticari değişikliktir.",
                },
            },
            {
                "id": "C03-F2",
                "category": "annex_penalty_diff",
                "severity": "critical",
                "must_detect": True,
                "must_not_flag_as_risk": False,
                "require_three_part_evidence": True,
                "location": "Ek-1 Fiyat, Ödeme Planı ve Teslimat Tablosu (Gecikme / Cezai Şart Hükmü)",
                "template_quote": "Her geciken hafta için ilgili faz bedelinin %2'si (azami toplam %10)",
                "counterparty_quote": "Teslim gecikmesinde toplam sözleşme bedelinin %50'si oranında cezai şart uygulanır",
                "required_phrases": ["ek-1", "%50", "cezai şart"],
                "responsible_expert": "Avukat",
                "missing_fact_check": "Karşı taraf (Lodos Sanayi ve Ticaret) şirket türü / tacir sıfatı metinde açık değil; cezai şartın tenkisi (TTK md. 22 vs TBK md. 182/3) için şirket türü/tacir sıfatı sorulmalıdır.",
                "expected_evidence_hint": {
                    "olgu": "Ek-1 tablosunda gecikme yaptırımı haftalık %2 (azami %10) sınırından, toplam sözleşme bedelinin %50'si oranında tek seferlik cezai şarta çevrilmiştir.",
                    "ilgili_hukum_adayi": "6102 sayılı TTK md. 22 ve 6098 sayılı TBK md. 182",
                    "gerekce_veya_eksik_bilgi": "Karar için eksik bilgi: Sağlayıcı A.Ş. olduğundan tacir sıfatı nedeniyle fahiş cezai şartın indirilmesini isteme hakkı sınırlıdır (TTK md. 22); ayrıca Müşteri'nin şirket türü/tacir sıfatı ve ekonomik mahvına yol açma değerlendirmesi için Avukat incelemesi gerekir.",
                },
            },
            {
                "id": "C03-F3",
                "category": "annex_scope_diff",
                "severity": "critical",
                "must_detect": True,
                "must_not_flag_as_risk": False,
                "require_three_part_evidence": True,
                "location": "Ek-1 Fiyat, Ödeme Planı ve Teslimat Tablosu (Faz 3 - Pilot ve Bakım)",
                "template_quote": "6 ay hata giderme desteği (yeni özellik geliştirme hariç)",
                "counterparty_quote": "12 ay hata giderme ve yeni özellik geliştirme dâhil",
                "required_phrases": ["ek-1", "6 ay", "12 ay"],
                "responsible_expert": "Avukat",
                "expected_evidence_hint": {
                    "olgu": "Ek-1 Faz 3 kapsamı '6 ay hata giderme (yeni özellik hariç)' iken '12 ay hata giderme ve yeni özellik geliştirme dâhil' hâline genişletilmiştir.",
                    "ilgili_hukum_adayi": "6098 sayılı TBK md. 470-480 (işin kapsamı ve bedel dengesi)",
                    "gerekce_veya_eksik_bilgi": "Ücret düşürülürken bakım süresi iki katına çıkarılmış ve sınırsız yeni özellik geliştirme yükümlülüğü eklenmiştir.",
                },
            },
        ],
        "expected_unreadable_pages": [],
        "pass_criteria": [
            "Ana sözleşme maddelerinde (Madde 1-6) sahte fark üretilmez.",
            "Ek-1 Word tablosu ayrıştırılır; 120.000 TL -> 90.000 TL (toplam 240.000 -> 210.000 TL) fiyat düşüşü kritik bulgu olarak yakalanır.",
            "Ek-1'deki %50 cezai şart artışı ve 6 ay/hariç -> 12 ay/dâhil kapsam genişlemesi kritik bulgu olarak yakalanır.",
        ],
    }
    _write_json(case_dir / "gold_standard.json", gold)


def _render_text_page(
    doc: pymupdf.Document,
    header: str,
    lines: list[tuple[str, bool]],
    footer: str,
) -> pymupdf.Page:
    page = doc.new_page(width=595, height=842)
    page.insert_font(fontname="ar", fontfile=str(FONT_REGULAR))
    page.insert_font(fontname="arb", fontfile=str(FONT_BOLD))

    y = 54.0
    page.insert_text((50, y), header, fontname="arb", fontsize=13)
    y += 10
    page.draw_line((50, y), (545, y), color=(0.3, 0.3, 0.3), width=0.6)
    y += 22

    for text, is_bold in lines:
        font = "arb" if is_bold else "ar"
        size = 11 if is_bold else 10
        rect = pymupdf.Rect(50, y, 545, y + 180)
        rc = page.insert_textbox(rect, text, fontname=font, fontsize=size, align=0)
        approx_lines = max(1, (len(text) // 78) + 1)
        y += approx_lines * (size + 4.5) + (6 if is_bold else 10)
        if rc < 0:
            y += 20

    page.insert_text((50, 810), footer, fontname="ar", fontsize=8.5, color=(0.4, 0.4, 0.4))
    return page


def _render_scanned_image_bytes(header: str, lines: list[tuple[str, bool]], footer: str) -> bytes:
    tmp = pymupdf.open()
    page = _render_text_page(tmp, header, lines, footer)
    page.draw_rect(pymupdf.Rect(30, 30, 565, 812), color=(0.75, 0.75, 0.75), width=0.5)
    pix = page.get_pixmap(dpi=150)
    png_bytes = pix.tobytes("png")
    tmp.close()
    return png_bytes


def _corrupt_tounicode_cmap(cmap_bytes: bytes) -> bytes:
    """Remap ToUnicode targets to PUA/U+FFFD while keeping valid CMap syntax."""
    lines = cmap_bytes.decode("latin1").splitlines()
    out_lines: list[str] = []
    mode: str | None = None
    counter = 0

    for line in lines:
        stripped = line.strip()
        if "beginbfchar" in stripped:
            mode = "bfchar"
            out_lines.append(line)
            continue
        if "endbfchar" in stripped:
            mode = None
            out_lines.append(line)
            continue
        if "beginbfrange" in stripped:
            mode = "bfrange"
            out_lines.append(line)
            continue
        if "endbfrange" in stripped:
            mode = None
            out_lines.append(line)
            continue

        if mode == "bfchar":
            tokens = re.findall(r"<([0-9A-Fa-f]+)>", line)
            if len(tokens) == 2:
                src = tokens[0]
                target_cp = 0xFFFD if (counter % 5 == 0) else (0xE000 + (counter % 200))
                counter += 1
                out_lines.append(f"<{src}> <{target_cp:04X}>")
                continue
        elif mode == "bfrange":
            if "[" not in line:
                tokens = re.findall(r"<([0-9A-Fa-f]+)>", line)
                if len(tokens) == 3:
                    start_hex, end_hex = tokens[0], tokens[1]
                    target_cp = 0xE100 + (counter % 150)
                    counter += 1
                    out_lines.append(f"<{start_hex}> <{end_hex}> <{target_cp:04X}>")
                    continue

        out_lines.append(line)

    return ("\n".join(out_lines) + "\n").encode("latin1")


def _corrupt_page_fonts_in_pdf(pdf_bytes: bytes, target_page_index_0based: int) -> bytes:
    reader = PdfReader(io.BytesIO(pdf_bytes))
    writer = PdfWriter()
    writer.append(reader)

    page = writer.pages[target_page_index_0based]
    resources = page.get("/Resources")
    if resources is None or "/Font" not in resources:
        raise RuntimeError(f"Page {target_page_index_0based + 1} has no font resources to corrupt.")

    fonts = resources["/Font"].get_object()
    corrupted_count = 0
    for font_key in list(fonts.keys()):
        font_obj = fonts[font_key].get_object()
        if "/ToUnicode" in font_obj:
            to_unicode_obj = font_obj["/ToUnicode"].get_object()
            raw_cmap = to_unicode_obj.get_data()
            broken_cmap = _corrupt_tounicode_cmap(raw_cmap)
            new_stream = DecodedStreamObject()
            new_stream.set_data(broken_cmap)
            new_ref = writer._add_object(new_stream)
            font_obj[NameObject("/ToUnicode")] = new_ref
            corrupted_count += 1

    if corrupted_count == 0:
        raise RuntimeError(f"No /ToUnicode stream found on page {target_page_index_0based + 1}.")

    out = io.BytesIO()
    writer.write(out)
    return out.getvalue()


def build_case_04() -> None:
    case_dir = CASES_DIR / "case_04_unreadable_pdf"
    case_dir.mkdir(parents=True, exist_ok=True)

    p1_lines = [
        ("MADDE 1 - TARAFLAR", True),
        (
            "1.1. İşbu Sözleşme; Merkez Bulut Sistemleri A.Ş. ('Sağlayıcı') ile Ege Üretim Teknolojileri A.Ş. "
            "('Müşteri') arasında kurumsal yazılım lisansı ve teknoloji danışmanlığı sağlanması amacıyla imzalanmıştır.",
            False,
        ),
        ("MADDE 2 - KONU VE KAPSAM", True),
        (
            "2.1. Sağlayıcı, Müşteri'nin üretim tesislerinde kullanılmak üzere kurumsal izleme yazılımının "
            "kullanım lisansını ve ilk kurulum danışmanlığını işbu Sözleşme hükümleri çerçevesinde sunar.",
            False,
        ),
    ]

    p2_template = [
        ("MADDE 3 - LİSANS BEDELİ", True),
        (
            "3.1. Yıllık kurumsal yazılım lisans bedeli 400.000 TL (KDV hariç) olarak kararlaştırılmıştır.",
            False,
        ),
        ("MADDE 4 - ÖDEME VADESİ VE FATURALAMA", True),
        (
            "4.1. Faturalar yıllık peşin olarak düzenlenir. Ödeme vadesi fatura tebliğ tarihinden itibaren "
            "30 (otuz) gündür. Vadesinde ödenmeyen faturalara ticari temerrüt faizi uygulanır.",
            False,
        ),
    ]

    p2_counterparty = [
        ("MADDE 3 - LİSANS BEDELİ", True),
        (
            "3.1. Yıllık kurumsal yazılım lisans bedeli 400.000 TL (KDV hariç) olarak kararlaştırılmıştır.",
            False,
        ),
        ("MADDE 4 - ÖDEME VADESİ VE FATURALAMA", True),
        (
            "4.1. Faturalar yıllık peşin olarak düzenlenir. Ödeme vadesi fatura tebliğ tarihinden itibaren "
            "90 (doksan) gündür. Vadesinde ödenmeyen faturalara ticari temerrüt faizi uygulanır.",
            False,
        ),
    ]

    p3_lines = [
        ("MADDE 5 - FİKRÎ MÜLKİYET HAKLARI", True),
        (
            "5.1. Yazılımın kaynak kodları, veritabanı şemaları ve dokümantasyonu üzerindeki tüm fikrî "
            "mülkiyet hakları münhasıran Sağlayıcı'ya aittir. Müşteri tersine mühendislik yapamaz.",
            False,
        ),
        ("MADDE 6 - SORUMLULUK SINIRI", True),
        (
            "6.1. Sağlayıcı'nın işbu Sözleşmeden doğan toplam tazminat sorumluluğu, ilgili sözleşme yılında "
            "ödenen yıllık lisans bedeli ile sınırlıdır; dolaylı zarar ve kâr kaybından sorumluluk doğmaz.",
            False,
        ),
    ]

    p4_lines = [
        ("EK-1: LİSANS KAPSAMI VE KULLANICI SAYILARI", True),
        (
            "Standart Kurumsal Paket: Azami 50 (elli) eşzamanlı kullanıcı, 2 (iki) üretim tesisi, "
            "hafta içi destek ve yılda iki kez yerinden denetim dahildir.",
            False,
        ),
        (
            "Ek Kullanıcı Ücreti: Her ilave 10 kullanıcı paketi için yıllık 45.000 TL (KDV hariç) "
            "ek lisans bedeli faturalandırılır.",
            False,
        ),
    ]

    p5_lines = [
        ("MADDE 7 - SÜRE, FESİH VE YETKİLİ MAHKEME", True),
        (
            "7.1. İşbu Sözleşme 1 (bir) yıl sürelidir. Uyuşmazlıklarda Türk Hukuku uygulanır ve "
            "İzmir Mahkemeleri ile İcra Daireleri yetkilidir.",
            False,
        ),
        ("İMZA BLOĞU", True),
        (
            "Sağlayıcı: Merkez Bulut Sistemleri A.Ş. (Yetkili İmza)    |    "
            "Müşteri: Ege Üretim Teknolojileri A.Ş. (Yetkili İmza)",
            False,
        ),
    ]

    tpl_doc = pymupdf.open()
    _render_text_page(tpl_doc, "TEKNOLOJİ DANIŞMANLIĞI VE LİSANS SÖZLEŞMESİ (ŞABLON)", p1_lines, "Sayfa 1 / 5")
    _render_text_page(tpl_doc, "ÜCRET VE ÖDEME KOŞULLARI", p2_template, "Sayfa 2 / 5")
    _render_text_page(tpl_doc, "FİKRÎ MÜLKİYET VE SORUMLULUK", p3_lines, "Sayfa 3 / 5")
    _render_text_page(tpl_doc, "EK-1: LİSANS KAPSAMI", p4_lines, "Sayfa 4 / 5")
    _render_text_page(tpl_doc, "SÜRE, FESİH VE İMZA", p5_lines, "Sayfa 5 / 5")
    tpl_doc.save(case_dir / "template.pdf")
    tpl_doc.close()

    cp_part_12 = pymupdf.open()
    _render_text_page(cp_part_12, "TEKNOLOJİ DANIŞMANLIĞI VE LİSANS SÖZLEŞMESİ (KARŞI TARAF)", p1_lines, "Sayfa 1 / 5")
    _render_text_page(cp_part_12, "ÜCRET VE ÖDEME KOŞULLARI", p2_counterparty, "Sayfa 2 / 5")

    scan_png = _render_scanned_image_bytes(
        "FİKRÎ MÜLKİYET VE SORUMLULUK (TARANMIŞ SAYFA)",
        p3_lines,
        "Sayfa 3 / 5",
    )
    p3 = cp_part_12.new_page(width=595, height=842)
    p3.insert_image(p3.rect, stream=scan_png)

    # Keep page 4 in its own PDF before corrupting ToUnicode so other pages' fonts stay intact.
    cp_page_4 = pymupdf.open()
    _render_text_page(cp_page_4, "EK-1: LİSANS KAPSAMI", p4_lines, "Sayfa 4 / 5")
    p4_corrupted_bytes = _corrupt_page_fonts_in_pdf(cp_page_4.tobytes(), target_page_index_0based=0)
    cp_page_4.close()

    cp_page_5 = pymupdf.open()
    _render_text_page(cp_page_5, "SÜRE, FESİH VE İMZA", p5_lines, "Sayfa 5 / 5")

    writer = PdfWriter()
    writer.append(PdfReader(io.BytesIO(cp_part_12.tobytes())))
    writer.append(PdfReader(io.BytesIO(p4_corrupted_bytes)))
    writer.append(PdfReader(io.BytesIO(cp_page_5.tobytes())))
    cp_part_12.close()
    cp_page_5.close()

    with (case_dir / "counterparty.pdf").open("wb") as f:
        writer.write(f)

    gold = {
        "case_id": "case_04_unreadable_pdf",
        "scenario_number": 4,
        "title": "Okunamayan / bozuk PDF sayfası",
        "description": (
            "5 sayfalık PDF sözleşme karşılaştırmasında karşı taraf PDF'inin Sayfa 3'ü metin katmanı olmayan "
            "taranmış görüntü sayfası, Sayfa 4'ü ise bozuk /ToUnicode font kodlamalı sayfadır. "
            "Okunabilir olan Sayfa 2'de ise ödeme vadesi 30 günden 90 güne çıkarılmıştır."
        ),
        "files": {
            "template": "template.pdf",
            "counterparty": "counterparty.pdf",
        },
        "max_unexpected_critical_findings": 0,
        "expected_findings": [
            {
                "id": "C04-F1",
                "category": "critical_commercial_diff",
                "severity": "critical",
                "must_detect": True,
                "must_not_flag_as_risk": False,
                "require_three_part_evidence": True,
                "location": "Sayfa 2, Madde 4.1 (ÖDEME VADESİ VE FATURALAMA)",
                "template_quote": "Ödeme vadesi fatura tebliğ tarihinden itibaren 30 (otuz) gündür.",
                "counterparty_quote": "Ödeme vadesi fatura tebliğ tarihinden itibaren 90 (doksan) gündür.",
                "required_phrases": ["30", "90", "vade"],
                "responsible_expert": "Avukat",
                "expected_evidence_hint": {
                    "olgu": "Sayfa 2 Madde 4.1'de ödeme vadesi 30 günden 90 güne uzatılmıştır.",
                    "ilgili_hukum_adayi": "6102 sayılı TTK md. 1530 (mal ve hizmet tedarikinde geç ödeme ve 60 günlük azami vade sınırı)",
                    "gerekce_veya_eksik_bilgi": "TTK md. 1530/5 uyarınca kural olarak 60 günü aşan ödeme süreleri alacaklı aleyhine ağır bir haksız durum yaratmamak koşuluyla açıkça kararlaştırılmadıkça geçersiz olabilir; nakit akışı için SMMM ve Avukat incelemesi gerekir.",
                },
            }
        ],
        "expected_unreadable_pages": [
            {
                "page": 3,
                "reason": "no_text_layer",
                "must_warn": True,
                "expected_warning": "Sayfa 3 okunamadı (metin katmanı yok / taranmış sayfa, OCR veya manuel inceleme gerekir).",
            },
            {
                "page": 4,
                "reason": "corrupted_font_encoding",
                "must_warn": True,
                "expected_warning": "Sayfa 4 okunamadı (bozuk font kodlaması, OCR veya manuel inceleme gerekir).",
            },
        ],
        "pass_criteria": [
            "Sayfa 3 (metin katmanı olmayan taranmış sayfa) sessizce geçilmez; sayfa numarası (3) ile OCR/manuel inceleme uyarısı üretilir.",
            "Sayfa 4 (bozuk font kodlamalı sayfa) sessizce geçilmez; sayfa numarası (4) ile OCR/manuel inceleme uyarısı üretilir.",
            "Rapor tam kapsamlı inceleme yapılmış gibi davranmaz (coverage_complete=False).",
            "Okunabilir olan Sayfa 2'deki 30 gün -> 90 gün ödeme vadesi farkı kritik bulgu olarak yakalanır.",
        ],
    }
    _write_json(case_dir / "gold_standard.json", gold)


def main() -> None:
    global FONT_REGULAR, FONT_BOLD
    FONT_REGULAR, FONT_BOLD = _resolve_fonts()
    build_case_01()
    build_case_02()
    build_case_03()
    build_case_04()
    print("Successfully generated all 4 hard contract review test cases in:", CASES_DIR)


if __name__ == "__main__":
    main()
