from reportlab.platypus import PageBreak
import os
import io
import re
import glob
import unicodedata
from datetime import datetime
import numpy as np
import pandas as pd
import streamlit as st
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import fitz

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT, TA_JUSTIFY

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
KEY_FILE = "Akademik başarının üretkenliği - yeni.xlsx"
OUTPUT_DIR = os.path.join(BASE_DIR, "Olusturulan_Raporlar")
os.makedirs(OUTPUT_DIR, exist_ok=True)

# Patern Kurumsal Renk Paleti
C_DARK_GREEN = "#1B3B2B"
C_MID_GREEN  = "#2E5A44"
C_MUSTARD    = "#D4A017"
C_LIGHT_GOLD = "#FBF6E6"
C_DARK_GRAY  = "#33383B"
C_MID_GRAY   = "#6C757D"
C_LIGHT_GRAY = "#F4F5F6"
C_BORDER     = "#D8DEE2"
C_ALERT_BG   = "#FDF2F2"
C_ALERT_TXT  = "#8B2635"

def register_fonts():
    font_candidates = [
        ("/System/Library/Fonts/Supplemental/Arial.ttf", "/System/Library/Fonts/Supplemental/Arial Bold.ttf", "/System/Library/Fonts/Supplemental/Arial Italic.ttf"),
        ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf", "/Library/Fonts/Arial Italic.ttf"),
    ]
    for reg, bold, ital in font_candidates:
        if os.path.exists(reg) and os.path.exists(bold):
            pdfmetrics.registerFont(TTFont("PaternFont", reg))
            pdfmetrics.registerFont(TTFont("PaternFont-Bold", bold))
            pdfmetrics.registerFont(TTFont("PaternFont-Italic", ital if os.path.exists(ital) else reg))
            return "PaternFont", "PaternFont-Bold", "PaternFont-Italic"
    return "Helvetica", "Helvetica-Bold", "Helvetica-Oblique"

FONT_REG, FONT_BOLD, FONT_ITAL = register_fonts()

def normalize_tr(text):
    if pd.isna(text):
        return ""
    s = str(text).strip().replace("İ", "i").replace("I", "ı").lower().replace("yada", "ya da")
    s = re.sub(r"^\d+[\.\)\-\s]+", "", s)
    s = re.sub(r"[^a-zçğıöşü0-9\s]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def get_logo_png():
    logo_png = os.path.join(BASE_DIR, "_patern_logo_v2.png")
    if os.path.exists(logo_png):
        return logo_png
    all_files = os.listdir(BASE_DIR)
    pdf_files = [os.path.join(BASE_DIR, f) for f in all_files if "logo" in f.lower() and f.lower().endswith(".pdf")]
    if pdf_files:
        doc = fitz.open(pdf_files[0])
        page = doc[0]
        pix = page.get_pixmap(dpi=300, alpha=True)
        pix.save(logo_png)
        return logo_png
    img_files = [os.path.join(BASE_DIR, f) for f in all_files if "logo" in f.lower() and f.lower().endswith((".png", ".jpg", ".jpeg"))]
    return img_files[0] if img_files else None

def load_scale_key():
    xlsx_files = [os.path.join(BASE_DIR, f) for f in os.listdir(BASE_DIR) if f.lower().endswith(".xlsx")]
    df = pd.read_excel(xlsx_files[0])
    items = []
    for idx, row in df.iterrows():
        q_text = str(row.iloc[1]).strip() if pd.notna(row.iloc[1]) else ""
        if not q_text or q_text.lower() == "nan":
            continue
        raw_sub = str(row.iloc[2]).strip() if pd.notna(row.iloc[2]) else ""
        raw_dim = str(row.iloc[3]).strip() if pd.notna(row.iloc[3]) else ""
        
        d_low = normalize_tr(raw_dim)
        s_low = normalize_tr(raw_sub)
        if idx >= 100 or "denetim" in d_low or "rotter" in d_low or "denetim" in s_low or "rotter" in s_low:
            dim = "İç Denetim Odağı"
        elif "sorumluluk" in d_low:
            dim = "Sorumluluk"
        elif ("nevrotizm" in d_low or "duygusal stabilizasyon" in d_low) or "duygusal" in d_low or "stabil" in d_low:
            dim = "Duygusal Stabilizasyon"
        elif "açıklık" in d_low or "aciklik" in d_low or "esneklik" in d_low:
            dim = "Esneklik"
        else:
            dim = raw_dim

        weights = {
            "her zaman": int(row.iloc[4]),
            "çok sık": int(row.iloc[5]),
            "genellikle": int(row.iloc[6]),
            "bazen": int(row.iloc[7]),
            "ara sıra": int(row.iloc[8]),
            "nadiren": int(row.iloc[8]),
            "hiçbir zaman": int(row.iloc[9]),
        }
        items.append({
            "idx": idx + 1,
            "question": q_text,
            "norm": normalize_tr(q_text),
            "dim": dim,
            "sub": raw_sub,
            "weights": weights,
            "max_w": max(weights.values()),
            "min_w": min(weights.values()),
        })
    return items

FOUR_DIMS = ["Sorumluluk", "İç Denetim Odağı", "Duygusal Stabilizasyon", "Esneklik"]

DIM_KNOWLEDGE = {
    "Sorumluluk": {
        "science": "Beş Faktör Kişilik Kuramı'nda öz-disiplin, planlı hareket etme, dürtü kontrolü ve görev tamamlama kararlılığını ifade eder.",
        "impact": "Düzenli tekrar, ödev takibi ve uzun vadeli sınav hazırlığında istikrar sağlar; akademik başarının en güçlü kişilik yordayıcısıdır.",
        "low_action": "Günlük 45+10 dk Pomodoro blokları kurun; her akşam ertesi günün 3 somut ders hedefini yazıp tamamlananları işaretleyin.",
        "mid_action": "Haftalık deneme analiz tablosu tutarak yanlış yapılan konulara 48 saat içinde geri dönüş planı uygulayın.",
        "high_action": "Yüksek öz-disiplininizi zaman yönetimi ve deneme stratejisi optimizasyonuyla birleştirerek liderlik rolü üstlenin."
    },
    "İç Denetim Odağı": {
        "science": "Julian Rotter'ın Sosyal Öğrenme Kuramı'na dayanır; bireyin elde ettiği sonuçları şans veya dış etkenler yerine kendi çaba ve stratejisine bağlama düzeyidir.",
        "impact": "Zorlu sınav dönemlerinde öğrenilmiş çaresizliği önler; hata sonrası sorumluluk alarak çalışma yöntemini hızla revize etmeyi sağlar.",
        "low_action": "Her sınav sonrası sonuçları 'kontrol edebildiklerim' (süre, tekrar, kaynak) ve 'edemediklerim' olarak iki sütunda yazılı analiz edin.",
        "mid_action": "Net artışlarını doğrudan uyguladığınız çalışma teknikleriyle eşleştirerek öz-etkinlik algınızı pekiştirin.",
        "high_action": "Güçlü iç kontrol mekanizmanızı gerçekçi hedef belirleme ve akran mentörlüğü ile destekleyerek sürdürün."
    },
    "Duygusal Stabilizasyon": {
        "science": "Stres, belirsizlik ve performans baskısı altında duygusal dengeyi koruma, kaygıyı düzenleme ve zihinsel soğukkanlılığı sürdürme kapasitesidir.",
        "impact": "Sınav anında dikkat dağılmasını ve bildiğini unutma (bilişsel blokaj) riskini azaltır; bilgiyi geri çağırma hızını korur.",
        "low_action": "Sınav öncesi 4-7-8 nefes egzersizi rutini oluşturun; denemelerde turlama tekniği kullanarak zor sorularda kaygı birikmesini önleyin.",
        "mid_action": "Uyku ve dinlenme saatlerinizi sabitleyin; yüksek stresli deneme provalarıyla sınav atmosferine duyarsızlaşma çalışması yapın.",
        "high_action": "Kriz anındaki soğukkanlılığınızı yüksek tempolu deneme maratonlarında zaman avantajına dönüştürün."
    },
    "Esneklik": {
        "science": "Bilişsel Esneklik ve Deneyime Açıklık kuramları çerçevesinde; yeni kavramlara merak, çok yönlü düşünme ve değişen soru tiplerine uyum yeteneğidir.",
        "impact": "Ezber yerine derinlemesine kavram öğrenimini destekler; yeni nesil analitik ve yorum gerektiren sorularda çözüm üretme hızını artırır.",
        "low_action": "Tek bir çözüm yoluna bağlı kalmak yerine her zor soruda 'Bu soru başka nasıl çözülebilirdi?' sorusunu sorarak alternatif yollar deneyin.",
        "mid_action": "Öğrendiğiniz konuları kendi cümlelerinizle özetleyin ve disiplinler arası bağlantılar kurarak kavramsal derinliği artırın.",
        "high_action": "Analitik merakınızı ve çok yönlü düşünme becerinizi karmaşık problem çözme ve proje tabanlı çalışmalarla derinleştirin."
    }
}

def parse_response_value(val, weights):
    if pd.isna(val):
        return None
    s = str(val).strip().lower()
    s = s.replace("İ", "i").replace("I", "ı")
    for k, w in weights.items():
        if k in s:
            return w
    # Rotter veya sayısal/kısmi yanıtlar için fallback
    if any(x in s for x in ["katılıyorum", "evet", "doğru", "kesinlikle"]):
        return weights["her zaman"]
    if any(x in s for x in ["katılmıyorum", "hayır", "yanlış"]):
        return weights["hiçbir zaman"]
    return None

def evaluate_student(row, scale_items):
    col_map = {}
    col_words = {}
    for col in row.index:
        nc = normalize_tr(col)
        if len(nc) > 8:
            col_map[nc] = col
            col_words[col] = set(w for w in nc.split() if len(w) > 2)

    dim_scores = {d: {"earned": 0.0, "min": 0.0, "max": 0.0, "count": 0} for d in FOUR_DIMS}
    used_cols = set()
    matched_count = 0

    for item in scale_items:
        if item["dim"] not in dim_scores:
            continue
        best_col = None
        if item["norm"] in col_map and col_map[item["norm"]] not in used_cols:
            best_col = col_map[item["norm"]]
        else:
            prefix = item["norm"][:18]
            for nc, orig_col in col_map.items():
                if orig_col in used_cols:
                    continue
                if prefix and (prefix in nc or nc[:18] in item["norm"]):
                    best_col = orig_col
                    break
        if not best_col:
            # 1) İlk 4 anlamlı kelimenin sırasız kesişimine bak (tırnak/noktalama farklarını aşar)
            item_w = set(w[:5] for w in item["norm"].split() if len(w) > 2)
            best_ratio = 0.0
            for orig_col, cw in col_words.items():
                if orig_col in used_cols or not item_w:
                    continue
                cw_stem = set(w[:5] for w in cw)
                overlap = len(item_w & cw_stem) / max(len(item_w), 1)
                if overlap > best_ratio and overlap >= 0.25:
                    best_ratio = overlap
                    best_col = orig_col

        if best_col:
            used_cols.add(best_col)
            w_val = parse_response_value(row[best_col], item["weights"])
            if w_val is not None:
                matched_count += 1
                d = item["dim"]
                dim_scores[d]["earned"] += w_val
                dim_scores[d]["min"] += item["min_w"]
                dim_scores[d]["max"] += item["max_w"]
                dim_scores[d]["count"] += 1

    pct_scores = {}
    for d in FOUR_DIMS:
        span = dim_scores[d]["max"] - dim_scores[d]["min"]
        if span > 0:
            pct = ((dim_scores[d]["earned"] - dim_scores[d]["min"]) / span) * 100.0
            pct_scores[d] = int(round(max(0.0, min(100.0, pct))))
        else:
            pct_scores[d] = 0

    overall_index = int(round(sum(pct_scores.values()) / len(FOUR_DIMS)))
    return pct_scores, overall_index, matched_count

def create_4dim_charts(pct_scores):
    # 1. 4 Eksenli Elmas (Radar) Grafik
    labels = ["Sorumluluk (%35)", "İç Denetim Odağı (%25)", "Duygusal Stabilizasyon (%25)", "Esneklik (%15)"]
    values = [pct_scores[d] for d in FOUR_DIMS]
    angles = np.linspace(0, 2 * np.pi, len(labels), endpoint=False).tolist()
    values_closed = values + values[:1]
    angles_closed = angles + angles[:1]

    fig1, ax1 = plt.subplots(figsize=(4.6, 4.6), subplot_kw=dict(polar=True))
    fig1.patch.set_alpha(0.0)
    ax1.set_theta_offset(np.pi / 2)
    ax1.set_theta_direction(-1)
    ax1.set_ylim(0, 100)
    ax1.set_yticks([50, 65, 100])
    ax1.set_yticklabels(["33", "66", "100"], color=C_MID_GRAY, fontsize=7.5)
    ax1.yaxis.grid(True, linestyle="--", linewidth=0.7, color="#CBD2D9")
    ax1.xaxis.grid(True, linestyle="-", linewidth=0.7, color="#CBD2D9")
    ax1.spines["polar"].set_color(C_DARK_GREEN)
    ax1.spines["polar"].set_linewidth(1.1)
    ax1.set_xticks(angles)
    ax1.set_xticklabels(labels, fontsize=9, fontweight="bold", color=C_DARK_GREEN)
    ax1.tick_params(axis="x", pad=10)

    ax1.plot(angles_closed, values_closed, color=C_DARK_GREEN, linewidth=2.2)
    ax1.fill(angles_closed, values_closed, color=C_MUSTARD, alpha=0.38)
    ax1.scatter(angles, values, color=C_DARK_GREEN, s=42, zorder=5)

    buf1 = io.BytesIO()
    plt.tight_layout(pad=0.6)
    fig1.savefig(buf1, format="png", dpi=240, transparent=True)
    plt.close(fig1)
    buf1.seek(0)

    # 2. 4 Ana Boyut Yatay Gelişim & Eşik Grafiği
    fig2, ax2 = plt.subplots(figsize=(5.6, 3.6))
    fig2.patch.set_alpha(0.0)
    ax2.set_facecolor("none")

    y_labels = ["Sorumluluk (%35)", "İç Denetim Odağı (%25)", "Duygusal Stabilizasyon (%25)", "Esneklik (%15)"]
    y_vals = [pct_scores[k] for k in y_labels]
    bar_colors = []
    for v in y_vals:
        if v >= 67:
            bar_colors.append(C_DARK_GREEN)
        elif v >= 34:
            bar_colors.append(C_MUSTARD)
        else:
            bar_colors.append(C_ALERT_TXT)

    bars = ax2.barh(y_labels, y_vals, color=bar_colors, height=0.52, edgecolor="none")
    ax2.axvline(33, color="#B0B8C1", linestyle=":", linewidth=1.1)
    ax2.axvline(66, color=C_DARK_GREEN, linestyle="--", linewidth=1.0, alpha=0.6)
    ax2.set_xlim(0, 114)
    ax2.set_xticks([0, 33, 66, 100])
    ax2.tick_params(axis="y", labelsize=9, labelcolor=C_DARK_GRAY)
    for tick in ax2.get_yticklabels():
        tick.set_fontweight("bold")
    ax2.tick_params(axis="x", labelsize=8, labelcolor=C_MID_GRAY)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color("#CBD2D9")
    ax2.spines["bottom"].set_color("#CBD2D9")
    ax2.set_title("4 Ana Boyut Gelişim Düzeyi ve Başarı Eşikleri", fontsize=9.5, fontweight="bold", color=C_DARK_GREEN, pad=8)

    for bar, v in zip(bars, y_vals):
        ax2.text(v + 2.5, bar.get_y() + bar.get_height()/2, f"%{v}", va="center", ha="left", fontsize=9, fontweight="bold", color=C_DARK_GRAY)

    buf2 = io.BytesIO()
    plt.tight_layout(pad=0.6)
    fig2.savefig(buf2, format="png", dpi=240, transparent=True)
    plt.close(fig2)
    buf2.seek(0)

    return buf1, buf2



def build_career_alignment_text(career, pct_scores):
    sorted_dims = sorted(FOUR_DIMS, key=lambda x: pct_scores[x])
    lowest_d = sorted_dims[0]
    highest_d = sorted_dims[-1]
    c_raw = (career or "").strip()
    c_low = normalize_tr(c_raw)

    if not c_raw or c_low in ["belirtilmedi", "yok", "kararsizim"]:
        return (
            f"<b>Hedef Bölüm / Meslek Uyum Analizi:</b> Henüz spesifik bir bölüm belirtilmemiş olmakla birlikte, "
            f"0–100 ölçeği üzerindeki profilinizde <b>{highest_d} (%{pct_scores[highest_d]})</b> boyutu en belirgin akademik dayanağınızı oluşturmaktadır. "
            f"Bölüm ve meslek tercihlerinizde bu öne çıkan yönünüzü merkeze alırken, <b>{lowest_d} (%{pct_scores[lowest_d]})</b> "
            f"boyutunu yapılandırılmış çalışma alışkanlıklarıyla desteklemeniz her disiplinde dengeli bir akademik uyum sağlayacaktır."
        )

    if any(k in c_low for k in ["tip", "doktor", "dis", "dis hekim", "hekim", "eczaci", "hemsire", "saglik", "veteriner", "biyoloji"]):
        req_dims = ["Sorumluluk", "Duygusal Stabilizasyon"]
        domain_desc = "yoğun akademik disiplin, uzun soluklu analiz-ezber dengesi, baskı altında soğukkanlı karar verme ve yüksek görev bilinci"
    elif any(k in c_low for k in ["muhendis", "bilgisayar", "yazilim", "mimar", "matematik", "fizik", "kimya", "yapay zeka"]):
        req_dims = ["Esneklik", "İç Denetim Odağı"]
        domain_desc = "analitik problem çözme, yeni algoritmik yaklaşımlara bilişsel esneklik ve hata ayıklamada öz-kontrol"
    elif any(k in c_low for k in ["ogretmen", "egitim", "psikoloji", "pdr", "sosyoloji", "iletisim"]):
        req_dims = ["Duygusal Stabilizasyon", "Sorumluluk"]
        domain_desc = "sabır, duygu düzenleme, planlı aktarım becerisi ve bireysel gelişim süreçlerini tutarlı yönetme"
    elif any(k in c_low for k in ["hukuk", "avukat", "savci", "hakim", "siyaset", "uluslararasi", "isletme", "iktisat"]):
        req_dims = ["İç Denetim Odağı", "Sorumluluk"]
        domain_desc = "sistemli okuma-yorumlama disiplini, yüksek öz-sorumluluk ve stratejik sonuç odaklılık"
    else:
        req_dims = [highest_d, "Sorumluluk"]
        domain_desc = "planlı çalışma istikrarı, öz-yönetim sorumluluğu ve değişen akademik koşullara bilişsel uyum"

    aligned_parts = [f"<b>{d} (%{pct_scores[d]} / 100)</b>" for d in req_dims]

    return (
        f"<b>Hedef Bölüm / Meslek Uyum Analizi ({c_raw}):</b> Seçtiğiniz bölüm ve meslek alanı; {domain_desc} gerektirir. "
        f"0–100 ölçeği üzerindeki dağılımınız incelendiğinde, bu alanın temel belirleyicileri olan {' ve '.join(aligned_parts)} "
        f"boyutlarınızdaki konumunuz hedef mesleğinizin gerektirdiği yetkinlik profiliyle doğrudan ilişkilidir. "
        f"Bölümün akademik yükü ve mesleki gereklilikleriyle tam tutarlılık sağlamak adına, profilinizde daha alt sırada konumlanan "
        f"<b>{lowest_d} (%{pct_scores[lowest_d]} / 100)</b> boyutunun yukarıdaki eylem adımlarıyla desteklenmesi önerilir."
    )


# --- V2: ELMASSIZ 0-100 SKALALI, ETİKETSİZ VE ALT BOYUTLU BİLİMSEL RAPOR MOTORU ---

ACTION_TIPS = {
    "Sorumluluk": [
        "Haftalık çalışma planının konu başlıkları yerine tamamlanacak somut soru ve sayfa hedefleriyle bloklara ayrılması önerilir.",
        "Her gün sonunda 10 dakikalık tamamlanan görev kontrolü yapılarak öz-disiplin sürekliliğinin pekiştirilmesi hedeflenir."
    ],
    "İç Denetim Odağı": [
        "Deneme sınavları sonrasında yanlış soruların dışsal koşullar yerine eksik kazanım veya strateji hatası olarak sınıflandırılıp aksiyon alınması önerilir.",
        "Haftalık net artış hedeflerinin doğrudan bireysel kontrol altındaki günlük çalışma rutinlerine bağlanması destekleyici olacaktır."
    ],
    "Duygusal Stabilizasyon": [
        "Sınav ve deneme öncesinde 4-7-8 nefes tekniği ve kısa bilişsel odaklanma rutiniyle kaygı düzeyinin dengelenmesi önerilir.",
        "Zorlanılan soru tiplerinde 90 saniye kuralının uygulanması ve turlama tekniğiyle zihinsel soğukkanlılığın korunması hedeflenir."
    ],
    "Esneklik": [
        "Alışılmış tek bir çözüm yöntemi yerine aynı sorunun farklı bakış açılarıyla çözülmesine yönelik pratiklerin artırılması önerilir.",
        "Yeni nesil ve çok basamaklı problemlerde verilerin şemaya dökülerek analitik esnekliğin güçlendirilmesi faydalı olacaktır."
    ]
}

DIM_DETAILS_V2 = {
    "Sorumluluk": {
        "color": "#0B3B2D",
        "subdims": "Öz-Disiplin | Planlılık ve Zaman Yönetimi | Görev Sebatı | Düzenlilik | Başarı Çabası",
        "theory": "Beş Faktör Kişilik Kuramı'nda bireyin dürtülerini düzenleme, uzun vadeli hedeflere odaklanma, planlı hareket etme ve başladığı görevleri tamamlama kapasitesini tanımlar.",
        "academic": "Düzenli tekrar, ödev takibi, kaynak planlaması ve uzun soluklu sınav hazırlığında istikrar sağlar; akademik başarının en güçlü kişilik yordayıcılarından biridir."
    },
    "İç Denetim Odağı": {
        "color": "#2B5B6C",
        "subdims": "Öz-Sorumluluk Algısı | Stratejik Çaba Bağlantısı | Öz-Yeterlik | Neden-Sonuç Farkındalığı",
        "theory": "Julian Rotter'ın Sosyal Öğrenme Kuramı'na dayanır; bireyin elde ettiği akademik ve yaşam sonuçlarını şans veya dış etkenler yerine kendi çaba, yöntem ve kararlarına bağlama düzeyidir.",
        "academic": "Zorlu deneme ve sınav dönemlerinde öğrenilmiş çaresizliği önler; hata analizi yaparak çalışma stratejisini hızla güncelleme refleksi kazandırır."
    },
    "Duygusal Stabilizasyon": {
        "color": "#64748B",
        "subdims": "Kaygı Düzenleme | Stres Altında Dayanıklılık | Öfke ve Duygu Kontrolü | Dürtü Dengesi | Öz-Şefkat",
        "theory": "Duygu Düzenleme ve Psikolojik Dayanıklılık kuramları çerçevesinde; belirsizlik, zaman baskısı ve yüksek beklenti altında içsel dengeyi koruma ve zihinsel soğukkanlılığı sürdürme kapasitesidir.",
        "academic": "Sınav anında dikkat dağılmasını ve bilişsel blokaj riskini azaltır; öğrenilen bilginin stres altında geri çağrılma hızını ve tutarlılığını korur."
    },
    "Esneklik": {
        "color": "#B7882B",
        "subdims": "Bilişsel Uyum | Çok Yönlü Düşünme | Yeniliğe ve Fikirlere Açıklık | Sosyal ve Ortamsal Uyum",
        "theory": "Bilişsel Esneklik ve Deneyime Açıklık modelleri kapsamında; yeni kavramlara merak duyma, alışılmış çözüm yollarının dışına çıkabilme ve değişen koşullara uyum sağlama yeteneğidir.",
        "academic": "Ezber yerine derinlemesine kavram öğrenimini destekler; yeni nesil analitik, çok basamaklı ve yorum gerektiren sorularda çözüm üretme hızını artırır."
    }
}

def make_scale_chart_v2(pct_scores):
    from matplotlib.colors import LinearSegmentedColormap
    fig, ax = plt.subplots(figsize=(8.6, 2.75), dpi=260)
    dims = ["Esneklik", "Duygusal Stabilizasyon", "İç Denetim Odağı", "Sorumluluk"]
    vals = [pct_scores[d] for d in dims]
    grad_pairs = [
        ("#9A6F1E", "#DFC078"),  # Şampanya Gold (Esneklik)
        ("#475569", "#94A3B8"),  # Metalik Silver (Duygusal Stabilizasyon)
        ("#1D4350", "#4A7C8C"),  # Petrol / Çelik Yeşil-Mavi (İç Denetim Odağı)
        ("#07241B", "#1E6049"),  # Derin Zümrüt Yeşili (Sorumluluk)
    ]

    y_pos = range(len(dims))
    ax.barh(y_pos, [100]*len(dims), height=0.40, color="#EEF2F5", edgecolor="#CBD5E1", linewidth=0.7, zorder=1)

    for idx, (v, (c_start, c_end)) in enumerate(zip(vals, grad_pairs)):
        if v > 0:
            cmap = LinearSegmentedColormap.from_list(f"g_v8_{idx}", [c_start, c_end])
            grad_arr = np.linspace(0, 1, 128).reshape(1, -1)
            ax.imshow(grad_arr, aspect="auto", cmap=cmap, extent=[0, v, idx - 0.20, idx + 0.20], zorder=2)
        ax.scatter([v], [idx], color="#FFFFFF", edgecolor=c_start, s=58, linewidth=2.2, zorder=4)
        label_x = min(v + 2.3, 93) if v < 89 else v - 7.8
        txt_col = "#0F172A" if v < 89 else "#FFFFFF"
        ax.text(label_x, idx, f"%{v}", va="center", ha="left", fontsize=9.8, fontweight="bold", color=txt_col, zorder=5)

    for tick in [25, 50, 75]:
        ax.axvline(tick, color="#CBD5E1", linestyle=":", linewidth=0.9, zorder=3)

    ax.set_yticks(list(y_pos))
    ax.set_yticklabels(dims, fontsize=10.2, fontweight="bold", color="#0F172A")
    ax.set_xlim(0, 100)
    ax.set_xticks([0, 25, 50, 75, 100])
    ax.set_xticklabels(["0", "25", "50", "75", "100"], fontsize=8.8, color="#475569", fontweight="bold")
    ax.set_title("Maksimum 90 Puan Tavanına Göre Ölçeklendirilmiş 4 Ana Boyut Konumlandırması (%)", fontsize=10.5, fontweight="bold", color="#0B3B2D", loc="left", pad=10)

    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#94A3B8")
    ax.spines["bottom"].set_color("#94A3B8")
    ax.grid(False)
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=260, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf


def rescale_to_max90(raw_pct_dict):
    return {k: min(100, round(v * 100.0 / 90.0)) for k, v in raw_pct_dict.items()}



def draw_page_style_v4(canvas, doc):
    canvas.saveState()
    w, h = A4
    # Sofistike İnci / Silver Dikey Gradyan (#FAFBFD -> #E8ECF1)
    steps = 70
    r1, g1, b1 = 0.980, 0.984, 0.988  # #FAFBFD
    r2, g2, b2 = 0.910, 0.925, 0.945  # #E8ECF1
    band_h = h / steps
    for i in range(steps):
        t = i / (steps - 1)
        r = r1 + (r2 - r1) * t
        g = g1 + (g2 - g1) * t
        b = b1 + (b2 - b1) * t
        canvas.setFillColorRGB(r, g, b)
        canvas.rect(0, h - (i + 1) * band_h, w, band_h + 0.5, stroke=0, fill=1)

    # Sayfanın en altına Gold ve Silver birbirine paralel iki ince yatay çizgi
    y1 = 11.2 * mm
    y2 = 9.7 * mm
    canvas.setStrokeColor(colors.HexColor("#B8860B"))  # Gold
    canvas.setLineWidth(0.85)
    canvas.line(13 * mm, y1, w - 13 * mm, y1)
    canvas.setStrokeColor(colors.HexColor("#8C9BA5"))  # Silver
    canvas.setLineWidth(0.50)
    canvas.line(13 * mm, y2, w - 13 * mm, y2)
    canvas.restoreState()




# --- V6: 2 SAYFALIK FERAH TASARIM, PASTA GRAFIGI, AGIRLIKLI SKOR VE NESNEL RISK ANALIZI ---
WEIGHTS_V6 = {
    "Sorumluluk": 0.35,
    "İç Denetim Odağı": 0.25,
    "Duygusal Stabilizasyon": 0.25,
    "Esneklik": 0.15
}

RISK_DESCRIPTIONS_V6 = {
    "Sorumluluk": "uzun soluklu çalışma planlarında süreklilik kaybı, görev erteleme eğilimi ve tekrar periyotlarının düzensizleşmesi gibi planlama temelli risk alanları",
    "İç Denetim Odağı": "akademik sonuçların bireysel çalışma stratejisinden ziyade dışsal koşullara atfedilmesi ve hata analizi sonrasında yöntem güncelleme hızının yavaşlaması gibi öz-düzenleme riskleri",
    "Duygusal Stabilizasyon": "yüksek beklenti ve zaman baskısı altında sınav kaygısının artması, dikkat bölünmesi ve mevcut bilgi birikiminin performansa aktarımında bilişsel blokaj yaşanması olasılığı",
    "Esneklik": "alışılmış tek tip soru çözüm kalıplarına bağlı kalınması ve çok basamaklı, yorum gerektiren yeni nesil problemlerde bilişsel uyum hızının düşmesi riski"
}

def compute_weighted_index_v6(pct_scores):
    val = sum(pct_scores[d] * WEIGHTS_V6[d] for d in WEIGHTS_V6)
    return round(val)


def make_prestige_banner_bg():
    fig, ax = plt.subplots(figsize=(8.8, 1.35), dpi=240)
    grad = np.linspace(0, 1, 256).reshape(1, -1)
    from matplotlib.colors import LinearSegmentedColormap
    # Çok koyu zümrüt yeşili (#061E16) -> Derin orman (#0B2E24) -> Gece laciverti (#0F233C)
    cmap = LinearSegmentedColormap.from_list("patern_lux", ["#051B14", "#0A2E23", "#102542"])
    ax.imshow(grad, aspect="auto", cmap=cmap, extent=[0, 100, 0, 10])
    # Alt kenara ince Gold şerit
    ax.axhline(0.35, color="#C5A059", linewidth=2.4)
    ax.axis("off")
    plt.subplots_adjust(left=0, right=1, top=1, bottom=0)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=240, bbox_inches="tight", pad_inches=0)
    plt.close(fig)
    buf.seek(0)
    return buf

def make_weights_pie_chart_v6():
    fig, ax = plt.subplots(figsize=(4.3, 3.0), dpi=260)
    labels = ["Sorumluluk\n(%35)", "İç Denetim Odağı\n(%25)", "Duygusal Stabilizasyon\n(%25)", "Esneklik\n(%15)"]
    sizes = [35, 25, 25, 15]
    colors_pie = ["#0B3B2D", "#2B5B6C", "#718096", "#C5A059"]
    explode = (0.035, 0.015, 0.015, 0.015)

    wedges, texts = ax.pie(
        sizes,
        labels=labels,
        colors=colors_pie,
        explode=explode,
        startangle=140,
        counterclock=False,
        wedgeprops={"edgecolor": "#FFFFFF", "linewidth": 2.0, "width": 0.50},
        textprops={"fontsize": 7.6, "fontweight": "bold", "color": "#1E293B"},
        labeldistance=1.15
    )
    center_lbl = chr(10).join(["Akademik", "Başarı", "Ağırlıkları"])
    ax.text(0, 0, center_lbl, ha="center", va="center", fontsize=7.8, fontweight="bold", color="#0B3B2D")
    ax.set_title("Boyutların Akademik Başarı Etki Ağırlıkları", fontsize=9.0, fontweight="bold", color="#0B3B2D", pad=10)
    plt.tight_layout()

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=260, bbox_inches="tight", transparent=True)
    plt.close(fig)
    buf.seek(0)
    return buf

def build_student_pdf(name, branch, career, pct_scores, logo_path=None):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=13*mm, rightMargin=13*mm, topMargin=11*mm, bottomMargin=14*mm
    )

    # macOS Tam Türkçe Font Kaydı (Regular, Bold, Italic)
    tr_reg_candidates = [
        "/System/Library/Fonts/Supplemental/Verdana.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
    ]
    tr_bold_candidates = [
        "/System/Library/Fonts/Supplemental/Verdana Bold.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"
    ]
    tr_ital_candidates = [
        "/System/Library/Fonts/Supplemental/Verdana Italic.ttf",
        "/System/Library/Fonts/Supplemental/Arial Italic.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf"
    ]

    f_reg, f_bold, f_ital = "Helvetica", "Helvetica-Bold", "Helvetica-Oblique"
    for fp in tr_reg_candidates:
        if os.path.exists(fp):
            pdfmetrics.registerFont(TTFont("PaternV8", fp))
            f_reg = "PaternV8"
            break
    for fp in tr_bold_candidates:
        if os.path.exists(fp):
            pdfmetrics.registerFont(TTFont("PaternV8-Bold", fp))
            f_bold = "PaternV8-Bold"
            break
    for fp in tr_ital_candidates:
        if os.path.exists(fp):
            pdfmetrics.registerFont(TTFont("PaternV8-Italic", fp))
            f_ital = "PaternV8-Italic"
            break
    if f_reg != "Helvetica" and f_bold == "Helvetica-Bold":
        f_bold = f_reg
    if f_reg != "Helvetica" and f_ital == "Helvetica-Oblique":
        f_ital = f_reg

    st_title = ParagraphStyle("PTitle", fontName=f_bold, fontSize=12.8, leading=16.5, textColor=colors.white)
    st_priv = ParagraphStyle("PPriv", fontName=f_ital, fontSize=7.6, leading=10.5, textColor=colors.HexColor("#E6D5A8"), alignment=2)
    st_lbl = ParagraphStyle("PLbl", fontName=f_bold, fontSize=8.0, leading=10.5, textColor=colors.HexColor("#475569"))
    st_val = ParagraphStyle("PVal", fontName=f_bold, fontSize=12.0, leading=15.0, textColor=colors.HexColor("#0B3B2D"))
    st_sec = ParagraphStyle("PSec", fontName=f_bold, fontSize=10.0, leading=13.0, textColor=colors.HexColor("#0B3B2D"), spaceBefore=2, spaceAfter=4)
    st_sci_ital = ParagraphStyle("SciItal", fontName=f_ital, fontSize=8.3, leading=12.0, textColor=colors.HexColor("#1E293B"))
    st_card_dim = ParagraphStyle("CDim", fontName=f_bold, fontSize=9.5, leading=12.5, textColor=colors.HexColor("#0B3B2D"))
    st_card_body = ParagraphStyle("CBody", fontName=f_reg, fontSize=7.9, leading=10.8, textColor=colors.HexColor("#1E293B"))
    st_act = ParagraphStyle("PAct", fontName=f_reg, fontSize=8.0, leading=11.0, textColor=colors.HexColor("#1E293B"))

    story = []
    pct_scores = rescale_to_max90(pct_scores)
    weighted_idx = compute_weighted_index_v6(pct_scores)
    today_str = datetime.now().strftime("%d.%m.%Y")

    # =========================================================================
    # SAYFA 1: DERİN ZÜMRÜT & GOLD BANNER, SADE KİMLİK KARTI, BİLİMSEL ÇERÇEVE
    # =========================================================================
    logo_cell = ""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    found_logos = [
        fn for fn in sorted(os.listdir(base_dir))
        if fn.lower().endswith((".png", ".jpg", ".jpeg")) and ("logo" in fn.lower() or "patern" in fn.lower())
    ]
    if not found_logos:
        found_logos = [fn for fn in sorted(os.listdir(base_dir)) if fn.lower().endswith((".png", ".jpg", ".jpeg"))]
    actual_logo = os.path.join(base_dir, found_logos[0]) if found_logos else ""
    if actual_logo and os.path.exists(actual_logo):
        logo_cell = Image(actual_logo, width=25*mm, height=25*mm)

    banner_tbl = Table(
        [[
            logo_cell,
            Paragraph(
                "<font color='#DFC078' size='9.5'>PATERN EĞİTİM</font><br/>"
                "AKADEMİK BAŞARI BEKLENTİSİ VE 4 BOYUT GELİŞİM RAPORU",
                st_title
            ),
            Paragraph(
                f"<b>Tarih:</b> {today_str}<br/>"
                "Akademik Başarı Beklentisi Ölçeği, Patern tarafından uygulanmakta ve gizlilik ilkesiyle korunmaktadır.",
                st_priv
            )
        ]],
        colWidths=[29*mm, 103*mm, 52*mm]
    )
    banner_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#FFFFFF")),
        ("BACKGROUND", (1, 0), (-1, 0), colors.HexColor("#07241B")),  # Tek parça derin zümrüt yeşili
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (0, 0), "CENTER"),
        ("ALIGN", (2, 0), (2, 0), "RIGHT"),
        ("LEFTPADDING", (1, 0), (1, 0), 10),
        ("RIGHTPADDING", (2, 0), (2, 0), 9),
        ("TOPPADDING", (0, 0), (-1, -1), 9),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
        ("BOX", (0, 0), (-1, -1), 1.0, colors.HexColor("#C5A059")),
        ("LINEBELOW", (0, 0), (-1, -1), 1.8, colors.HexColor("#C5A059")),
    ]))
    story.append(banner_tbl)
    story.append(Spacer(1, 5*mm))

    # Sadeleştirilmiş 2 Sütunlu Öğrenci Bilgi ve Endeks Şeridi (Şube ve Hedef Bölüm çıkarıldı)
    info_tbl = Table(
        [
            [
                Paragraph("ÖĞRENCİ ADI SOYADI", st_lbl),
                Paragraph("AĞIRLIKLI AKADEMİK BAŞARI BEKLENTİ ENDEKSİ", st_lbl)
            ],
            [
                Paragraph(name, st_val),
                Paragraph(f"<font color='#B7882B'><b>%{weighted_idx}</b></font> <font size='9' color='#64748B'>/ 100</font>", st_val)
            ]
        ],
        colWidths=[112*mm, 72*mm]
    )
    info_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#EEF2F5")),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#FFFFFF")),
        ("BOX", (0, 0), (-1, -1), 0.9, colors.HexColor("#C5A059")),
        ("INNERGRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#CBD5E1")),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("RIGHTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.append(info_tbl)
    story.append(Spacer(1, 5.5*mm))

    # Bölüm 1: İtalik Bilimsel Çerçeve + Seçkin Donut Grafiği
    story.append(Paragraph("1. BİLİMSEL TEMEL VE BOYUTLARIN AKADEMİK BAŞARI ETKİ AĞIRLIKLARI", st_sec))

    sci_para = Paragraph(
        "Uluslararası psikoloji ve eğitim bilimleri literatüründe yer alan geniş ölçekli meta-analiz bulguları "
        "(Poropat, 2009; Richardson ve ark., 2012; Mammadov, 2022), uzun soluklu sınav ve öğrenme "
        "performansının yalnızca bilişsel bilgi birikimiyle değil; sorumluluk, iç denetim odağı, duygusal "
        "stabilizasyon ve bilişsel esneklik gibi kişilik temelli öz-düzenleme mekanizmalarıyla en az genel "
        "zeka düzeyi kadar güçlü biçimde yordandığını göstermektedir.<br/><br/>"
        "Bu psikometrik değerlendirme aracılığıyla öğrencinin bilişsel olmayan öğrenme dinamikleri objektif "
        "ölçütlerle haritalandırılır; olası motivasyon kaybı, sınav kaygısı veya planlama aksaklıkları "
        "henüz akademik performansa yansımadan erken evrede tespit edilir ve bilimsel veriye dayalı önleyici "
        "rehberlik süreçleri yapılandırılır. Genel Akademik Başarı Beklenti Endeksi hesaplanırken literatürdeki "
        "etki büyüklüklerine paralel olarak Sorumluluk %35, İç Denetim Odağı %25, Duygusal Stabilizasyon %25 "
        "ve Esneklik %15 oranında ağırlıklandırılmaktadır.",
        st_sci_ital
    )

    pie_buf = make_weights_pie_chart_v6()
    pie_img = Image(pie_buf, width=76*mm, height=54*mm)

    sci_tbl = Table([[sci_para, pie_img]], colWidths=[104*mm, 80*mm])
    sci_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#94A3B8")),
        ("LINEBEFORE", (0, 0), (0, -1), 3.5, colors.HexColor("#0B3B2D")),
        ("LINEAFTER", (0, 0), (0, -1), 0.5, colors.HexColor("#E2E8F0")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 0), (1, 0), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.append(sci_tbl)
    story.append(Spacer(1, 6*mm))

    # Bölüm 2: 0-100 Skalası Üzerinde Öğrenci Konumu
    story.append(Paragraph("2. ÖĞRENCİ PROFİLİNİN 0 – 100 SKALASI ÜZERİNDEKİ KONUMLANDIRMASI", st_sec))
    scale_buf = make_scale_chart_v2(pct_scores)
    chart_tbl = Table([[Image(scale_buf, width=180*mm, height=56*mm)]], colWidths=[184*mm])
    chart_tbl.setStyle(TableStyle([
        ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#CBD5E1")),
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(chart_tbl)

    # =========================================================================
    # SAYFA 2: KESİN 2 SAYFA SIĞACAK ŞEKİLDE KALİBRE EDİLMİŞ PSİKOLOJİ KARTLARI
    # =========================================================================
    story.append(PageBreak())

    story.append(Paragraph("3. PSİKOLOJİ VE EĞİTİM BİLİMLERİ BAĞLAMINDA 4 BOYUT VE ALT BOYUT ANALİZİ", st_sec))
    story.append(Spacer(1, 1.5*mm))

    for d in FOUR_DIMS:
        info = DIM_DETAILS_V2[d]
        sc = pct_scores[d]
        w_pct = int(WEIGHTS_V6[d] * 100)
        accent = colors.HexColor(info["color"])

        left_box = Paragraph(
            f"<b>{d}</b><br/>"
            f"<font size='12' color='{info['color']}'><b>%{sc}</b></font> <font size='7.8' color='#64748B'>/ 100</font><br/>"
            f"<font size='7.2' color='#475569'>Endeks Ağırlığı: %{w_pct}</font>",
            st_card_dim
        )
        mid_box = Paragraph(
            f"<b>Alt Boyut Bileşenleri:</b> {info['subdims']}<br/>"
            f"<b>Kuramsal Çerçeve:</b> {info['theory']}",
            st_card_body
        )
        right_box = Paragraph(
            f"<b>Akademik ve Sınav Sürecine Yansıması:</b> {info['academic']}",
            st_card_body
        )

        card_tbl = Table([[left_box, mid_box, right_box]], colWidths=[38*mm, 84*mm, 62*mm])
        card_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#F8FAFC")),
            ("BACKGROUND", (1, 0), (-1, 0), colors.white),
            ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#CBD5E1")),
            ("LINEBEFORE", (0, 0), (0, -1), 3.2, accent),
            ("LINEAFTER", (0, 0), (0, -1), 0.5, colors.HexColor("#E2E8F0")),
            ("LINEAFTER", (1, 0), (1, -1), 0.5, colors.HexColor("#E2E8F0")),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 4.5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
        ]))
        story.append(card_tbl)
        story.append(Spacer(1, 2.2*mm))

    story.append(Spacer(1, 1.5*mm))
    story.append(Paragraph("4. PROFİL DEĞERLENDİRMESİ, OLASI RİSK ALANLARI VE GELİŞİM ADIMLARI", st_sec))

    sorted_dims = sorted(FOUR_DIMS, key=lambda x: pct_scores[x])
    top_d = sorted_dims[-1]
    focus_dims = sorted_dims[:2]

    risk_intro = (
        f"Öğrencinin 0–100 ölçeği üzerindeki dağılımı incelendiğinde, <b>{top_d} (%{pct_scores[top_d]} / 100)</b> "
        f"boyutu mevcut akademik profilin en belirgin destekleyici dayanağı olarak öne çıkmaktadır. "
        f"Buna karşılık görece daha alt sırada konumlanan <b>{focus_dims[0]} (%{pct_scores[focus_dims[0]]} / 100)</b> "
        f"ve <b>{focus_dims[1]} (%{pct_scores[focus_dims[1]]} / 100)</b> boyutları açısından, önleyici rehberlik "
        f"kapsamında izlenmesi gereken olası risk dinamikleri şunlardır:<br/>"
        f"• <b>{focus_dims[0]} Alanında Olası Risk:</b> Yoğun sınav dönemlerinde {RISK_DESCRIPTIONS_V6[focus_dims[0]]} görülebilir.<br/>"
        f"• <b>{focus_dims[1]} Alanında Olası Risk:</b> Artan akademik yük altında {RISK_DESCRIPTIONS_V6[focus_dims[1]]} ortaya çıkabilir."
    )

    action_lines = []
    for fd in focus_dims:
        tips = ACTION_TIPS.get(fd, [])
        tip_txt = " ".join(tips[:2]) if isinstance(tips, list) else str(tips)
        action_lines.append(f"• <b>{fd} Boyutu İçin Yapılandırılmış Uygulama Önerisi:</b> {tip_txt}")

    bottom_tbl = Table(
        [
            [Paragraph(risk_intro, st_act)],
            [Paragraph("<b>Önerilen Önleyici Gelişim Adımları</b><br/>" + "<br/>".join(action_lines), st_act)]
        ],
        colWidths=[184*mm]
    )
    bottom_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, 0), colors.white),
        ("BACKGROUND", (0, 1), (0, 1), colors.HexColor("#F8FAFC")),
        ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#C5A059")),
        ("LINEBEFORE", (0, 0), (-1, -1), 3.2, colors.HexColor("#0B3B2D")),
        ("LINEBELOW", (0, 0), (0, 0), 0.6, colors.HexColor("#CBD5E1")),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(bottom_tbl)

    doc.build(story, onFirstPage=draw_page_style_v4, onLaterPages=draw_page_style_v4)
    buf.seek(0)
    return buf
# --- STREAMLIT ARAYÜZÜ ---
st.set_page_config(page_title="Patern Eğitim | 4 Boyut Akademik Başarı Raporu", page_icon="📊", layout="wide")

st.markdown(f"""
<style>
    .stApp {{ background-color: #F8F9FA; }}
    .patern-banner {{
        background: linear-gradient(90deg, {C_DARK_GREEN} 0%, {C_MID_GREEN} 100%);
        padding: 18px 24px;
        border-radius: 10px;
        border-bottom: 4px solid {C_MUSTARD};
        color: white;
        margin-bottom: 18px;
    }}
</style>
<div class="patern-banner">
    <h2 style="margin:0; font-size:22px;">Patern Eğitim Kurumları | Akademik Başarı Beklentisi Rapor Sistemi</h2>
    <p style="margin:4px 0 0 0; opacity:0.9; font-size:13.5px;">4 Ana Boyut Analizi: Sorumluluk • İç Denetim Odağı • Duygusal Stabilizasyon • Esneklik</p>
</div>
""", unsafe_allow_html=True)

if "auth" not in st.session_state:
    st.session_state.auth = False

if not st.session_state.auth:
    pwd = st.text_input("Yetkili Panel Şifresi", type="password")
    if st.button("Giriş Yap"):
        if pwd == "patern2026":
            st.session_state.auth = True
            st.rerun()
        else:
            st.error("Hatalı şifre.")
    st.stop()

scale_items = load_scale_key()
st.success(f"Ölçek anahtarı aktif ({len(scale_items)} madde yüklendi). Google Form yanıt dosyanızı aşağıdan yükleyin.")
GOOGLE_SHEET_URL = "https://docs.google.com/spreadsheets/d/1mPxjAVK89tlMDszgBgX8djkiSwCGvkUPasC50KwxCUo/export?format=xlsx"
uploaded = st.file_uploader("İsteğe Bağlı: Manuel Yanıt Dosyası Yükle (.xlsx veya .csv)", type=["xlsx", "csv"])

resp_df = None
if uploaded is not None:
    resp_df = pd.read_excel(uploaded) if uploaded.name.endswith(".xlsx") else pd.read_csv(uploaded)
else:
    try:
        resp_df = pd.read_excel(GOOGLE_SHEET_URL)
        st.info(f"Canlı Google E-Tablolar bağlantısı aktif ({len(resp_df)} öğrenci yanıtı otomatik yüklendi).")
    except Exception:
        st.warning("Canlı bağlantı kurulamadı, yukarıdan manuel Excel dosyası yükleyebilirsiniz.")

if resp_df is not None:
    name_col = next((c for c in resp_df.columns if any(k in c.lower() for k in ["adı", "adi", "isim", "öğrenci", "ogrenci"])), resp_df.columns[2])
    branch_col = next((c for c in resp_df.columns if "şube" in c.lower() or "sube" in c.lower()), resp_df.columns[3])
    career_col = next((c for c in resp_df.columns if any(k in c.lower() for k in ["meslek", "hedef", "bölüm", "bolum"])), resp_df.columns[4] if len(resp_df.columns) > 4 else resp_df.columns[-1])

    st.subheader("Bireysel Öğrenci Listesi ve Tekil Rapor Üretimi")
    for idx, row in resp_df.iterrows():
        s_name = str(row[name_col]).strip() if pd.notna(row[name_col]) else f"Öğrenci_{idx+1}"
        s_branch = str(row[branch_col]).strip() if pd.notna(row[branch_col]) else "Genel"
        s_career = str(row[career_col]).strip() if pd.notna(row[career_col]) else ""

        pct_scores, overall_idx, m_cnt = evaluate_student(row, scale_items)

        c1, c2, c3, c4, c5 = st.columns([2.2, 1.3, 2.2, 2.3, 2.0])
        c1.markdown(f"**{s_name}**")
        c2.write(f"Şube: {s_branch}")
        c3.write(f"Hedef: {s_career}")
        c4.write(f"Genel İndeks: **%{overall_idx}** ({m_cnt} madde)")
        if c5.button("4 Boyutlu PDF Hazırla", key=f"btn_{idx}"):
            pdf_buf = build_student_pdf(s_name, s_branch, s_career, pct_scores, overall_idx)
            safe_name = re.sub(r"[^a-zA-Z0-9_-]", "_", normalize_tr(s_name)).strip("_")
            safe_branch = re.sub(r"[^a-zA-Z0-9_-]", "_", normalize_tr(s_branch)).strip("_")
            fname = f"Patern_4Boyut_{safe_branch}_{safe_name}.pdf"
            save_path = os.path.join(OUTPUT_DIR, fname)
            with open(save_path, "wb") as out_f:
                out_f.write(pdf_buf.getvalue())
            st.download_button(
                label=f"⬇️ {s_name} PDF İndir",
                data=pdf_buf.getvalue(),
                file_name=fname,
                mime="application/pdf",
                key=f"dl_{idx}"
            )

