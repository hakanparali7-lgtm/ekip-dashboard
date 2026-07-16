# -*- coding: utf-8 -*-
"""
Ekip Performans Dashboard'u — Çağrı Merkezi / Müşteri Destek
---------------------------------------------------------------
ÇALIŞTIRMA:
    python3 -m streamlit run dashboard.py

GEREKSİNİMLER (ilk kullanımda bir kere):
    python3 -m pip install streamlit pandas plotly openpyxl
"""

import os
import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

st.set_page_config(page_title="Ekip Performans Dashboard", page_icon="📞", layout="wide")

# Basit, tutarlı renk paleti (tüm grafiklerde aynı mantık kullanılacak)
RENK_KAPALI = "#2ca02c"     # yeşil
RENK_ACIK = "#d62728"       # kırmızı
RENK_NOTR = "#4C78A8"       # mavi
RENK_VURGU = "#FF6600"      # turuncu (anomali / vurgu)

# ----------------------------------------------------------------------------
# LOGO + BAŞLIK
# ----------------------------------------------------------------------------
logo_col, title_col = st.columns([1, 5])
with logo_col:
    if os.path.exists("multinet_logo.png"):
        st.image("multinet_logo.png", width=160)
with title_col:
    st.title("📞 Çağrı Merkezi Ekip Performans Dashboard")
    st.caption("Excel dosyanızdaki (Power BI export) verilere göre otomatik güncellenir.")

# ----------------------------------------------------------------------------
# 1) VERİ YÜKLEME
# ----------------------------------------------------------------------------
DEFAULT_PATH = "temmuz.xlsx"

with st.sidebar:
    st.header("⚙️ Ayarlar")
    uploaded_file = st.file_uploader("Excel dosyanızı buraya sürükleyin", type=["xlsx", "xls"])
    manual_path = st.text_input("veya dosya yolunu yazın", value="")
    st.markdown("---")


@st.cache_data
def load_data(source):
    raw = pd.read_excel(source, header=None, nrows=5)
    header_row = 0
    for i in range(min(5, len(raw))):
        if raw.iloc[i].astype(str).str.contains("Agent", case=False, na=False).any():
            header_row = i
            break
    return pd.read_excel(source, header=header_row)


if uploaded_file is not None:
    df = load_data(uploaded_file)
    kaynak = "Yüklenen dosya"
elif manual_path.strip():
    try:
        df = load_data(manual_path.strip())
        kaynak = manual_path.strip()
    except Exception as e:
        st.error(f"Dosya okunamadı: {e}")
        st.stop()
else:
    try:
        df = load_data(DEFAULT_PATH)
        kaynak = f"Varsayılan dosya ({DEFAULT_PATH})"
    except Exception:
        st.warning("Varsayılan dosya bulunamadı. Lütfen sol panelden bir Excel dosyası yükleyin.")
        st.stop()

st.sidebar.success(f"Veri kaynağı: {kaynak}")

# ----------------------------------------------------------------------------
# 2) SÜTUN TESPİTİ
# ----------------------------------------------------------------------------
def find_col(candidates, columns):
    for c in candidates:
        if c in columns:
            return c
    for c in columns:
        for cand in candidates:
            if cand.lower() in str(c).lower():
                return c
    return None

cols = df.columns.tolist()
col_agent = find_col(["Agent"], cols)
col_acilis = find_col(["CagriAcilisTarihi"], cols)
col_sonislem = find_col(["SonIslemTarihi"], cols)
col_durum = find_col(["CagriDurumu"], cols)
col_alt_durum = find_col(["CagriAltDurumu"], cols)
col_tip = find_col(["CagriTipi"], cols)
col_konu = find_col(["CagriKonusu"], cols)
col_no = find_col(["CagriNo"], cols)

missing = [n for n, c in [("Agent", col_agent), ("Çağrı Açılış Tarihi", col_acilis),
                          ("Çağrı Durumu", col_durum)] if c is None]
if missing:
    st.error(f"Beklenen sütunlar bulunamadı: {', '.join(missing)}. Lütfen dosya yapısını kontrol edin.")
    st.stop()

df[col_acilis] = pd.to_datetime(df[col_acilis], errors="coerce")
if col_sonislem:
    df[col_sonislem] = pd.to_datetime(df[col_sonislem], errors="coerce")

df["Gun"] = df[col_acilis].dt.date
df["Saat"] = df[col_acilis].dt.hour
if col_sonislem:
    df["KapanisSaat"] = df[col_sonislem].dt.hour
else:
    df["KapanisSaat"] = np.nan
df["HaftaGunu"] = df[col_acilis].dt.day_name()

TR_GUN_SIRA = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
TR_GUN_AD = {"Monday": "Pazartesi", "Tuesday": "Salı", "Wednesday": "Çarşamba",
             "Thursday": "Perşembe", "Friday": "Cuma"}
df["HaftaGunuTR"] = df["HaftaGunu"].map(TR_GUN_AD)

# ----------------------------------------------------------------------------
# MESAİ İÇİ / HAFTA İÇİ FİLTRESİ (tüm analizlere sabit uygulanır)
# ----------------------------------------------------------------------------
# Kural: Pazartesi-Cuma 06:30-18:30 arası "Mesai İçi"dir. Bunun dışındaki her şey
# (Cumartesi/Pazar dahil) "Mesai Dışı" kabul edilip TÜM analizlerden çıkarılır.
MESAI_BASLANGIC = pd.to_timedelta("06:30:00")
MESAI_BITIS = pd.to_timedelta("18:30:00")

hafta_gunu_no = df[col_acilis].dt.weekday  # 0=Pazartesi ... 6=Pazar
saat_of_day = df[col_acilis] - df[col_acilis].dt.normalize()

mesai_ici_mask = (
    (hafta_gunu_no <= 4) &
    (saat_of_day >= MESAI_BASLANGIC) &
    (saat_of_day <= MESAI_BITIS)
)

toplam_kayit = len(df)
df = df[mesai_ici_mask].copy()
mesai_disi_cikarilan = toplam_kayit - len(df)

# Çağrı süresi: G (CagriAcilisTarihi) - I (SonIslemTarihi) farkı, dakika cinsinden
if col_sonislem:
    fark = (df[col_sonislem] - df[col_acilis]).dt.total_seconds()
    df["KapamaSuresi_sn"] = fark.where(fark >= 0)
    df["KapamaSuresi_dk"] = df["KapamaSuresi_sn"] / 60
else:
    df["KapamaSuresi_dk"] = np.nan

# ----------------------------------------------------------------------------
# 3) FİLTRELER (sol panel)
# ----------------------------------------------------------------------------
st.sidebar.markdown("### 🔍 Filtreler")
st.sidebar.caption(
    f"ℹ️ Tüm analizler yalnızca **mesai içi** verileri kapsar (Pzt-Cuma 06:30-18:30). "
    f"{mesai_disi_cikarilan:,} mesai dışı kayıt otomatik olarak dışlandı."
)

min_date, max_date = df[col_acilis].min().date(), df[col_acilis].max().date()
date_range = st.sidebar.date_input("Tarih aralığı", value=(min_date, max_date),
                                    min_value=min_date, max_value=max_date)

secilen_temsilciler = st.sidebar.multiselect("Temsilci seçin (boş = hepsi)",
                                              options=sorted(df[col_agent].dropna().unique()))

secilen_durumlar = st.sidebar.multiselect("Çağrı durumu (boş = hepsi)",
                                           options=sorted(df[col_durum].dropna().unique()))

mask = (df["Gun"] >= date_range[0]) & (df["Gun"] <= date_range[-1])
if secilen_temsilciler:
    mask &= df[col_agent].isin(secilen_temsilciler)
if secilen_durumlar:
    mask &= df[col_durum].isin(secilen_durumlar)

fdf = df[mask].copy()

if fdf.empty:
    st.warning("Seçilen filtrelere uyan veri bulunamadı.")
    st.stop()

kapali_fdf = fdf[fdf[col_durum] == "Kapalı"]
iptal_fdf = fdf[fdf[col_durum] == "İptal"]

# Anomali eşiği: ortalama + 2 standart sapma (tüm kapalı çağrılar üzerinden, filtre öncesi baz alınır)
_sure_ort_tum = kapali_fdf["KapamaSuresi_dk"].mean()
_sure_std_tum = kapali_fdf["KapamaSuresi_dk"].std()
ANOMALI_ESIK = _sure_ort_tum + 2 * _sure_std_tum
_anomali_sayisi_tum = (kapali_fdf["KapamaSuresi_dk"] > ANOMALI_ESIK).sum()

st.sidebar.markdown("### 🎯 Süre Hesaplama Ayarı")
anomali_haric = st.sidebar.checkbox(
    f"Anomali çağrıları süre ortalamalarından hariç tut ({_anomali_sayisi_tum} çağrı, eşik: {ANOMALI_ESIK:,.0f} dk üzeri)",
    value=False,
    help="İşaretlerseniz, süre ortalaması ve trend hesaplamaları anomali (aşırı uzun) çağrılar dahil edilmeden yapılır. "
         "Çağrı sayıları bundan etkilenmez, yalnızca süre ortalamaları etkilenir."
)

# Süre hesaplamalarında kullanılacak veri kümesi (anomali hariç tutulmuşsa ayrı)
if anomali_haric:
    kapali_fdf_sure = kapali_fdf[kapali_fdf["KapamaSuresi_dk"] <= ANOMALI_ESIK]
else:
    kapali_fdf_sure = kapali_fdf

# ============================================================================
# A) EN ÜST BAŞLIK: TOPLAM / AÇIK / KAPALI / İPTAL ÇAĞRI
# ============================================================================
toplam_cagri = len(fdf)
acik_cagri = (fdf[col_durum] == "Açık").sum()
kapali_cagri = (fdf[col_durum] == "Kapalı").sum()
iptal_cagri = (fdf[col_durum] == "İptal").sum()

a1, a2, a3, a4 = st.columns(4)
a1.metric("📞 Toplam Çağrı", f"{toplam_cagri:,}")
a2.metric("🔴 Açık Çağrı", f"{acik_cagri:,}", f"%{acik_cagri/toplam_cagri*100:,.1f}")
a3.metric("🟢 Kapalı Çağrı", f"{kapali_cagri:,}", f"%{kapali_cagri/toplam_cagri*100:,.1f}")
a4.metric("⚪ İptal Çağrı", f"{iptal_cagri:,}", f"%{iptal_cagri/toplam_cagri*100:,.1f}")
st.caption("ℹ️ Aşağıdaki tüm temsilci performans analizleri (çağrı sayısı, süre) yalnızca **Kapalı** çağrıları kapsar. İptaller ayrı bir bölümde değerlendirilir.")

st.markdown("---")

# ============================================================================
# B) EKİP ORTALAMA MESAİ İÇİ ÇAĞRI KAPAMA SÜRESİ
# ============================================================================
ort_sure_dk = kapali_fdf_sure["KapamaSuresi_dk"].mean()

def dk_to_saat_dk(x):
    if pd.isna(x):
        return "—"
    h = int(x // 60)
    m = int(x % 60)
    return f"{h} sa {m} dk"

st.subheader("⏱️ Ekip Ortalama Mesai İçi Çağrı Kapama Süresi")
st.metric("Ortalama Kapama Süresi", dk_to_saat_dk(ort_sure_dk))

st.markdown("---")

# ============================================================================
# C) KİŞİ BAZLI GÜNLÜK ÇAĞRI KAPATIM DETAYI (filtrelenebilir)
# ============================================================================
st.subheader("📅 Kişi Bazlı Günlük Çağrı Kapatım Detayı")

secilen_gun = st.date_input(
    "Detayını görmek istediğiniz günü seçin",
    value=max_date, min_value=min_date, max_value=max_date, key="gun_secim"
)

gun_durum_secim = st.multiselect(
    "Hangi çağrı durumlarını tabloda görmek istersiniz?",
    options=sorted(fdf[col_durum].dropna().unique()),
    default=["Kapalı", "Açık", "İptal"],
    key="gun_durum_filtresi"
)

gun_df_tum = fdf[fdf["Gun"] == secilen_gun]
gun_df = gun_df_tum[gun_df_tum[col_durum].isin(gun_durum_secim)] if gun_durum_secim else gun_df_tum

if gun_df.empty:
    st.info("Seçilen gün / durum kombinasyonunda veri bulunamadı.")
else:
    # Seçilen her durum için ayrı sayım ve (varsa) ortalama süre sütunu oluşturulur.
    gun_tablo = None
    for durum in gun_durum_secim:
        durum_df = gun_df[gun_df[col_durum] == durum]
        if durum_df.empty:
            continue
        # Kapalı durumu için süre hesabı, anomali hariç tutma ayarına uyar
        if durum == "Kapalı" and anomali_haric:
            durum_df_sure = durum_df[durum_df["KapamaSuresi_dk"] <= ANOMALI_ESIK]
        else:
            durum_df_sure = durum_df
        sayim = durum_df.groupby(col_agent).size().reset_index(name=f"{durum}_Sayi")
        sure = durum_df_sure.groupby(col_agent)["KapamaSuresi_dk"].mean().reset_index(name=f"{durum}_Sure_dk")
        durum_tablo = sayim.merge(sure, on=col_agent, how="left")
        gun_tablo = durum_tablo if gun_tablo is None else gun_tablo.merge(durum_tablo, on=col_agent, how="outer")

    if gun_tablo is None:
        st.info("Seçilen filtrelerle gösterilecek veri bulunamadı.")
    else:
        gosterim = gun_tablo.copy()
        gosterim[col_agent] = gosterim[col_agent]
        rename_map = {col_agent: "Temsilci"}
        for durum in gun_durum_secim:
            sayi_col, sure_col = f"{durum}_Sayi", f"{durum}_Sure_dk"
            if sayi_col in gosterim.columns:
                gosterim[sayi_col] = gosterim[sayi_col].fillna(0).astype(int)
                rename_map[sayi_col] = f"{durum} Çağrı"
            if sure_col in gosterim.columns:
                gosterim[sure_col] = gosterim[sure_col].apply(dk_to_saat_dk)
                rename_map[sure_col] = f"{durum} Ort. Süre"

        gosterim = gosterim.rename(columns=rename_map)
        siralama_kolonu = f"{gun_durum_secim[0]} Çağrı" if f"{gun_durum_secim[0]} Çağrı" in gosterim.columns else "Temsilci"
        gosterim = gosterim.sort_values(siralama_kolonu, ascending=False)

        st.dataframe(gosterim, width="stretch", hide_index=True)
        st.caption("Not: Süre ortalamaları yalnızca gerçek kapanış zamanı bulunan kayıtlar için hesaplanır (örn. Açık çağrılarda süre boş görünebilir).")

st.markdown("---")

# ============================================================================
# D) EKİP ORTALAMA VERİLERİ (günlük trend)
# ============================================================================
st.subheader("📈 Ekip Ortalama Verileri (Günlük Trend)")

gunluk = fdf.groupby("Gun").agg(
    Cagri_Sayisi=(col_agent, "count"),
).reset_index()
gunluk_kapama = kapali_fdf_sure.groupby("Gun").agg(
    Ort_Kapama_dk=("KapamaSuresi_dk", "mean"),
).reset_index()
gunluk = gunluk.merge(gunluk_kapama, on="Gun", how="left")

c1, c2 = st.columns(2)
with c1:
    fig1 = px.bar(gunluk, x="Gun", y="Cagri_Sayisi", title="Günlük Çağrı Sayısı",
                  color_discrete_sequence=[RENK_NOTR])
    st.plotly_chart(fig1, width="stretch")
with c2:
    fig2 = px.line(gunluk, x="Gun", y="Ort_Kapama_dk", markers=True,
                   title="Günlük Ortalama Kapatma Süresi (dk)",
                   color_discrete_sequence=[RENK_VURGU])
    st.plotly_chart(fig2, width="stretch")

st.markdown("---")

# ============================================================================
# E) GÜN VE SAATE GÖRE ORTALAMA ÇAĞRI YOĞUNLUĞU (ısı haritası)
# ============================================================================
st.subheader("🗓️ Gün ve Saate Göre Ortalama Çağrı Yoğunluğu")

isi_veri = fdf.groupby(["HaftaGunuTR", "Saat"]).size().reset_index(name="Cagri_Sayisi")
gun_sayisi = fdf.groupby("HaftaGunuTR")["Gun"].nunique()
isi_veri["Ortalama_Cagri"] = isi_veri.apply(
    lambda r: r["Cagri_Sayisi"] / gun_sayisi.get(r["HaftaGunuTR"], 1), axis=1
)

isi_pivot = isi_veri.pivot(index="HaftaGunuTR", columns="Saat", values="Ortalama_Cagri")
gun_sira_tr = [TR_GUN_AD[g] for g in TR_GUN_SIRA if TR_GUN_AD[g] in isi_pivot.index]
isi_pivot = isi_pivot.reindex(gun_sira_tr)

fig_heat = px.imshow(
    isi_pivot, aspect="auto", color_continuous_scale="Blues",
    labels=dict(x="Saat", y="Gün", color="Ort. Çağrı"),
    title="Hangi Gün ve Saatte Ortalama En Çok Çağrı Geliyor"
)
st.plotly_chart(fig_heat, width="stretch")

st.markdown("---")

# ============================================================================
# F) EN ÇOK / EN AZ ÇAĞRI KAPATILAN SAATLER
# ============================================================================
st.subheader("🕐 Mesai İçinde En Çok / En Az Çağrı Kapatılan Saatler")
st.caption("Bu analiz çağrının **kapandığı saate** (SonIslemTarihi) göre hesaplanır.")

saatlik_kapama_sayisi = kapali_fdf.groupby("KapanisSaat").size().reindex(range(7, 19), fill_value=0).reset_index(name="Kapatilan_Cagri")
saatlik_kapama_sayisi.columns = ["Saat", "Kapatilan_Cagri"]

max_saat = saatlik_kapama_sayisi.loc[saatlik_kapama_sayisi["Kapatilan_Cagri"].idxmax()]
min_saat = saatlik_kapama_sayisi.loc[saatlik_kapama_sayisi["Kapatilan_Cagri"].idxmin()]

c1, c2 = st.columns(2)
c1.metric("🔼 En Çok Çağrı Kapatılan Saat", f"{int(max_saat['Saat']):02d}:00", f"{int(max_saat['Kapatilan_Cagri'])} çağrı")
c2.metric("🔽 En Az Çağrı Kapatılan Saat", f"{int(min_saat['Saat']):02d}:00", f"{int(min_saat['Kapatilan_Cagri'])} çağrı")

renkler = [RENK_VURGU if s == max_saat["Saat"] else (RENK_ACIK if s == min_saat["Saat"] else RENK_NOTR)
           for s in saatlik_kapama_sayisi["Saat"]]
fig_saatlik = px.bar(saatlik_kapama_sayisi, x="Saat", y="Kapatilan_Cagri",
                     title="Saat Bazında Kapatılan Çağrı Sayısı")
fig_saatlik.update_traces(marker_color=renkler)
st.plotly_chart(fig_saatlik, width="stretch")

st.markdown("---")

# ============================================================================
# G) EN YÜKSEK / EN DÜŞÜK ÇAĞRI KAPAMA PERFORMANSI (gün içi saatlere göre)
# ============================================================================
st.subheader("⚡ Gün İçinde En Yüksek / En Düşük Çağrı Kapama Performansı")
st.caption("Performans = ortalama kapatma süresi; süre ne kadar kısaysa performans o kadar yüksektir. Kapandığı saate göre hesaplanır.")

saatlik_sure = kapali_fdf_sure.groupby("KapanisSaat")["KapamaSuresi_dk"].mean().reindex(range(7, 19)).reset_index()
saatlik_sure.columns = ["Saat", "Ort_Sure_dk"]
saatlik_sure_gecerli = saatlik_sure.dropna()

if not saatlik_sure_gecerli.empty:
    en_iyi_saat = saatlik_sure_gecerli.loc[saatlik_sure_gecerli["Ort_Sure_dk"].idxmin()]
    en_kotu_saat = saatlik_sure_gecerli.loc[saatlik_sure_gecerli["Ort_Sure_dk"].idxmax()]

    c1, c2 = st.columns(2)
    c1.metric("🏆 En Yüksek Performans (En Hızlı Saat)", f"{int(en_iyi_saat['Saat']):02d}:00",
              dk_to_saat_dk(en_iyi_saat["Ort_Sure_dk"]))
    c2.metric("🐢 En Düşük Performans (En Yavaş Saat)", f"{int(en_kotu_saat['Saat']):02d}:00",
              dk_to_saat_dk(en_kotu_saat["Ort_Sure_dk"]))

    renkler2 = [RENK_VURGU if s == en_iyi_saat["Saat"] else (RENK_ACIK if s == en_kotu_saat["Saat"] else RENK_NOTR)
                for s in saatlik_sure["Saat"]]
    fig_perf = px.bar(saatlik_sure, x="Saat", y="Ort_Sure_dk",
                       title="Saat Bazında Ortalama Kapatma Süresi (dk)")
    fig_perf.update_traces(marker_color=renkler2)
    st.plotly_chart(fig_perf, width="stretch")
else:
    st.info("Bu filtrelerle performans verisi hesaplanamadı.")

st.markdown("---")

# ============================================================================
# H) ANOMALİLER (ortalamanın belirgin üstünde kalan çağrılar)
# ============================================================================
st.subheader("🚨 Anomali Çağrılar")
st.caption(
    "Anomali kriteri: kapatma süresi, ekip ortalamasının 2 standart sapma üzerinde olan çağrılardır "
    "(yani normalin çok üstünde uzun süren çağrılar)."
)

esik = ANOMALI_ESIK

anomali_df = kapali_fdf[kapali_fdf["KapamaSuresi_dk"] > esik].copy()
anomali_df["Sure"] = anomali_df["KapamaSuresi_dk"].apply(dk_to_saat_dk)

gosterim_cols = []
rename_map = {}
if col_no:
    gosterim_cols.append(col_no); rename_map[col_no] = "Çağrı No"
gosterim_cols.append(col_agent); rename_map[col_agent] = "Temsilci"
if col_konu:
    gosterim_cols.append(col_konu); rename_map[col_konu] = "Çağrı Konusu"
gosterim_cols.append("Sure")

st.write(f"Eşik değer: **{dk_to_saat_dk(esik)}** üzeri — toplam **{len(anomali_df)}** anomali çağrı bulundu.")

if not anomali_df.empty:
    anomali_gosterim = anomali_df[gosterim_cols].rename(columns=rename_map)
    # Süreye göre büyükten küçüğe sırala (en çarpıcı anomaliler üstte)
    anomali_gosterim = anomali_gosterim.assign(_sure_dk=anomali_df["KapamaSuresi_dk"].values).sort_values(
        "_sure_dk", ascending=False
    ).drop(columns="_sure_dk")
    st.dataframe(anomali_gosterim, width="stretch", hide_index=True)
else:
    st.info("Bu filtrelerle anomali çağrı bulunamadı.")

st.markdown("---")

# ============================================================================
# I) ÇAĞRI KONULARINA GÖRE DAĞILIM
# ============================================================================
if col_konu:
    st.subheader("📋 Çağrı Konularına Göre En Çok Gelen Konular")

    konu_durum_secim = st.multiselect(
        "Hangi çağrı durumlarını dahil etmek istersiniz?",
        options=sorted(fdf[col_durum].dropna().unique()),
        default=["Kapalı"],
        key="konu_durum_filtresi"
    )

    konu_kaynak = fdf[fdf[col_durum].isin(konu_durum_secim)] if konu_durum_secim else fdf

    if konu_kaynak.empty:
        st.info("Seçilen durum(lar) için veri bulunamadı.")
    else:
        konu_dagilim = konu_kaynak[col_konu].value_counts().head(10).reset_index()
        konu_dagilim.columns = ["Çağrı Konusu", "Adet"]
        fig_konu = px.bar(konu_dagilim.sort_values("Adet"), x="Adet", y="Çağrı Konusu", orientation="h",
                           title="En Sık Gelen 10 Çağrı Konusu" + (
                               f" ({', '.join(konu_durum_secim)})" if konu_durum_secim else ""
                           ),
                           color_discrete_sequence=[RENK_NOTR])
        st.plotly_chart(fig_konu, width="stretch")

    st.markdown("---")

# ============================================================================
# J) TEMSİLCİ KARŞILAŞTIRMASI
# ============================================================================
st.subheader("🏆 Temsilci Karşılaştırması (Kapalı Çağrılara Göre)")

temsilci_ozet = kapali_fdf.groupby(col_agent).agg(Cagri_Sayisi=(col_agent, "count")).reset_index()
temsilci_kapama = kapali_fdf_sure.groupby(col_agent).agg(Ort_Kapama_dk=("KapamaSuresi_dk", "mean")).reset_index()
temsilci_ozet = temsilci_ozet.merge(temsilci_kapama, on=col_agent, how="left").sort_values("Cagri_Sayisi", ascending=False)

c1, c2 = st.columns(2)
with c1:
    fig3 = px.bar(temsilci_ozet, x=col_agent, y="Cagri_Sayisi", title="Temsilci Başına Kapattığı Çağrı Sayısı",
                  color_discrete_sequence=[RENK_NOTR])
    st.plotly_chart(fig3, width="stretch")
with c2:
    fig4 = px.bar(temsilci_ozet.sort_values("Ort_Kapama_dk"), x=col_agent, y="Ort_Kapama_dk",
                  title="Temsilci Başına Ortalama Kapatma Süresi (dk)",
                  color_discrete_sequence=[RENK_VURGU])
    st.plotly_chart(fig4, width="stretch")

st.markdown("**Detaylı Tablo**")
st.dataframe(temsilci_ozet.round(1), width="stretch", hide_index=True)

st.markdown("---")

# ============================================================================
# J2) İPTAL ÇAĞRILAR (ayrı değerlendirme)
# ============================================================================
st.subheader("⚪ İptal Çağrılar (Ayrı Değerlendirme)")
st.caption("İptal edilen çağrılar performans hesaplamalarına (çağrı sayısı, süre) dahil edilmez, burada ayrıca gösterilir.")

toplam_kapali_iptal = kapali_fdf.groupby(col_agent).size().reindex(sorted(fdf[col_agent].dropna().unique()), fill_value=0)
toplam_iptal = iptal_fdf.groupby(col_agent).size().reindex(sorted(fdf[col_agent].dropna().unique()), fill_value=0)

iptal_ozet = pd.DataFrame({
    col_agent: toplam_kapali_iptal.index,
    "Kapali_Cagri": toplam_kapali_iptal.values,
    "Iptal_Cagri": toplam_iptal.values,
})
iptal_ozet["Toplam"] = iptal_ozet["Kapali_Cagri"] + iptal_ozet["Iptal_Cagri"]
iptal_ozet["Iptal_Orani"] = (iptal_ozet["Iptal_Cagri"] / iptal_ozet["Toplam"].replace(0, np.nan) * 100).round(1)

c1, c2 = st.columns(2)
with c1:
    fig_iptal = px.bar(iptal_ozet.sort_values("Iptal_Cagri", ascending=False), x=col_agent, y="Iptal_Cagri",
                        title="Temsilci Başına İptal Edilen Çağrı Sayısı",
                        color_discrete_sequence=["#9e9e9e"])
    st.plotly_chart(fig_iptal, width="stretch")
with c2:
    fig_iptal_oran = px.bar(iptal_ozet.sort_values("Iptal_Orani", ascending=False), x=col_agent, y="Iptal_Orani",
                              title="Temsilci Başına İptal Oranı (%)",
                              color_discrete_sequence=["#9e9e9e"])
    st.plotly_chart(fig_iptal_oran, width="stretch")

iptal_gosterim = iptal_ozet.rename(columns={
    col_agent: "Temsilci", "Kapali_Cagri": "Kapalı Çağrı", "Iptal_Cagri": "İptal Çağrı",
    "Toplam": "Toplam (Kapalı+İptal)", "Iptal_Orani": "İptal Oranı (%)"
})
st.dataframe(iptal_gosterim, width="stretch", hide_index=True)

st.markdown("---")

# ============================================================================
# K) ÇAĞRI DURUMU DAĞILIMI (detay)
# ============================================================================
st.subheader("📊 Çağrı Durumu Dağılımı (Detay)")

c1, c2 = st.columns(2)
with c1:
    durum_dagilim = fdf[col_durum].value_counts().reset_index()
    durum_dagilim.columns = ["Durum", "Adet"]
    fig5 = px.pie(durum_dagilim, names="Durum", values="Adet", hole=0.4,
                  title="Genel Çağrı Durumu Dağılımı",
                  color="Durum", color_discrete_map={"Kapalı": RENK_KAPALI, "Açık": RENK_ACIK})
    st.plotly_chart(fig5, width="stretch")
with c2:
    if col_alt_durum:
        alt_durum_dagilim = fdf[col_alt_durum].value_counts().head(10).reset_index()
        alt_durum_dagilim.columns = ["Alt Durum", "Adet"]
        fig6 = px.bar(alt_durum_dagilim, x="Adet", y="Alt Durum", orientation="h",
                      title="En Sık Görülen Alt Durumlar (İlk 10)", color_discrete_sequence=[RENK_NOTR])
        st.plotly_chart(fig6, width="stretch")

st.markdown("**Temsilci Bazında Çağrı Durumu Kırılımı**")
capraz = pd.crosstab(fdf[col_agent], fdf[col_durum])
st.dataframe(capraz, width="stretch")

st.markdown("---")

# ============================================================================
# L) ÇAĞRI TİPİ DAĞILIMI
# ============================================================================
if col_tip:
    st.subheader("📋 Çağrı Tipi Dağılımı")
    tip_dagilim = fdf[col_tip].value_counts().reset_index()
    tip_dagilim.columns = ["Çağrı Tipi", "Adet"]
    fig7 = px.bar(tip_dagilim, x="Çağrı Tipi", y="Adet", title="Çağrı Tipine Göre Dağılım",
                  color_discrete_sequence=[RENK_NOTR])
    st.plotly_chart(fig7, width="stretch")
    st.markdown("---")

# ============================================================================
# M) HAM VERİ
# ============================================================================
with st.expander("📄 Ham veriyi göster"):
    st.dataframe(fdf, width="stretch")
