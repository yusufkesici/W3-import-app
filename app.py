# app.py
import re
import io
import pandas as pd
import numpy as np
import streamlit as st
from rapidfuzz import process, fuzz


# -----------------------------
# Senin fonksiyonların (kolon adlarına dokunmadan)
# -----------------------------
def norm(s):
    if pd.isna(s):
        return ""
    s = str(s).strip()
    s = re.sub(r"\s+", " ", s)
    s = s.casefold()
    s = s.replace("ı", "i").replace("İ", "i").replace("I", "i")
    return s


def KesintiMethod(df, calisanlarDF, score_cutoff=90):
    df = df.copy()
    calisanlarDF = calisanlarDF.copy()

    df["__ad_norm_df"] = df["ADI SOYADI"].apply(norm)
    calisanlarDF["__ad_norm_cal"] = calisanlarDF["Ad Soyad"].apply(norm)

    choices = calisanlarDF["__ad_norm_cal"].tolist()

    def best_match(x):
        if not x:
            return (None, None)
        m = process.extractOne(x, choices, scorer=fuzz.WRatio, score_cutoff=score_cutoff)
        return (None, None) if m is None else (m[0], m[1])

    df["__match_norm"], df["__match_score"] = zip(*df["__ad_norm_df"].map(best_match))

    out = df.merge(
        calisanlarDF,
        left_on="__match_norm",
        right_on="__ad_norm_cal",
        how="left",
        suffixes=("_df", "_calisan"),
    )

    out["__eslesti_mi"] = out["Ad Soyad"].notna()
    out.rename(columns={"__match_score": "SKOR"}, inplace=True)
    return out


def build_import_df(source_df, tip_id, tutar_col, ay, yil, surec_id):
    out = pd.DataFrame()
    out[0] = range(1, len(source_df) + 1)
    out[1] = tip_id
    out[2] = source_df["TC Kimlik No"]
    out[3] = source_df["Ad Soyad"]
    out[4] = source_df["İŞYERİ"]
    out[5] = source_df["Pozisyon"]
    out[6] = source_df[tutar_col]
    out[7] = ay
    out[8] = ay
    out[9] = yil
    out[10] = np.nan
    out[11] = surec_id

    out = out.rename(
        columns={
            0: "1-No(Zorunlu) : Satırların sıra nosunu belirtir.",
            1: "2-Ödenek/Kesinti Tipi(Zorunlu) : Yapılacak ödenek ya da kesintinin tipi belirtilmelidir. E-Hesap tanımlardan tanımlanan kesinti veya   ödenek tiplerini ID 'si yazılır.",
            2: "3-TC Kimlik No (Zorunlu) : İmport işlemi yapılacak çalışanın TC Kimlik No'su girilmelidir.",
            3: "4-Çalışan Ad-Soyad (Zorunlu) : İmport işlemi yapılacak çalışanın adı soyadı girilmelidir.",
            4: "5-Çalışan Şube(Zorunlu) : Çalışanın bağlı olduğu şubesi girilmelidir.",
            5: "6-Çalışan Pozisyon : Çalışanın pozisyonu girilmelidir.",
            6: "7-Tutar (Zorunlu) : Ödenek veya kesinti tutarı girilmelidir. Örn : 250.5",
            7: "8-Ay (Zorunlu) : Ödenek veya kesintinin uygulanacağı ay sayı olarak girilmelidir. Örn : 5",
            8: "9-Bitiş Ay (Zorunlu) : Ödenek veya kesintinin uygulanacağı ay sayı olarak girilmelidir. Örn : 5",
            9: "10-Yıl(Zorunlu) : Ödenek veya kesintinin uygulanacağı yıl sayı olarak girilmelidir. Örn : 2012",
            10: "11-Ücret Kartı ID (Birden fazla ücret kartı olan çalışanların hangi ücret kartına eklenmesi isteniyorsa o ücret kartının in_out_id'si girilmelidir .)",
            11: "12-Süreç : Süreç ID Girmelisiniz",
        }
    )
    return out


def to_excel_bytes(sheets: dict[str, pd.DataFrame]) -> bytes:
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        for sheet_name, df_ in sheets.items():
            df_.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    bio.seek(0)
    return bio.read()


def list_sheets(uploaded_file) -> list[str]:
    xls = pd.ExcelFile(uploaded_file)
    return xls.sheet_names


# -----------------------------
# UI
# -----------------------------
st.set_page_config(page_title="Workcube Ödenek/Kesinti İmport", layout="wide")
st.title("Workcube Ödenek / Kesinti İmport Arayüzü")

with st.sidebar:
    st.header("Parametreler")

    # AY boş gelsin diye selectbox kullandık
    AY = st.selectbox(
        "Ay",
        options=["Seçiniz", 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12],
        index=0
    )

    YIL = st.number_input("Yıl", min_value=2000, max_value=2100, value=2026, step=1)
    SUREC_ID = st.number_input("Süreç ID", min_value=0, value=366, step=1)

    st.subheader("Kesinti Tip ID’leri")
    KESINTI_ID = st.number_input("Avans (Kesinti) ID", min_value=0, value=7, step=1)   # AVANS.7
    ICRA_ID = st.number_input("İcra (Kesinti) ID", min_value=0, value=8, step=1)       # İCRA.8

    st.subheader("Ödenek Tip ID’leri")
    Harcirah_ID = st.number_input("Harcırah ID", min_value=0, value=3, step=1)         # HARCİRAH.3
    TATILMESAI_ID = st.number_input("Tatil Mesaisi ID", min_value=0, value=10, step=1) # TATİL MESAİ.10
    RAMAZAN_ID = st.number_input("Ramazan Yardımı ID", min_value=0, value=5, step=1)   # RAMAZAN.5
    YAKACAK_ID = st.number_input("Yakacak Yardımı ID", min_value=0, value=6, step=1)   # YAKACAK.6
    BAYRAM_ID = st.number_input("Bayram Yardımı ID", min_value=0, value=4, step=1)     # BAYRAM.4
    HAFTAICITATIL_ID = st.number_input("Hafta İçi Resmi Tatil ID", min_value=0, value=9, step=1)  # HAFTAİÇİRESMİ.9

    score_cutoff = st.slider("Eşleştirme Skor Eşiği", min_value=0, max_value=100, value=90)
    drop_last = st.checkbox("Son satırı at (iloc[:-1])", value=True)

st.markdown("### Dosyalar")
c1, c2 = st.columns(2)
with c1:
    luca_file = st.file_uploader("Luca Datas Excel (lucaDatas.xlsx)", type=["xlsx"])
with c2:
    calisan_file = st.file_uploader("Çalışanlar Excel (calisanlarExcel.xlsx)", type=["xlsx"])

luca_sheet = None
calisan_sheet = None
if luca_file is not None:
    luca_sheets = list_sheets(luca_file)
    luca_sheet = st.selectbox("Luca Excel Sheet seç", luca_sheets, index=0)
if calisan_file is not None:
    calisan_sheets = list_sheets(calisan_file)
    calisan_sheet = st.selectbox("Çalışanlar Excel Sheet seç", calisan_sheets, index=0)

header_row = st.number_input("Header satırı (0 = ilk satır)", min_value=0, value=0, step=1)

show_debug = st.checkbox("Debug: Kolonları ve ilk 5 satırı göster", value=False)

run = st.button("Çalıştır", type="primary", use_container_width=True)

if run:

    if AY == "Seçiniz":
        st.error("Lütfen AY seçiniz.")
        st.stop()
    AY = int(AY)

    if luca_file is None or calisan_file is None:
        st.error("İki dosyayı da yüklemelisin.")
        st.stop()

    try:
        df = pd.read_excel(luca_file, sheet_name=luca_sheet, header=header_row)
        calisanlarDF = pd.read_excel(calisan_file, sheet_name=calisan_sheet, header=header_row)
    except Exception as e:
        st.exception(e)
        st.stop()

    if show_debug:
        st.subheader("DEBUG - Luca kolonları")
        st.write(list(df.columns))
        st.dataframe(df.head(5), use_container_width=True)

        st.subheader("DEBUG - Çalışanlar kolonları")
        st.write(list(calisanlarDF.columns))
        st.dataframe(calisanlarDF.head(5), use_container_width=True)

    # -----------------------------
    # Kesintiler: Avans & İcra
    # -----------------------------
    kesinti_list = []

    if "AVANS" in df.columns:
        AvansKesinti = df[~df["AVANS"].isna()]
        if show_debug:
            st.write("AVANS dolu satır:", int(len(AvansKesinti)))

        AvansSonucDF = KesintiMethod(AvansKesinti, calisanlarDF, score_cutoff=score_cutoff)
        if drop_last and len(AvansSonucDF) > 1:
            AvansSonucDF = AvansSonucDF.iloc[:-1]

        nihaiAvans = build_import_df(AvansSonucDF, KESINTI_ID, "AVANS", AY, YIL, SUREC_ID)
        kesinti_list.append(("Avans", nihaiAvans))

    if "İCRA" in df.columns:
        IcraKesinti = df[~df["İCRA"].isna()]
        if show_debug:
            st.write("İCRA dolu satır:", int(len(IcraKesinti)))

        IcraSonucDF = KesintiMethod(IcraKesinti, calisanlarDF, score_cutoff=score_cutoff)
        if drop_last and len(IcraSonucDF) > 1:
            IcraSonucDF = IcraSonucDF.iloc[:-1]

        nihaiIcra = build_import_df(IcraSonucDF, ICRA_ID, "İCRA", AY, YIL, SUREC_ID)
        kesinti_list.append(("İcra", nihaiIcra))

    if kesinti_list:
        birlesikKesinti = pd.concat([x[1] for x in kesinti_list], ignore_index=True)
        if len(birlesikKesinti) > 0:
            birlesikKesinti.iloc[:, 0] = range(1, len(birlesikKesinti) + 1)
    else:
        birlesikKesinti = pd.DataFrame()

    # -----------------------------
    # Ödenekler
    # -----------------------------
    odenek_list = []

    if "HARCİRAH" in df.columns:
        HarcirahOdenek = df[~df["HARCİRAH"].isna()]
        if show_debug:
            st.write("HARCİRAH dolu satır:", int(len(HarcirahOdenek)))

        HarcSonuc = KesintiMethod(HarcirahOdenek, calisanlarDF, score_cutoff=score_cutoff)
        if drop_last and len(HarcSonuc) > 1:
            HarcSonuc = HarcSonuc.iloc[:-1]

        nihai = build_import_df(HarcSonuc, Harcirah_ID, "HARCİRAH", AY, YIL, SUREC_ID)
        odenek_list.append(("Harcirah", nihai))

    if "TATİL MESAİSİ" in df.columns:
        TatilMesai = df[~df["TATİL MESAİSİ"].isna()]
        if show_debug:
            st.write("TATİL MESAİSİ dolu satır:", int(len(TatilMesai)))

        TatilSonuc = KesintiMethod(TatilMesai, calisanlarDF, score_cutoff=score_cutoff)
        if drop_last and len(TatilSonuc) > 1:
            TatilSonuc = TatilSonuc.iloc[:-1]

        nihai = build_import_df(TatilSonuc, TATILMESAI_ID, "TATİL MESAİSİ", AY, YIL, SUREC_ID)
        odenek_list.append(("TatilMesaisi", nihai))

    if "RAMAZAN YARDIMI" in df.columns:
        Ramazan = df[~df["RAMAZAN YARDIMI"].isna()]
        if show_debug:
            st.write("RAMAZAN YARDIMI dolu satır:", int(len(Ramazan)))

        RamSonuc = KesintiMethod(Ramazan, calisanlarDF, score_cutoff=score_cutoff)
        if drop_last and len(RamSonuc) > 1:
            RamSonuc = RamSonuc.iloc[:-1]

        nihai = build_import_df(RamSonuc, RAMAZAN_ID, "RAMAZAN YARDIMI", AY, YIL, SUREC_ID)
        odenek_list.append(("Ramazan", nihai))

    if "YAKACAK YARDIMI" in df.columns:
        Yakacak = df[~df["YAKACAK YARDIMI"].isna()]
        if show_debug:
            st.write("YAKACAK YARDIMI dolu satır:", int(len(Yakacak)))

        YakSonuc = KesintiMethod(Yakacak, calisanlarDF, score_cutoff=score_cutoff)
        if drop_last and len(YakSonuc) > 1:
            YakSonuc = YakSonuc.iloc[:-1]

        nihai = build_import_df(YakSonuc, YAKACAK_ID, "YAKACAK YARDIMI", AY, YIL, SUREC_ID)
        odenek_list.append(("Yakacak", nihai))

    if "BAYRAM YARDIMI" in df.columns:
        Bayram = df[~df["BAYRAM YARDIMI"].isna()]
        if show_debug:
            st.write("BAYRAM YARDIMI dolu satır:", int(len(Bayram)))

        BaySonuc = KesintiMethod(Bayram, calisanlarDF, score_cutoff=score_cutoff)
        if drop_last and len(BaySonuc) > 1:
            BaySonuc = BaySonuc.iloc[:-1]

        nihai = build_import_df(BaySonuc, BAYRAM_ID, "BAYRAM YARDIMI", AY, YIL, SUREC_ID)
        odenek_list.append(("Bayram", nihai))

    if "HAFTAİÇİ RESMİ" in df.columns:
        Haftaiçi = df[~df["HAFTAİÇİ RESMİ"].isna()]
        if show_debug:
            st.write("HAFTAİÇİ RESMİ dolu satır:", int(len(Haftaİçi)))

        HafSonuc = KesintiMethod(Haftaiçi, calisanlarDF, score_cutoff=score_cutoff)
        if drop_last and len(HafSonuc) > 1:
            HafSonuc = HafSonuc.iloc[:-1]

        nihai = build_import_df(HafSonuc, HAFTAICITATIL_ID, "HAFTAİÇİ RESMİ", AY, YIL, SUREC_ID)
        odenek_list.append(("HaftaiçiResmi", nihai))

    if odenek_list:
        birlesikOdenek = pd.concat([x[1] for x in odenek_list], ignore_index=True)
        if len(birlesikOdenek) > 0:
            birlesikOdenek.iloc[:, 0] = range(1, len(birlesikOdenek) + 1)
    else:
        birlesikOdenek = pd.DataFrame()

    # -----------------------------
    # Ön izleme
    # -----------------------------
    st.success("Hesaplama bitti.")

    st.markdown("## Ön İzleme")
    p1, p2 = st.columns(2)
    with p1:
        st.subheader("Kesinti Birleşik")
        st.dataframe(birlesikKesinti, use_container_width=True, height=350)
    with p2:
        st.subheader("Ödenek Birleşik")
        st.dataframe(birlesikOdenek, use_container_width=True, height=350)

    # -----------------------------
    # İndirme
    # -----------------------------
    st.markdown("## Çıktı İndir")
    output_bytes = to_excel_bytes(
        {
            "Kesinti_Birlesik": birlesikKesinti,
            "Odenek_Birlesik": birlesikOdenek,
        }
    )

    st.download_button(
        label="Excel indir (Kesinti + Ödenek)",
        data=output_bytes,
        file_name=f"luca_import_{YIL}_{AY:02d}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
