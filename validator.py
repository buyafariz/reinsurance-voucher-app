import pandas as pd
import numpy as np


# Admin
REQUIRED_COLUMNS_INWARD = [
    "trans category",
    "policy category",
    "certificate no",
    "insured full name",
    "gender",
    "main pol no",
    "main policy",
    "pol holder no",
    "policy holder",
    "birth date",
    "age at",
    "issue date",
    "term year",
    "term month",
    "expired date",
    "medical",
    "smoker",
    "k.o.b code",
    "ced product code",
    "ced coverage code",
    "ccy code",
    "sum insured",
    "sum at risk",
    "reins sum insured",
    "reins sum at risk",
    "pay period type",
    "ced em rate",
    "ced er rate",
    "reins total premium",
    "reins total comm",
    "reins tabarru",
    "reins ujrah",
    "reins nett premium",
    "valuation date",
    "cby",
    "cbm",
    "cob",
    "voucher id",
    "references no"
]

# Admin
REQUIRED_COLUMNS_OUTWARD = [
    "retro type",
    "acc with name",
    "policy category",
    "kob code",
    "main pol no",
    "main policy",
    "pol holder no",
    "policy holder",
    "certificate no",
    "insured full name",
    "birth date",
    "gender",
    "issue date",
    "age at",
    "issue date",
    "term year",
    "term month",
    "expired date",
    "smoker",
    "medical",
    "ced product code",
    "ced coverage code",
    "life risk detail",
    "ccy code",
    "sum insured",
    "sum at risk",
    "reins sum insured",
    "reins sum at risk",
    "retro sum insured",
    "retro sum at risk",
    "inw pay period type",
    "out pay period type",
    "retro total premium",
    "retro total comm",
    "retro tabarru",
    "retro ujrah",
    "retro overriding",
    "retro nett premium",
    "valuation date",
    "inw vouc id",
    "retro type",
    "cob",
    "references no"
]

# Claim
REQUIRED_COLUMNS_CLAIM_INWARD = [
    "bookyear",
    "bookmonth",
    "cedbookyear",
    "cedbookmonth",
    "company name",
    "policy holder no",
    "policy holder",
    "certificate no",
    "insured name",
    "birth date",
    "age",
    "gender",
    "sum insured idr",
    "sum reinsured idr",
    "medicalcategory",
    "product",
    "coverage code",
    "classofbusiness",
    "payperiodtype",
    "issue date",
    "term year",
    "term month",
    "end date policy",
    "claim date",
    "claim register date",
    "payment date",
    "currency",
    "exchangerate",
    "amount of claim idr",
    "reins claim idr",
    "marein share idr",
    "cause of claim",
    "voucher id",
    "references no"
]

# Claim
REQUIRED_COLUMNS_CLAIM_OUTWARD = [
    "cedant name",
    "main pol no",
    "main policy",
    "pol holder no",
    "policy holder",
    "certificate no",
    "insured name",
    "birth date",
    "age",
    "gender",
    "ced product code",
    "ced coverage code",
    "life risk detail",
    "cob detail",
    "issue date",
    "term year",
    "term month",
    "kob code",
    "smoker",
    "medical",
    "claim date",
    "cause of claim",
    "inw book year",
    "inw book month",
    "ced book year",
    "ced book month",
    "curr",
    "reins claim",
    "your share",
    "reinsurer name",
    "voucher id",
    "voucher desc",
    "method of payment",
    "inw pay period type",
]

# Admin
DATE_COLUMNS = [
    "birth date", 
    "issue date",
    # "ri period from",
    # "ri period until",
    "valuation date"
]

# Claim
DATE_COLUMNS_CLAIM_INWARD = [
    "birth date", 
    "issue date",
    "end date policy",
    "claim date"
]

DATE_COLUMNS_CLAIM_OUTWARD = [
    "birth date", 
    "issue date",
    "claim date"
]

# Admin
NUMERIC_COLUMNS_INWARD = [
    "sum insured", 
    "sum at risk",
    "reins sum insured",
    "reins sum at risk",
    "reins total premium",
    "reins total comm",
    "reins tabarru",
    "reins ujrah",
    "reins nett premium"
]

NUMERIC_COLUMNS_OUTWARD = [
    "sum insured", 
    "sum at risk",
    "reins sum insured",
    "reins sum at risk",
    "retro sum insured",
    "retro sum at risk",
    "retro total premium",
    "retro total comm",
    "retro tabarru",
    "retro ujrah",
    "retro overriding",
    "retro nett premium"
]

#Claim
NUMERIC_COLUMNS_CLAIM_INWARD = [
    "sum insured idr",
    "sum reinsured idr",
    "amount of claim idr",
    "reins claim idr",
    "marein share idr"
]

NUMERIC_COLUMNS_CLAIM_OUTWARD = [
    "reins claim",
    "your share"
]

# Admin
INTEGER_COLUMNS = [
    "age at", 
    "term year",
    "term month"
]

# Claim
INTEGER_COLUMNS_CLAIM_INWARD = [
    "term year", 
    "term month",
    "bookyear", 
    "bookmonth",
    "cedbookyear",
    "cedbookmonth",
    "age"
]

INTEGER_COLUMNS_CLAIM_OUTWARD = [
    "term year", 
    "term month",
    "inw book year", 
    "inw book month",
    "ced book year",
    "ced book month",
    "age"
]


def validate_voucher(df, department: str, biz_type: str, reins_type:str):

    def clean_numeric_id(series: pd.Series) -> pd.Series:
        s = series.astype(str).str.strip()
        s = s.str.replace(r"[Rr][Pp]\.?\s*", "", regex=True)   # buang "Rp"
        s = s.str.replace(r"[^\d,.\-]", "", regex=True)         # sisakan digit, koma, titik, minus
        # Format Indonesia: titik = ribuan, koma = desimal
        s = s.str.replace(r"\.(?=\d{3}(?:\D|$))", "", regex=True)  # hapus titik ribuan
        s = s.str.replace(",", ".", regex=False)                    # koma desimal -> titik
        s = s.replace("", None)
        return pd.to_numeric(s, errors="coerce")

    for col in NUMERIC_COLUMNS_INWARD:
        if col in df.columns:
            if df[col].dtype == "object":
                df[col] = clean_numeric_id(df[col])
            else:
                df[col] = pd.to_numeric(df[col], errors="coerce")

    errors = []

    def check_column(col: str, label: str, allowed: set | None = None):
        if col not in df.columns:
            errors.append(f"Tambahkan kolom {label}")
            return

        series = df[col].fillna("").astype(str).str.strip()
        if (series == "").any():
            errors.append(f"{label} tidak boleh kosong")

        if allowed:
            invalid = set(series[series != ""].unique()) - allowed
            if invalid:
                errors.append(
                    f"{label} harus bernilai salah satu dari: {', '.join(sorted(allowed))} "
                    f"(ditemukan: {', '.join(sorted(invalid))})"
                )

    # =========================
    # NORMALISASI KOLOM
    # =========================
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(r"\s+", " ", regex=True)
    )

    biz_type = str(biz_type).strip()
    allowed = ["Kontribusi", "Claim", "Refund", "Alteration", "Retur", "Revise", "Batal", "Cancel"]

    if biz_type not in allowed:
        errors.append("BUSINESS TYPE harus bernilai salah satu dari")

    # =========================
    # 1. KOLOM WAJIB
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            missing_cols = set(REQUIRED_COLUMNS_INWARD) - set(df.columns)
            if missing_cols:
                errors.append(f"Kolom tidak ditemukan: {sorted(col.title() for col in missing_cols)}")

        elif department == "CLAIM":
            missing_cols = set(REQUIRED_COLUMNS_CLAIM_INWARD) - set(df.columns)
            if missing_cols:
                errors.append(f"Kolom tidak ditemukan: {sorted(col.title() for col in missing_cols)}")
  
            
    elif reins_type == "OUTWARD":
        if department in "ADMIN":
            missing_cols = set(REQUIRED_COLUMNS_OUTWARD) - set(df.columns)
            if missing_cols:
                errors.append(f"Kolom tidak ditemukan: {sorted(col.title() for col in missing_cols)}")


        elif department == "CLAIM":
            missing_cols = set(REQUIRED_COLUMNS_CLAIM_OUTWARD) - set(df.columns)
            if missing_cols:
                errors.append(f"Kolom tidak ditemukan: {sorted(col.title() for col in missing_cols)}")


    # =========================
    # 2. DATE VALIDATION
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            for col in DATE_COLUMNS:
                converted = pd.to_datetime(df[col], errors="coerce")
                if converted.isna().any():
                    errors.append(f"Kolom {col} harus bertipe tanggal (date)")
                df[col] = converted

        elif department == "CLAIM":
            for col in DATE_COLUMNS_CLAIM_INWARD:
                converted = pd.to_datetime(df[col], errors="coerce")
                if converted.isna().any():
                    errors.append(f"Kolom {col} harus bertipe tanggal (date)")
                df[col] = converted
        
    if reins_type == "OUTWARD":
        if department in "ADMIN":
            for col in DATE_COLUMNS:
                # 🔹 CEK DULU ADA ATAU TIDAK
                if col not in df.columns:
                    errors.append(f"Kolom {col} tidak ditemukan di file")
                    continue
                converted = pd.to_datetime(df[col], errors="coerce")
                
                if converted.isna().any():
                    errors.append(f"Kolom {col} harus bertipe tanggal (date)")
                df[col] = converted

        elif department in "CLAIM":
            for col in DATE_COLUMNS_CLAIM_OUTWARD:
                converted = pd.to_datetime(df[col], errors="coerce")
                if converted.isna().any():
                    errors.append(f"Kolom {col} harus bertipe tanggal (date)")
                df[col] = converted

    # =========================
    # 3. NUMERIC VALIDATION (BY BUSINESS EVENT)
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
        
            for col in NUMERIC_COLUMNS_INWARD:

                # 🔹 CEK DULU ADA ATAU TIDAK
                if col not in df.columns:
                    errors.append(f"Kolom {col} tidak ditemukan di file")
                    continue

                numeric = pd.to_numeric(df[col], errors="coerce")

                if numeric.isna().any():
                    errors.append(f"Kolom {col} harus numerik")
                    continue

                # 🔹 Kontribusi → tidak boleh negatif
                if biz_type == "Kontribusi":
                    if (numeric < 0).any():
                        errors.append(
                            f"Kolom {col} tidak boleh bernilai negatif ({biz_type})"
                        )

                # # 🔹 Refund, Retur, Batal → harus negatif
                # if biz_type in ["Refund", "Retur", "Batal", "Cancel"]:
                #     if col in [
                #         "reins total premium",
                #         "reins total comm",
                #         "reins tabarru",
                #         "reins ujrah",
                #         "reins nett premium"
                #     ]:
                #         if (numeric > 0).any():
                #             errors.append(
                #                 f"Kolom {col} harus bernilai negatif ({biz_type})"
                #             )

                df[col] = numeric


        if department in "CLAIM":
            for col in NUMERIC_COLUMNS_CLAIM_INWARD:
                numeric = pd.to_numeric(df[col], errors="coerce")

                if numeric.isna().any():
                    errors.append(f"Kolom {col} harus numerik")
                    continue

                # 🔹 Kontribusi → tidak boleh negatif
                if biz_type == "Claim":
                    if (numeric < 0).any():
                        errors.append(
                            f"Kolom {col} tidak boleh bernilai negatif ({biz_type})"
                        )

                # 🔹 Refund, Retur, Batal → harus negatif
                if biz_type in ["Refund", "Retur", "Batal", "Cancel"]:
                    if col in [
                        "reins claim idr",
                        "marein share idr",
                    ]:
                        if (numeric > 0).any():
                            errors.append(
                                f"Kolom {col} harus bernilai negatif ({biz_type})"
                            )
        
                df[col] = numeric

    elif reins_type == "OUTWARD":
        if department in "ADMIN":
    
            for col in NUMERIC_COLUMNS_OUTWARD:

                # 🔹 CEK DULU ADA ATAU TIDAK
                if col not in df.columns:
                    errors.append(f"Kolom {col} tidak ditemukan di file")
                    continue

                numeric = pd.to_numeric(df[col], errors="coerce")

                if numeric.isna().any():
                    errors.append(f"Kolom {col} harus numerik")
                    continue

                # 🔹 Kontribusi → tidak boleh negatif
                if biz_type == "Kontribusi":
                    if (numeric < 0).any():
                        errors.append(
                            f"Kolom {col} tidak boleh bernilai negatif ({biz_type})"
                        )

                # 🔹 Refund, Retur, Batal → harus negatif
                if biz_type in ["Refund", "Retur", "Batal", "Cancel"]:
                    if col in [
                        "retro total premium",
                        "retro total comm",
                        "retro tabarru",
                        "retro ujrah",
                        "retro overriding",
                        "retro nett premium"
                    ]:
                        if (numeric > 0).any():
                            errors.append(
                                f"Kolom {col} harus bernilai negatif ({biz_type})"
                            )

                df[col] = numeric


        elif department in "CLAIM":
            for col in NUMERIC_COLUMNS_CLAIM_OUTWARD:
                numeric = pd.to_numeric(df[col], errors="coerce")

                if numeric.isna().any():
                    errors.append(f"Kolom {col} harus numerik")
                    continue

                # 🔹 Kontribusi → tidak boleh negatif
                if department in "CLAIM":
                    if biz_type not in ["Refund", "Retur", "Batal", "Cancel"]:
                        if (numeric < 0).any():
                            errors.append(
                                f"Kolom {col} tidak boleh bernilai negatif ({biz_type})"
                            )

                    elif biz_type in ["Refund", "Retur", "Batal", "Cancel"]:
                        if (numeric > 0).any():
                            errors.append(
                                f"Kolom {col} tidak boleh bernilai positif ({biz_type})"
                            )
            
                df[col] = numeric


    # =========================
    # 4. GENDER
    # =========================

    gender_clean = (
        df["gender"]
        .astype("string")
        .str.replace("\xa0", " ", regex=False)
        .str.strip()
        .str.upper()
    )

    if not gender_clean.isin(["M", "F", "U"]).all():
        errors.append("Kolom gender hanya boleh M, F, atau U")

    # =========================
    # 5. INTEGER >= 0 (AGE AT, TERM)
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            for col in INTEGER_COLUMNS:
                numeric = pd.to_numeric(df[col], errors="coerce")

                if numeric.isna().any():
                    errors.append(f"Kolom {col} harus berupa angka integer ≥ 0")
                    continue

                if not (numeric % 1 == 0).all():
                    errors.append(f"Kolom {col} tidak boleh mengandung desimal")
                    continue

                if (numeric < 0).any():
                    errors.append(f"Kolom {col} harus ≥ 0")
                    continue

                # ✅ AMAN untuk casting
                df[col] = numeric.astype("Int64")

        elif department in "CLAIM":
            for col in INTEGER_COLUMNS_CLAIM_INWARD:
                numeric = pd.to_numeric(df[col], errors="coerce")

                if numeric.isna().any():
                    errors.append(f"Kolom {col} harus berupa angka integer ≥ 0")
                    continue

                if not (numeric % 1 == 0).all():
                    errors.append(f"Kolom {col} tidak boleh mengandung desimal")
                    continue

                if (numeric < 0).any():
                    errors.append(f"Kolom {col} harus ≥ 0")
                    continue

                # ✅ AMAN untuk casting
                df[col] = numeric.astype("Int64")


    elif reins_type == "OUTWARD":
        if department in "ADMIN":
            for col in INTEGER_COLUMNS:
                numeric = pd.to_numeric(df[col], errors="coerce")

                if numeric.isna().any():
                    errors.append(f"Kolom {col} harus berupa angka integer ≥ 0")
                    continue

                if not (numeric % 1 == 0).all():
                    errors.append(f"Kolom {col} tidak boleh mengandung desimal")
                    continue

                if (numeric < 0).any():
                    errors.append(f"Kolom {col} harus ≥ 0")
                    continue

                # ✅ AMAN untuk casting
                df[col] = numeric.astype("Int64")

        elif department in "CLAIM":
            for col in INTEGER_COLUMNS_CLAIM_OUTWARD:
                numeric = pd.to_numeric(df[col], errors="coerce")

                if numeric.isna().any():
                    errors.append(f"Kolom {col} harus berupa angka integer ≥ 0")
                    continue

                if not (numeric % 1 == 0).all():
                    errors.append(f"Kolom {col} tidak boleh mengandung desimal")
                    continue

                if (numeric < 0).any():
                    errors.append(f"Kolom {col} harus ≥ 0")
                    continue

                # ✅ AMAN untuk casting
                df[col] = numeric.astype("Int64")

    # =========================
    # 6. TERM YEAR & TERM MONTH
    # =========================
    # both_zero = (df["term year"] == 0) & (df["term month"] == 0)
    # if both_zero.any():
    #     errors.append("term year dan term month tidak boleh keduanya bernilai 0")

    # =========================
    # 7. MEDICAL (M / N)
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            df["medical"] = df["medical"].astype(str).str.strip().str.upper()

            if not df["medical"].isin(["M", "N"]).all():
                errors.append("Kolom medical hanya boleh bernilai M atau N")

        elif department in "CLAIM":
            df["medicalcategory"] = df["medicalcategory"].astype(str).str.strip().str.upper()

            if not df["medicalcategory"].isin(["M", "N"]).all():
                errors.append("Kolom medical hanya boleh bernilai M atau N")

    elif reins_type == "OUTWARD":
        if department in "ADMIN":
            df["medical"] = df["medical"].astype(str).str.strip().str.upper()

            if not df["medical"].isin(["M", "N"]).all():
                errors.append("Kolom medical hanya boleh bernilai M atau N")

        elif department in "CLAIM":
            df["medical"] = df["medical"].astype(str).str.strip().str.upper()

            if not df["medical"].isin(["M", "N"]).all():
                errors.append("Kolom medical hanya boleh bernilai M atau N")

    # =========================
    # 7. SMOKER (S / N)
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            if "smoker" not in df.columns:
                errors.append("Tambahkan kolom Smoker")
            else:
                df["smoker"] = df["smoker"].astype(str).str.strip().str.upper()

                if not df["smoker"].isin(["S", "N"]).all():
                    errors.append("Kolom smoker hanya boleh bernilai S atau N")

        # elif department in "CLAIM":
        #     df["medicalcategory"] = df["medicalcategory"].astype(str).str.strip().str.upper()

        #     if not df["medicalcategory"].isin(["M", "N"]).all():
        #         errors.append("Kolom medical hanya boleh bernilai M atau N")

    # elif reins_type == "OUTWARD":
    #     if department in "ADMIN":
    #         df["medical"] = df["medical"].astype(str).str.strip().str.upper()

    #         if not df["medical"].isin(["M", "N"]).all():
    #             errors.append("Kolom medical hanya boleh bernilai M atau N")

    #     elif department in "CLAIM":
    #         df["medical"] = df["medical"].astype(str).str.strip().str.upper()

    #         if not df["medical"].isin(["M", "N"]).all():
    #             errors.append("Kolom medical hanya boleh bernilai M atau N")


    # =========================
    # 8. CCY CODE (3 HURUF)
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            if not df["ccy code"].str.match(r"^[A-Z]{3}$").all():
                errors.append("ccy code harus 3 huruf kapital (contoh: IDR, USD)")

        elif department in "CLAIM":
            if not df["currency"].str.match(r"^[A-Z]{3}$").all():
                errors.append("Currency harus 3 huruf kapital (contoh: IDR, USD)")

    elif reins_type == "OUTWARD":
        if department in "ADMIN":
            if not df["ccy code"].str.match(r"^[A-Z]{3}$").all():
                errors.append("ccy code harus 3 huruf kapital (contoh: IDR, USD)")

        elif department in "CLAIM":
            if not df["curr"].str.match(r"^[A-Z]{3}$").all():
                errors.append("Currency harus 3 huruf kapital (contoh: IDR, USD)")

    # =========================
    # 9. EXPIRED DATE > ISSUE DATE
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            if not (df["expired date"] > df["issue date"]).all():
                errors.append("expired date harus lebih besar dari issue date")

        elif department in "CLAIM":
            if not (df["end date policy"] > df["issue date"]).all():
                errors.append("end date policy harus lebih besar dari issue date")      

    # elif reins_type == "OUTWARD":
    #     if department in "ADMIN":
    #         if not (df["ri period until"] > df["issue date"]).all():
    #             errors.append("ri period until harus lebih besar dari issue date")

        # elif department in "CLAIM":
        #     if not (df["end date policy"] > df["issue date"]).all():
        #         errors.append("end date policy harus lebih besar dari issue date")      


    # =========================
    # 10. REINS VS ORIGINAL LIMIT
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            if not (df["reins sum insured"] <= df["sum insured"]).all():
                errors.append("reins sum insured tidak boleh lebih besar dari sum insured")

            if not (df["reins sum at risk"] <= df["sum at risk"]).all():
                errors.append("reins sum at risk tidak boleh lebih besar dari sum at risk")

            if not (df["sum at risk"] <= df["sum insured"]).all():
                errors.append("sum at risk tidak boleh lebih besar dari sum insured")

            if not (df["reins sum at risk"] <= df["reins sum insured"]).all():
                errors.append("reins sum at risk tidak boleh lebih besar dari reins sum insured")

        elif department in "CLAIM":
            if biz_type not in ["Refund", "Retur", "Batal", "Cancel"]:
                if not (df["sum insured idr"] >= df["sum reinsured idr"]).all():
                    errors.append("sum reinsured idr tidak boleh lebih besar dari sum insured idr")

                if not (df["amount of claim idr"] >= df["reins claim idr"]).all():
                    errors.append("reins claim idr tidak boleh lebih besar dari amount of claim idr")

                if not (df["amount of claim idr"] >= df["marein share idr"]).all():
                    errors.append("marein share idr tidak boleh lebih besar dari amount of claim idr")

            else:
                if not (df["sum insured idr"] >= df["sum reinsured idr"]).all():
                    errors.append("sum reinsured idr tidak boleh lebih kecil dari sum insured idr")

                if not (df["amount of claim idr"] <= df["reins claim idr"]).all():
                    errors.append("reins claim idr tidak boleh lebih kecil dari amount of claim idr")

                if not (df["amount of claim idr"] <= df["marein share idr"]).all():
                    errors.append("marein share idr tidak boleh lebih kecil dari amount of claim idr")

    if reins_type == "OUTWARD":
        if department in "ADMIN":
            if not (df["reins sum insured"] <= df["sum insured"]).all():
                errors.append("reins sum insured tidak boleh lebih besar dari sum insured")

            if not (df["retro sum insured"] <= df["reins sum insured"]).all():
                errors.append("retro sum insured tidak boleh lebih besar dari reins sum insured")

            if not (df["reins sum at risk"] <= df["sum at risk"]).all():
                errors.append("reins sum at risk tidak boleh lebih besar dari sum at risk")

            # if not (df["retro sum at risk"] <= df["reins sum at risk"]).all():
            #     errors.append("retro sum at risk tidak boleh lebih besar dari reins sum at risk")

        elif department in "CLAIM":
            if biz_type not in ["Refund", "Retur", "Batal", "Cancel"]:
                if not (df["reins claim"] >= df["your share"]).all():
                    errors.append("your share tidak boleh lebih besar dari reins claim")
            else:
                if not (df["reins claim"] <= df["your share"]).all():
                    errors.append("your share tidak boleh lebih kecil dari reins claim")


    # =========================
    # 11. FINANCIAL CONSISTENCY (TOLERANSI)
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            diff_nett = (
                df["reins total premium"]
                - df["reins total comm"]
                - df["reins nett premium"]
            ).abs()

            if not (diff_nett < 0.01).all():
                errors.append("reins nett premium ≠ total premium - total comm")

            diff_tab = (
                df["reins tabarru"]
                + df["reins ujrah"]
                - df["reins total premium"]
                + df["reins total comm"]
            ).abs()

            mask_fail = diff_tab >= 0.01
            if mask_fail.any():
                bad_rows = df.loc[mask_fail, [
                    "certificate no", "reins tabarru", "reins ujrah",
                    "reins total comm", "reins nett premium"
                ]]
                errors.append(
                    f"tabarru + ujrah ≠ nett premium + total comm pada {mask_fail.sum()} baris: "
                    + ", ".join(bad_rows["certificate no"].astype(str).tolist()[:5])
                )

    elif reins_type == "OUTWARD":
        if department in "ADMIN":
            diff_nett = (
                df["retro total premium"]
                - df["retro total comm"]
                - df["retro overriding"]
                - df["retro nett premium"]
            ).abs()

            if not (diff_nett < 0.01).all():
                errors.append("retro nett premium ≠ (total premium - total comm - overriding)")

            # diff_tab = (
            #     df["retro tabarru"]
            #     + df["retro ujrah"]
            #     - df["retro nett premium"]
            # ).abs()

            # if not (diff_tab < 0.01).all():
            #     errors.append("tabarru + ujrah ≠ retro nett premium")

    # =========================
    # 12. KOB Code, Pay Period Type, COB
    # =========================
    if reins_type == "INWARD":
        if department in "ADMIN":
            # Ced EM Rate
            if "ced em rate" not in df.columns:
                errors.append("Tambahkan kolom Ced EM Rate")
            else:
                em_rate = (df["ced em rate"].fillna("").astype(str).str.strip())
                if (em_rate == "").any():
                    errors.append("Ced EM Rate tidak boleh kosong")

            # Ced ER Rate
            if "ced er rate" not in df.columns:
                errors.append("Tambahkan kolom Ced ER Rate")
            else:
                er_rate = (df["ced er rate"].fillna("").astype(str).str.strip())
                if (er_rate == "").any():
                    errors.append("Ced ER Rate tidak boleh kosong")


            # KOB Code
            if "k.o.b code" not in df.columns:
                errors.append("Tambahkan kolom K.O.B Code")
            else:
                kob_series = (df["k.o.b code"].fillna("").astype(str).str.strip())
                if (kob_series == "").any():
                    errors.append("K.O.B Code tidak boleh kosong")
                allowed_kob = {"TTY", "FAC"}
                invalid_kob = set(kob_series[kob_series != ""].unique()) - allowed_kob
                if invalid_kob:
                    errors.append(f"K.O.B Code harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_kob))}")

            # Pay Period Type
            if "pay period type" not in df.columns:
                errors.append("Tambahkan kolom Pay Period Type")
            else:
                pay_period_series = (df["pay period type"].fillna("").astype(str).str.strip())
                if (pay_period_series == "").any():
                    errors.append("Pay Period Type tidak boleh kosong")
                allowed_pay_period = {"Monthly", "Quarterly", "Half Yearly", "Yearly/Annually", "Single Premium"}
                invalid_pay_period = set(pay_period_series[pay_period_series != ""].unique()) - allowed_pay_period
                if invalid_pay_period:
                    errors.append(f"Pay Period Type harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_pay_period))}")

            # COB
            if "cob" not in df.columns:
                errors.append("Tambahkan kolom COB")
            else:
                cob_series = (df["cob"].fillna("").astype(str).str.strip())
                if (cob_series == "").any():
                    errors.append("COB tidak boleh kosong")
                allowed_cob = {"CREDIT GROUP", "HEALTH GROUP", "HEALTH INDIVIDUAL", "LIFE GROUP", "LIFE INDIVIDUAL", "P.A GROUP", "P.A INDIVIDUAL"}
                invalid_cob = set(cob_series[cob_series != ""].unique()) - allowed_cob
                if invalid_cob:
                    errors.append(f"COB harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_cob))}")

            # CBY
            if "cby" not in df.columns:
                errors.append("Tambahkan kolom CBY")
            else:
                cby_series = (df["cby"].fillna("").astype(str).str.strip())
                if (cby_series == "").any():
                    errors.append("CBY tidak boleh kosong")

            # CBM
            if "cbm" not in df.columns:
                errors.append("Tambahkan kolom CBM")
            else:
                cbm_series = (df["cbm"].fillna("").astype(str).str.strip())
                if (cbm_series == "").any():
                    errors.append("CBM tidak boleh kosong")


        elif department in "CLAIM":
            # COB
            if "classofbusiness" not in df.columns:
                errors.append("Tambahkan kolom ClassofBusiness")
            else:
                cob_series = (df["classofbusiness"].fillna("").astype(str).str.strip())
                if (cob_series == "").any():
                    errors.append("ClassOfBusiness tidak boleh kosong")
                allowed_cob = {"CREDIT GROUP", "HEALTH GROUP", "HEALTH INDIVIDUAL", "LIFE GROUP", "LIFE INDIVIDUAL", "P.A GROUP", "P.A INDIVIDUAL"}
                invalid_cob = set(cob_series[cob_series != ""].unique()) - allowed_cob
                if invalid_cob:
                    errors.append(f"ClassOfBusiness harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_cob))}")

            # Pay Period Type
            if "payperiodtype" not in df.columns:
                errors.append("Tambahkan kolom PayPeriodType")
            else:
                pay_period_series = (df["payperiodtype"].fillna("").astype(str).str.strip())
                if (pay_period_series == "").any():
                    errors.append("PayPeriodType tidak boleh kosong")
                allowed_pay_period = {"Monthly", "Quarterly", "Half Yearly", "Yearly/Annually", "Single Premium"}
                invalid_pay_period = set(pay_period_series[pay_period_series != ""].unique()) - allowed_pay_period
                if invalid_pay_period:
                    errors.append(f"PayPeriodType harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_pay_period))}")

            # KOB Code
            if "kindofbusiness" not in df.columns:
                errors.append("Tambahkan kolom KindOfBusiness")
            else:
                kob_series = (df["kindofbusiness"].fillna("").astype(str).str.strip())
                if (kob_series == "").any():
                    errors.append("KindOfBusiness tidak boleh kosong")
                allowed_kob = {"TTY", "FAC"}
                invalid_kob = set(kob_series[kob_series != ""].unique()) - allowed_kob
                if invalid_kob:
                    errors.append(f"KindOfBusiness harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_kob))}")

            # CedBookYear
            if "cedbookyear" not in df.columns:
                errors.append("Tambahkan kolom CedBookYear")
            else:
                cby_series = (df["cedbookyear"].fillna("").astype(str).str.strip())
                if (cby_series == "").any():
                    errors.append("CedBookYear tidak boleh kosong")

            # CedBookMonth
            if "cedbookmonth" not in df.columns:
                errors.append("Tambahkan kolom CedBookMonth")
            else:
                cbm_series = (df["cedbookmonth"].fillna("").astype(str).str.strip())
                if (cbm_series == "").any():
                    errors.append("CedBookMonth tidak boleh kosong")


    if reins_type == "OUTWARD":
        if department in "ADMIN":
            # Retro Type
            if "retro type" not in df.columns:
                errors.append("Tambahkan kolom Retro Type")
            else:
                retro_type_series = (df["retro type"].fillna("").astype(str).str.strip())
                if (retro_type_series == "").any():
                    errors.append("Retro Type tidak boleh kosong")
                allowed_retro = {"Sp Program", "Sp Arrangement", "Panel"}
                invalid_retro = set(retro_type_series[retro_type_series != ""].unique()) - allowed_retro
                if invalid_retro:
                    errors.append(f"Retro Type harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_retro))}")

            # KOB Code
            if "kob code" not in df.columns:
                errors.append("Tambahkan kolom KOB Code")
            else:
                kob_series = (df["kob code"].fillna("").astype(str).str.strip())
                if (kob_series == "").any():
                    errors.append("KOB Code tidak boleh kosong")
                allowed_kob = {"TTY", "FAC"}
                invalid_kob = set(kob_series[kob_series != ""].unique()) - allowed_kob
                if invalid_kob:
                    errors.append(f"KOB Code harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_kob))}")

            # Ced Book Year
            if "ced book year" not in df.columns:
                errors.append("Tambahkan kolom Ced Book Year")
            else:
                cby_series = (df["ced book year"].fillna("").astype(str).str.strip())
                if (cby_series == "").any():
                    errors.append("Ced Book Year tidak boleh kosong")

            # Ced Book Month
            if "ced book month" not in df.columns:
                errors.append("Tambahkan kolom Ced Book Month")
            else:
                cbm_series = (df["ced book month"].fillna("").astype(str).str.strip())
                if (cbm_series == "").any():
                    errors.append("Ced Book Month tidak boleh kosong")

            # Inw Pay Period Type
            if "inw pay period type" not in df.columns:
                errors.append("Tambahkan kolom Inw Pay Period Type")
            else:
                inw_pay_period_series = (df["inw pay period type"].fillna("").astype(str).str.strip())
                if (inw_pay_period_series == "").any():
                    errors.append("Inw Pay Period Type tidak boleh kosong")
                allowed_inw_pay_period = {"Monthly", "Quarterly", "Half Yearly", "Yearly/Annually", "Single Premium"}
                invalid_inw_pay_period = set(inw_pay_period_series[inw_pay_period_series != ""].unique()) - allowed_inw_pay_period
                if invalid_inw_pay_period:
                    errors.append(f"Inw Pay Period Type harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_inw_pay_period))}")

            # Out Pay Period Type
            if "out pay period type" not in df.columns:
                errors.append("Tambahkan kolom Out Pay Period Type")
            else:
                out_pay_period_series = (df["out pay period type"].fillna("").astype(str).str.strip())
                if (out_pay_period_series == "").any():
                    errors.append("Out Pay Period Type tidak boleh kosong")
                allowed_out_pay_period = {"Monthly", "Quarterly", "Half Yearly", "Yearly/Annually", "Single Premium"}
                invalid_out_pay_period = set(out_pay_period_series[out_pay_period_series != ""].unique()) - allowed_out_pay_period
                if invalid_out_pay_period:
                    errors.append(f"Out Pay Period Type harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_out_pay_period))}")

            # COB
            if "cob" not in df.columns:
                errors.append("Tambahkan kolom COB")
            else:
                cob_series = (df["cob"].fillna("").astype(str).str.strip())
                if (cob_series == "").any():
                    errors.append("COB tidak boleh kosong")
                allowed_cob = {"CREDIT GROUP", "HEALTH GROUP", "HEALTH INDIVIDUAL", "LIFE GROUP", "LIFE INDIVIDUAL", "P.A GROUP", "P.A INDIVIDUAL"}
                invalid_cob = set(cob_series[cob_series != ""].unique()) - allowed_cob
                if invalid_cob:
                    errors.append(f"COB harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_cob))}")

            # Life Risk Detail
            if "life risk detail" not in df.columns:
                errors.append("Tambahkan kolom Life Risk Detail")
            else:
                risk_detail_series = (df["life risk detail"].fillna("").astype(str).str.strip())
                if (risk_detail_series == "").any():
                    errors.append("Life Risk Detail tidak boleh kosong")

                         
        elif department in "CLAIM":
            # Retro Type
            if "retro type" not in df.columns:
                errors.append("Tambahkan kolom Retro Type")
            else:
                retro_type_series = (df["retro type"].fillna("").astype(str).str.strip())
                if (retro_type_series == "").any():
                    errors.append("Retro Type tidak boleh kosong")
                allowed_retro = {"Sp Program", "Sp Arrangement", "Panel"}
                invalid_retro = set(retro_type_series[retro_type_series != ""].unique()) - allowed_retro
                if invalid_retro:
                    errors.append(f"Retro Type harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_retro))}")

            # COB
            if "cob detail" not in df.columns:
                errors.append("Tambahkan kolom COB Detail")
            else:
                cob_series = (df["cob detail"].fillna("").astype(str).str.strip())
                if (cob_series == "").any():
                    errors.append("COB Detail tidak boleh kosong")
                allowed_cob = {"CREDIT GROUP", "HEALTH GROUP", "HEALTH INDIVIDUAL", "LIFE GROUP", "LIFE INDIVIDUAL", "P.A GROUP", "P.A INDIVIDUAL"}
                invalid_cob = set(cob_series[cob_series != ""].unique()) - allowed_cob
                if invalid_cob:
                    errors.append(f"COB Detail harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_cob))}")

            # KOB Code
            if "kob code" not in df.columns:
                errors.append("Tambahkan kolom KOB Code")
            else:
                kob_series = (df["kob code"].fillna("").astype(str).str.strip())
                if (kob_series == "").any():
                    errors.append("KOB Code tidak boleh kosong")
                allowed_kob = {"TTY", "FAC"}
                invalid_kob = set(kob_series[kob_series != ""].unique()) - allowed_kob
                if invalid_kob:
                    errors.append(f"KOB Code harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_kob))}")

            # Ced Book Year
            if "ced book year" not in df.columns:
                errors.append("Tambahkan kolom Ced Book Year")
            else:
                cby_series = (df["ced book year"].fillna("").astype(str).str.strip())
                if (cby_series == "").any():
                    errors.append("Ced Book Year tidak boleh kosong")

            # Ced Book Month
            if "ced book month" not in df.columns:
                errors.append("Tambahkan kolom Ced Book Month")
            else:
                cbm_series = (df["ced book month"].fillna("").astype(str).str.strip())
                if (cbm_series == "").any():
                    errors.append("Ced Book Month tidak boleh kosong")

            # Method of Payment
            if "method of payment" not in df.columns:
                errors.append("Tambahkan kolom Method of Payment")
            else:
                method_of_payment_series = (df["method of payment"].fillna("").astype(str).str.strip())
                if (method_of_payment_series == "").any():
                    errors.append("Method of Payment tidak boleh kosong")
                allowed_method_of_payment = {"Monthly", "Quarterly", "Half Yearly", "Yearly/Annually"}
                invalid_method_of_payment = set(method_of_payment_series[method_of_payment_series != ""].unique()) - allowed_method_of_payment
                if invalid_method_of_payment:
                    errors.append(f"Method of Payment harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_method_of_payment))}")

            # Inw Pay Period Type
            if "inw pay period type" not in df.columns:
                errors.append("Tambahkan kolom Inw Pay Period Type")
            else:
                inw_pay_period_series = (df["inw pay period type"].fillna("").astype(str).str.strip())
                if (inw_pay_period_series == "").any():
                    errors.append("Inw Pay Period Type tidak boleh kosong")
                allowed_inw_pay_period = {"Monthly", "Quarterly", "Half Yearly", "Yearly/Annually"}
                invalid_inw_pay_period = set(inw_pay_period_series[inw_pay_period_series != ""].unique()) - allowed_inw_pay_period
                if invalid_inw_pay_period:
                    errors.append(f"Inw Pay Period Type harus bernilai salah satu dari: "f"{', '.join(sorted(allowed_inw_pay_period))}")

            # Life Risk Detail
            if "life risk detail" not in df.columns:
                errors.append("Tambahkan kolom Life Risk Detail")
            else:
                risk_detail_series = (df["life risk detail"].fillna("").astype(str).str.strip())
                if (risk_detail_series == "").any():
                    errors.append("Life Risk Detail tidak boleh kosong")
                    
    return errors


def _norm_value(x):
    """Normalisasi nilai supaya perbandingan konsisten (spasi, huruf besar, 1.0 vs 1)."""
    if pd.isna(x):
        return ""
    s = str(x).strip().upper()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return s


def validate_product(df, cedant: str, department: str, biz_type: str, reins_type: str, product_df):
    """
    Cek apakah Cedant, Product, Coverage, dan COB terdaftar di file acuan.
    Product/Coverage/COB dicocokkan hanya pada baris acuan milik cedant tersebut.
    Return: list error (kosong jika valid).
    """
    errors = []

    if reins_type != "INWARD":
        return errors

    admin_biz_types = ["Kontribusi", "Refund", "Alteration", "Retur", "Revise", "Batal", "Cancel"]

    # (kolom di df, kolom di file acuan)
    if department == "ADMIN" and biz_type in admin_biz_types:
        column_map = [
            ("Ced Product Code",  "Ced Product Code"),
            ("Ced Coverage Code", "Ced Coverage Code"),
            ("COB",               "C.O.B Detail"),
        ]
    elif department == "CLAIM":
        column_map = [
            ("Product",         "Ced Product Code"),
            ("Coverage Code",   "Ced Coverage Code"),
            ("ClassOfBusiness", "C.O.B Detail"),
        ]
    else:
        return errors

    # ==========================
    # VALIDASI CEDANT
    # ==========================
    CEDANT_REF_COL = "Cedant"   # ← sesuaikan dengan nama kolom cedant di file acuan

    # Cedant "BUMIPUTERA SYARIAH" di PML harus dicocokkan dengan "BUMIPUTERA SYARIAH 1912" di file acuan
    if cedant == "BUMIPUTERA SYARIAH":
        cedant = "BUMIPUTERA 1912 SYARIAH"

    elif cedant == "PT ASURANSI JIWA SYARIAH BUMIPUTERA":
        cedant = "PT. ASURANSI JIWA SYARIAH BUMIPUTERA"

    elif cedant == "SINARMAS SYARIAH":
        cedant = "SINARMAS MSIG LIFE SYARIAH"

    else:
        cedant = cedant


    if CEDANT_REF_COL not in product_df.columns:
        errors.append(f"Kolom '{CEDANT_REF_COL}' tidak ditemukan di file product")
        return errors

    cedant_norm = _norm_value(cedant)

    if cedant_norm == "":
        errors.append("Cedant Company kosong")
        return errors

    cedant_mask = product_df[CEDANT_REF_COL].map(_norm_value) == cedant_norm
    cedant_ref_df = product_df[cedant_mask]

    if cedant_ref_df.empty:
        errors.append(
            f"Cedant '{cedant}' belum terdaftar di file product (kolom '{CEDANT_REF_COL}')"
        )
        return errors   # tidak lanjut, karena product/coverage/COB tidak bisa dicek

    # ==========================
    # VALIDASI PRODUCT / COVERAGE / COB (khusus cedant ini)
    # ==========================
    for df_col, ref_col in column_map:

        if df_col not in df.columns:
            errors.append(f"Kolom '{df_col}' tidak ditemukan di file PML")
            continue

        if ref_col not in cedant_ref_df.columns:
            errors.append(f"Kolom '{ref_col}' tidak ditemukan di file product")
            continue

        ref_values = set(cedant_ref_df[ref_col].map(_norm_value)) - {""}
        df_values = {_norm_value(v) for v in df[df_col].unique()}

        if "" in df_values:
            errors.append(f"Kolom '{df_col}' terdapat data kosong")
            df_values.discard("")

        not_registered = sorted(df_values - ref_values)

        if not_registered:
            shown = ", ".join(not_registered[:10])
            extra = f" (+{len(not_registered) - 10} lainnya)" if len(not_registered) > 10 else ""
            errors.append(
                f"'{cedant}', Kolom '{df_col}' : [{shown}{extra}] belum terdaftar."
            )

    return errors


def validate_calculate(df, department:str, biz_type: str, reins_type: str):

    if reins_type == "INWARD":
        if department == "ADMIN" and biz_type in ["Kontribusi", "Refund", "Alteration", "Retur", "Revise", "Batal", "Cancel"]:
            errors = []

            for col in ["K.O.B Code", "Ccy Code", "Pay Period Type", "CBY", "CBM", "COB", "References No"]:

                if col not in df.columns:
                    errors.append(f"Kolom {col} tidak ditemukan")
                    continue

                series = (
                    df[col]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                )

                # cek kosong
                if (series == "").any():
                    errors.append(f"Kolom {col} terdapat data kosong")
                    continue

                unique = series.unique()

                if len(unique) > 1:
                    errors.append(col)

        if department == "CLAIM":
            errors = []

            for col in ["CedBookYear", "CedBookMonth", "ClassOfBusiness", "PayPeriodType", "KindOfBusiness", "Currency", "References No"]:

                if col not in df.columns:
                    errors.append(f"Kolom {col} tidak ditemukan")
                    continue

                series = (
                    df[col]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                )

                # cek kosong
                if (series == "").any():
                    errors.append(f"Kolom {col} terdapat data kosong")
                    continue

                unique = series.unique()

                if len(unique) > 1:
                    errors.append(col)

    elif reins_type == "OUTWARD":
        if department == "ADMIN" and biz_type in ["Kontribusi", "Refund", "Alteration", "Retur", "Revise", "Batal", "Cancel"]:
            errors = []

            for col in ["Retro Type", "Acc With Name", "KOB Code", "Ccy Code", "Premium Ccy", "Ced Book Year", "Ced Book Month", "Out Pay Period Type", "COB", "References No"]:

                if col not in df.columns:
                    errors.append(f"Kolom {col} tidak ditemukan")
                    continue

                series = (
                    df[col]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                )

                # cek kosong
                if (series == "").any():
                    errors.append(f"Kolom {col} terdapat data kosong")
                    continue

                unique = series.unique()

                if len(unique) > 1:
                    errors.append(col)

        if department == "CLAIM":
            errors = []

            for col in ["Retro Type", "Cedant Name", "COB Detail", "KOB Code", "Ced Book Year", "Ced Book Month", "Method of Payment", "Curr", "Reinsurer Name", "Voucher Desc"]:

                if col not in df.columns:
                    errors.append(f"Kolom {col} tidak ditemukan")
                    continue

                series = (
                    df[col]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                )

                # cek kosong
                if (series == "").any():
                    errors.append(f"Kolom {col} terdapat data kosong")
                    continue

                unique = series.unique()

                if len(unique) > 1:
                    errors.append(col)
    
    return errors

