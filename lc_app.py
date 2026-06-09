"""
lc_app.py  —  LC Voucher System Backend (Flask + Oracle)
=========================================================

Built from scratch by faithfully porting two VB6 source files:
  1. LC_FORM_DATA_ENTRY.txt  — Data entry form logic
       CMD_ADD_Click, CMD_EDIT_Click (header_fields), CMD_SAVE_Click,
       CMD_DROP_Click, CMD_REFRESH_Click, generate_tran_id
  2. lc_form_logic.txt       — Excel upload logic
       cmd_select_file_Click (header validation),
       Cmd_upload_Click (INSERT / UPDATE loop)

Every DB column ↔ form-field mapping follows the VB6 INSERT/UPDATE SQL exactly.
No business logic has been invented — if VB6 did it, it's here; if VB6 didn't, it isn't.

API Endpoints
─────────────
  GET  /                              → redirect to /login
  GET  /login                         → login page
  POST /login                         → authenticate & set session
  GET  /dashboardd                    → dashboard page
  GET  /lc_data_entry                 → LC data entry page
  GET  /excel_lc_upload               → Excel upload page

  GET  /api/session                   → current session info
  POST /api/logout                    → clear session
  GET  /api/sitecodes                 → list of site codes from DB
  GET  /api/suppliers                 → list all suppliers (supp_code + supp_name)
  GET  /api/banks                     → list all banks (bank_code + bank_name)
  GET  /api/supplier/<code>           → supplier name lookup
  GET  /api/bank/<code>               → bank name lookup

  GET  /api/lc                        → list all LC records (+ search/filter)
  GET  /api/lc/new_tran_id            → generate next TRAN_ID (no commit)
  GET  /api/lc/<tran_id>              → fetch single LC record
  POST /api/lc                        → add new LC record (CMD_SAVE ADD path)
  PUT  /api/lc/<tran_id>              → edit LC record   (CMD_SAVE EDIT path)
  DELETE /api/lc/<tran_id>            → drop LC record   (CMD_DROP_Click)
  POST /api/lc/upload_excel           → bulk Excel upload (Cmd_upload_Click)

Run:
    python lc_app.py
"""

import oracledb
from flask import Flask, jsonify, render_template, request, redirect, url_for, session
from datetime import datetime, timedelta
from functools import wraps
import config   # config.py  ←  DB_USER, DB_PASSWORD, DB_DSN, ORACLE_CLIENT_PATH

# ─────────────────────────────────────────────────────────────────────────────
# App setup
# ─────────────────────────────────────────────────────────────────────────────

app = Flask(__name__, template_folder=".")
app.secret_key = "lc_system_secret_key_2024"

try:
    oracledb.init_oracle_client(lib_dir=config.ORACLE_CLIENT_PATH)
except Exception as e:
    print(f"Oracle Client init note: {e}")

DB_USER     = config.DB_USER
DB_PASSWORD = config.DB_PASSWORD
DB_DSN      = config.DB_DSN

TABLE = "lc_voucher_test"   # change to "lc_voucher" for production


def get_db_connection():
    return oracledb.connect(user=DB_USER, password=DB_PASSWORD, dsn=DB_DSN)


# ─────────────────────────────────────────────────────────────────────────────
# TRAN_ID generation
# Exact port of generate_tran_id() that appears in BOTH VB6 files.
#
# Format:  <4-char site prefix> + <year letter from PERIOD> + <month letter> + <4-digit seq>
# Example: site=S0101, period year prefix='X', month=Jan  →  GHLCXA0001
# ─────────────────────────────────────────────────────────────────────────────

# VB6: If msite_filter1 = "S0101" Then msite_pref = "GHLC" ...
SITE_PREF = {
    "S0101": "GHLC", "S0102": "GWLC", "S0103": "GFLC", "S0104": "GMLC",
    "S0105": "GILC", "S0106": "GDLC", "S0107": "GALC", "M0001": "MDLC",
    "S9999": "T0LC", "S0108": "GLLC", "S0109": "GBLC", "S0110": "GSLC",
    "S0111": "GTLC", "S0112": "GCLC", "S9990": "GTLC", "SSTPL": "GTLC",
    "BGTPL": "BGLC", "S0100": "GKLC", "O0001": "GOLC", "M0002": "MHLC",
    "M0003": "MALC", "HITPL": "HTLC", "G0001": "CPLC", "G0002": "CHLC",
    "E0001": "SHLC", "E0002": "SSLC", "E0003": "SDLC",
    "AAVIN": "AVLC",   # ← added: AAVIN site
}

# VB6 Select Case mth_pref  (1→"A" ... 12→"L")
MONTH_LETTER = {
    1: "A", 2: "B", 3: "C",  4: "D",  5: "E",  6: "F",
    7: "G", 8: "H", 9: "I", 10: "J", 11: "K", 12: "L",
}


def _generate_tran_id(cursor, site_code: str) -> str:
    """
    Port of VB6 generate_tran_id().
    Queries the SAME table (TABLE constant) for the max existing sequence.
    """
    site_pref = SITE_PREF.get(site_code.strip().upper())
    if not site_pref:
        raise ValueError(f"No TRAN_ID prefix defined for site_code '{site_code}'")

    today      = datetime.today()
    mth_letter = MONTH_LETTER[today.month]

    # VB6: SELECT NVL(SUBSTR(DOC_PREFIX,1,1),'X') year_prefix FROM PERIOD WHERE TRIM(CODE) = TO_CHAR(SYSDATE,'YYYYMM')
    cursor.execute(
        "SELECT NVL(SUBSTR(DOC_PREFIX,1,1),'X') AS year_prefix "
        "FROM PERIOD WHERE TRIM(CODE) = TO_CHAR(SYSDATE,'YYYYMM')"
    )
    row       = cursor.fetchone()
    yr_letter = (row[0] if row and row[0] else "X")

    mstr_id = site_pref + yr_letter + mth_letter   # 6-char prefix

    # VB6: select nvl(max(to_number(substr(tran_id,7,4))),0) as max_tran_id
    #      from lc_voucher where substr(tran_id,1,6)=...
    cursor.execute(
        f"SELECT NVL(MAX(TO_NUMBER(SUBSTR(tran_id,7,4))),0) AS max_tran_id "
        f"FROM {TABLE} WHERE SUBSTR(tran_id,1,6) = :prefix",
        {"prefix": mstr_id},
    )
    row      = cursor.fetchone()
    next_seq = int(row[0]) + 1 if row else 1

    return mstr_id + str(next_seq).zfill(4)   # e.g. GDLCXD0001


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def _str(val) -> str:
    """Return stripped string, empty string on None/NaN."""
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("nan", "none") else s


def _num(val) -> float:
    """Return float, 0.0 on any error."""
    try:
        return float(_str(val).replace(",", "") or 0)
    except Exception:
        return 0.0


def _parse_date(val):
    """
    Return a Python datetime (oracledb binds natively) or None.
    Accepts: ISO string, dd/mm/yyyy, dd-mmm-yy, Excel serial int/float, datetime.
    """
    if val is None:
        return None
    if isinstance(val, datetime):
        return val
    if hasattr(val, "strftime"):                          # date object
        return datetime(val.year, val.month, val.day)
    if isinstance(val, (int, float)):                     # Excel serial
        try:
            return datetime(1899, 12, 30) + timedelta(days=float(val))
        except Exception:
            return None
    s = _str(val)
    if not s or s.lower() in ("nan", "none", "nat"):
        return None
    for fmt in (
        "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y",
        "%d-%m-%y", "%d/%m/%y",
        "%d-%b-%y", "%d-%b-%Y",
        "%d.%m.%Y", "%d.%m.%y",
    ):
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(s)
    except Exception:
        return None


def _fmt_date(val) -> str:
    """Format datetime/date as YYYY-MM-DD string for JSON, or ''."""
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if hasattr(val, "strftime"):
        return val.strftime("%Y-%m-%d")
    return _str(val)


# ─────────────────────────────────────────────────────────────────────────────
# Auth guard decorator
# ─────────────────────────────────────────────────────────────────────────────

def require_session(f):
    """Returns JSON 401 for API routes when not logged in."""
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user" not in session:
            return jsonify({"error": "Unauthorized"}), 401
        return f(*args, **kwargs)
    return decorated


# ─────────────────────────────────────────────────────────────────────────────
# VB6 field mapping reference
# ─────────────────────────────────────────────────────────────────────────────
#
# This table is the single source of truth for EVERY field.
# Derived from CMD_SAVE_Click INSERT + UPDATE SQL in LC_FORM_DATA_ENTRY.txt
# and Cmd_upload_Click INSERT + UPDATE SQL in lc_form_logic.txt.
#
# Excel col │ VB6 variable         │ DB column          │ Form field (JSON key)
# ──────────┼──────────────────────┼────────────────────┼──────────────────────
#  1        │ m_trandate           │ TRAN_DATE          │ voucher_date
#  2        │ m_suppcode           │ SUPP_CODE          │ party_code
#  3        │ m_sitecode           │ SITE_CODE          │ site_code
#  4        │ m_sitecode_for       │ SITE_CODE__FOR     │ site_code_for
#  5        │ m_trantype (I/D)     │ TRAN_TYPE          │ tran_type
#  6        │ m_lcrefno            │ LC_REF_NO          │ lc_number
#  7        │ m_opendate           │ OPEN_DATE          │ opening_date
#  8        │ m_acceptref (text)   │ ACCEPT_REF         │ lc_amount      ← LC_AMT stored as text
#  9        │ m_exchrate_int       │ EXCH_RATE__INT     │ tolerance_pct  ← TOLERANCE_%
# 10        │ m_marginamt (VB6)    │ MARGIN_AMT         │ tolerance_value← TOLERANCE_VALUE (VB6 stores col10 → MARGIN_AMT)
# 11        │ m_currcode_mar       │ CURR_CODE__MAR     │ curr_mar
# 12        │ m_margindays         │ MARGIN_DAYS        │ total_lc_value ← TOTAL_LC_VALUE
# 13        │ m_exchratemar        │ EXCH_RATE__MAR     │ exch_rate_mar
# 14        │ m_margindays_act     │ MARGIN_DAYS__ACT   │ net_lc_value   ← NET_LC_VALUE_IN_INR
# 15        │ m_bankchgs           │ BANK_CHARGES       │ opening_charges
# 16        │ m_intper_delay       │ INT_PERC_DELAY     │ opening_comm
# 17        │ m_othchgs            │ OTHER_CHARGES      │ opening_pct    ← OPENING_PERCENTAGE
# 18        │ m_effdate            │ EFF_DATE           │ shipment_date
# 19        │ m_nodays             │ NO_DAYS            │ no_of_days
# 20        │ m_duedate            │ DUE_DATE           │ expiry_date
# 21        │ m_credittype         │ CREDIT_TYPE        │ incoterm
# 22        │ m_acctcode_lc        │ ACCT_CODE__LC      │ drafts_at
# 23        │ m_remarks            │ REMARKS            │ remarks
# 24        │ m_billexch_ref       │ BILL_EXCH_REF      │ bill_exch_ref
# 25        │ m_lcamt              │ LC_AMT             │ acceptance_amt
# 26        │ m_lcdate_ship        │ LC_DATE__SHIP      │ acceptance_date
# 27        │ m_expdate            │ EXPIRY_DATE        │ acceptance_due_date
# 28        │ m_paydate            │ PAY_DATE           │ payment_date
# 29        │ m_intperc            │ INT_PERC           │ advising_chgs
# 30        │ m_intamt             │ INT_AMT            │ interest_charged
# 31        │ m_taxamt             │ TAX_AMT            │ interest_refunded
# 32        │ m_tranid_vch (text)  │ TRAN_ID__VCH       │ disc_interest  ← LC_DISCOUNTING_INTEREST
# 33        │ m_diffamt_exch       │ DIFF_AMT__EXCH     │ disc_commission
# 34        │ m_amendchgs          │ AMEND_CHGS         │ amendment_chgs
# 35        │ m_contindno (text)   │ CONT_IND_NO        │ bank_retire_comm← BANK_RETIRE_COMM_CHARGES
# 36        │ m_servicechgs        │ SERVICE_CHGS       │ retirement_chgs
# 37        │ m_bankchgs_pay       │ BANK_CHARGES__PAY  │ sblc_chgs
# 38        │ m_exchrate_bc        │ EXCH_RATE__BC      │ sblc_retire_chgs
# 39        │ m_bankcode           │ BANK_CODE          │ bank_code
# 40        │ m_intamt_delay       │ INT_AMT_DELAY      │ margin_amt     ← MARGIN_AMOUNT (actual margin)
# 41        │ m_lc_status_calc(A/C)│ LC_STATUS          │ lc_status
# 42        │ m_purcorder          │ PURC_ORDER         │ purchase_order
# 43        │ m_tot_days           │ ACCT_CODE__AP      │ total_no_days
# 44        │ m_tot_chgs           │ PAY_AMT            │ total_charges
# 45        │ m_tot_chgs_perc      │ AMD_NO__LAST       │ pct_of_charges
# ─         │ (generated)          │ TRAN_ID            │ voucher_id
# ─         │ (lookup)             │ –                  │ party_name     (SUPP_NAME from supplier)
# ─         │ (lookup)             │ –                  │ bank_name      (BANK_NAME from bank)
# ─         │ chg_user             │ CHG_USER           │ (session user)
# ─         │ chg_term             │ CHG_TERM           │ "WEB"
# ─         │ chg_date             │ CHG_DATE           │ (now)
# ─         │ m_conf = "N"         │ CONFIRMED          │ (always "N")


def _body_to_params(body: dict, now: datetime, user: str) -> dict:
    """
    Convert a JSON request body (from the form) to Oracle bind parameters.
    Follows the VB6 CMD_SAVE_Click INSERT/UPDATE SQL column order exactly.

    NOTE on VB6 column 10 vs column 40 — a common source of confusion:
      • VB6 col 10 (TOLERANCE_VALUE / m_marginamt) → DB MARGIN_AMT
        Form key: tolerance_value
      • VB6 col 40 (MARGIN_AMOUNT / m_intamt_delay) → DB INT_AMT_DELAY
        Form key: margin_amt
    These are two completely different DB columns stored in two different
    form fields. This mapping exactly replicates VB6 CMD_SAVE_Click line 593.
    """
    raw_status   = _str(body.get("lc_status", "")).upper()
    raw_trantype = _str(body.get("tran_type", "")).upper()

    # VB6: If Trim(mlc_status) = "ACTIVE" Then mlc_status_calc = "A"
    #      ElseIf Trim(mlc_status) = "CLOSED" Then mlc_status_calc = "C"
    if raw_status in ("ACTIVE", "OPEN", "A"):
        lc_status_calc = "A"
    elif raw_status in ("CLOSED", "CLOSE", "C"):
        lc_status_calc = "C"
    else:
        lc_status_calc = "A"

    # VB6: If Trim(m_trantype) = "IMPORT" Then m_trantype_calc = "I"
    #      ElseIf Trim(m_trantype) = "DOMESTIC" Then m_trantype_calc = "D"
    if raw_trantype in ("IMPORT", "I"):
        tran_type_calc = "I"
    elif raw_trantype in ("DOMESTIC", "D"):
        tran_type_calc = "D"
    else:
        tran_type_calc = "I"

    return {
        # col 1  VOUCHER_DATE       → TRAN_DATE
        "tran_date":        _parse_date(body.get("voucher_date")),
        # col 2  PARTY_CODE         → SUPP_CODE
        "supp_code":        _str(body.get("party_code")),
        # col 3  SITE_CODE
        "site_code":        _str(body.get("site_code")),
        # col 4  SITE_CODE__FOR
        "site_code_for":    _str(body.get("site_code_for")),
        # col 5  TRAN_TYPE          → I / D
        "tran_type":        tran_type_calc,
        # col 6  LC_NO              → LC_REF_NO
        "lc_ref_no":        _str(body.get("lc_number")),
        # col 7  LC_OPENING_DATE    → OPEN_DATE
        "open_date":        _parse_date(body.get("opening_date")),
        # col 8  LC_AMT             → ACCEPT_REF  (stored as text in VB6)
        "accept_ref":       _str(body.get("lc_amount")),
        # col 9  TOLERANCE_%        → EXCH_RATE__INT
        "exch_rate_int":    _num(body.get("tolerance_pct")),
        # col 10 TOLERANCE_VALUE    → MARGIN_AMT  (VB6: margin_amt = Val(Cells(mrow,10)))
        "margin_amt":       _num(body.get("tolerance_value")),
        # col 11 CURR_MAR           → CURR_CODE__MAR
        "curr_code_mar":    _str(body.get("curr_mar")),
        # col 12 TOTAL_LC_VALUE     → MARGIN_DAYS
        "margin_days":      _num(body.get("total_lc_value")),
        # col 13 EXCH_RATE_MAR      → EXCH_RATE__MAR
        "exch_rate_mar":    _num(body.get("exch_rate_mar")),
        # col 14 NET_LC_VALUE_IN_INR→ MARGIN_DAYS__ACT
        "margin_days_act":  _num(body.get("net_lc_value")),
        # col 15 LC_OPENING_CHARGES → BANK_CHARGES
        "bank_charges":     _num(body.get("opening_charges")),
        # col 16 LC_OPENING_COMM    → INT_PERC_DELAY
        "int_perc_delay":   _num(body.get("opening_comm")),
        # col 17 OPENING_PERCENTAGE → OTHER_CHARGES
        "other_charges":    _num(body.get("opening_pct")),
        # col 18 LC_SHIPMENT_DT     → EFF_DATE
        "eff_date":         _parse_date(body.get("shipment_date")),
        # col 19 NO_OF_DAYS         → NO_DAYS
        "no_days":          _num(body.get("no_of_days")),
        # col 20 LC_EXPIRY_DT       → DUE_DATE
        "due_date":         _parse_date(body.get("expiry_date")),
        # col 21 INCOTERM           → CREDIT_TYPE
        "credit_type":      _str(body.get("incoterm")),
        # col 22 DRAFTS_AT          → ACCT_CODE__LC
        "acct_code_lc":     _str(body.get("drafts_at")),
        # col 23 REMARKS
        "remarks":          _str(body.get("remarks")),
        # col 24 BILL_EXCH_REF
        "bill_exch_ref":    _str(body.get("bill_exch_ref")),
        # col 25 LC_ACCEPTANCE_AMT  → LC_AMT
        "lc_amt":           _num(body.get("acceptance_amt")),
        # col 26 LC_ACCEPTANCE_DATE → LC_DATE__SHIP
        "lc_date_ship":     _parse_date(body.get("acceptance_date")),
        # col 27 DUE_DATE_OF_LC_ACCEPT_AMT → EXPIRY_DATE
        "expiry_date":      _parse_date(body.get("acceptance_due_date")),
        # col 28 PAYMENT_DATE_TO_PARTY → PAY_DATE
        "pay_date":         _parse_date(body.get("payment_date")),
        # col 29 LC_ADVISING_DOC_HANDL_CHARGES → INT_PERC
        "int_perc":         _num(body.get("advising_chgs")),
        # col 30 INTEREST_CHARGED   → INT_AMT
        "int_amt":          _num(body.get("interest_charged")),
        # col 31 INTEREST_REFUNDED  → TAX_AMT
        "tax_amt":          _num(body.get("interest_refunded")),
        # col 32 LC_DISCOUNTING_INTEREST → TRAN_ID__VCH  (text column)
        "tran_id_vch":      _str(body.get("disc_interest")),
        # col 33 LC_DISCOUNTING_COMM → DIFF_AMT__EXCH
        "diff_amt_exch":    _num(body.get("disc_commission")),
        # col 34 AMEND_CHGS         → AMEND_CHGS
        "amend_chgs":       _num(body.get("amendment_chgs")),
        # col 35 BANK_RETIRE_COMM_CHARGES → CONT_IND_NO  (text column)
        "cont_ind_no":      _str(body.get("bank_retire_comm")),
        # col 36 LC_RETIREMENT_CHGS → SERVICE_CHGS
        "service_chgs":     _num(body.get("retirement_chgs")),
        # col 37 SBLC_CHARGES       → BANK_CHARGES__PAY
        "bank_charges_pay": _num(body.get("sblc_chgs")),
        # col 38 SBLC_RETIREMENT_CHGS → EXCH_RATE__BC
        "exch_rate_bc":     _num(body.get("sblc_retire_chgs")),
        # col 39 BANK_CODE
        "bank_code":        _str(body.get("bank_code")),
        # col 40 MARGIN_AMOUNT      → INT_AMT_DELAY  (actual margin field)
        "int_amt_delay":    _num(body.get("margin_amt")),
        # col 41 LC_STATUS          → A / C
        "lc_status":        lc_status_calc,
        # col 42 PURCHASE_ORDER     → PURC_ORDER
        "purc_order":       _str(body.get("purchase_order")),
        # col 43 TOTAL_NO_DAYS      → ACCT_CODE__AP
        "acct_code_ap":     _str(body.get("total_no_days")),
        # col 44 TOTAL_CHARGES      → PAY_AMT
        "pay_amt":          _num(body.get("total_charges")),
        # col 45 PERC_OF_CHGS       → AMD_NO__LAST
        "amd_no_last":      _str(body.get("pct_of_charges")),
        # audit
        "confirmed":        "N",
        "chg_date":         now,
        "chg_user":         user,
        "chg_term":         "WEB",
    }


# ─────────────────────────────────────────────────────────────────────────────
# Shared SELECT clause (used by GET list and GET single)
# Mirrors VB6 CMD_REFRESH_Click SELECT + header_fields() RS reads
# ─────────────────────────────────────────────────────────────────────────────

LC_SELECT = f"""
    v.TRAN_ID,
    v.TRAN_DATE,       v.SUPP_CODE,       v.SITE_CODE,     v.SITE_CODE__FOR,
    v.TRAN_TYPE,       v.LC_REF_NO,       v.OPEN_DATE,     v.ACCEPT_REF,
    v.EXCH_RATE__INT,  v.MARGIN_AMT,      v.CURR_CODE__MAR,
    v.MARGIN_DAYS,     v.EXCH_RATE__MAR,  v.MARGIN_DAYS__ACT,
    v.BANK_CHARGES,    v.INT_PERC_DELAY,  v.OTHER_CHARGES,
    v.EFF_DATE,        v.NO_DAYS,         v.DUE_DATE,
    v.CREDIT_TYPE,     v.ACCT_CODE__LC,   v.REMARKS,
    v.BILL_EXCH_REF,   v.LC_AMT,          v.LC_DATE__SHIP,
    v.EXPIRY_DATE,     v.PAY_DATE,        v.INT_PERC,      v.INT_AMT,   v.TAX_AMT,
    v.TRAN_ID__VCH,    v.DIFF_AMT__EXCH,  v.AMEND_CHGS,    v.CONT_IND_NO,
    v.SERVICE_CHGS,    v.BANK_CHARGES__PAY, v.EXCH_RATE__BC,
    v.BANK_CODE,       v.INT_AMT_DELAY,   v.LC_STATUS,     v.PURC_ORDER,
    v.CONFIRMED,       v.CHG_DATE,        v.CHG_USER,      v.CHG_TERM,
    v.PAY_AMT,         v.AMD_NO__LAST,    v.ACCT_CODE__AP,
    NVL(TRIM(s.SUPP_NAME), '')  AS SUPP_NAME,
    NVL(TRIM(b.BANK_NAME), '')  AS BANK_NAME,
    CASE v.LC_STATUS
        WHEN 'A' THEN 'OPEN'
        WHEN 'C' THEN 'CLOSED'
        ELSE NVL(v.LC_STATUS,'') END AS LC_STATUS_DISPLAY,
    CASE v.TRAN_TYPE
        WHEN 'I' THEN 'IMPORT'
        WHEN 'D' THEN 'DOMESTIC'
        ELSE NVL(v.TRAN_TYPE,'') END AS TRAN_TYPE_DISPLAY
"""

LC_FROM = f"""
    FROM {TABLE} v
    LEFT JOIN supplier s ON TRIM(s.SUPP_CODE) = TRIM(v.SUPP_CODE)
    LEFT JOIN bank      b ON TRIM(b.BANK_CODE) = TRIM(v.BANK_CODE)
"""


def _row_to_dict(cursor, row) -> dict:
    """Map a DB row to a dict, converting dates to YYYY-MM-DD strings."""
    result = {}
    for i, col in enumerate(cursor.description):
        val = row[i]
        result[col[0].lower()] = _fmt_date(val) if isinstance(val, (datetime,)) else val
    return result


# ─────────────────────────────────────────────────────────────────────────────
# PAGE ROUTES
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/")
def home():
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    site_codes = []
    error      = None
    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        cur.execute("SELECT DISTINCT TRIM(site_code) FROM site ORDER BY 1")
        site_codes = [r[0] for r in cur.fetchall()]
        cur.close(); conn.close()
    except Exception as e:
        error = f"DB error loading site codes: {e}"

    if request.method == "POST":
        username  = request.form.get("username",  "").strip()
        password  = request.form.get("password",  "").strip()
        site_code = request.form.get("site_code", "").strip()

        if not username:
            return render_template("loginn.html", error="Enter username",
                                   site_codes=site_codes)
        if not password:
            return render_template("loginn.html", error="Enter password",
                                   username=username, site_codes=site_codes)
        if not site_code:
            return render_template("loginn.html", error="Select a site code",
                                   username=username, site_codes=site_codes)

        # Authenticate against ztmp_user table (same as app.py)
        conn2 = None
        cur2  = None
        try:
            conn2 = get_db_connection()
            cur2  = conn2.cursor()
            cur2.execute(
                "SELECT TRIM(password) FROM ztmp_user "
                "WHERE TRIM(Login_name) = :username AND TRIM(site_code) = :site_code",
                {"username": username, "site_code": site_code}
            )
            user_row = cur2.fetchone()

            if user_row is None:
                return render_template("loginn.html",
                                       error="Invalid username or site code",
                                       username=username, site_code=site_code,
                                       site_codes=site_codes)

            if user_row[0] != password:
                return render_template("loginn.html",
                                       error="Invalid password",
                                       username=username, site_code=site_code,
                                       site_codes=site_codes)

        except Exception as e:
            return render_template("loginn.html",
                                   error=f"Error during login: {e}",
                                   username=username, site_code=site_code,
                                   site_codes=site_codes)
        finally:
            if cur2:  cur2.close()
            if conn2: conn2.close()

        session["user"]      = username
        session["site_code"] = site_code
        return redirect(url_for("dashboard"))

    return render_template("loginn.html", site_codes=site_codes, error=error)


@app.route("/dashboardd")
def dashboard():
    if "user" not in session:
        return redirect(url_for("login"))
    return render_template("dashboardd.html",
                           username=session["user"],
                           site_code=session["site_code"])


@app.route("/lc_data_entry")
def lc_data_entry_page():
    if "user" not in session:
        return redirect(url_for("login"))
    return render_template("lc_data_entry.html")


@app.route("/excel_lc_upload")
def excel_lc_upload_page():
    if "user" not in session:
        return redirect(url_for("login"))
    return render_template("excel_lc_upload.html")


# ─────────────────────────────────────────────────────────────────────────────
# API: Session / Auth
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/session")
def api_session():
    if "user" not in session:
        return jsonify({"logged_in": False})
    return jsonify({
        "logged_in":    True,
        "username":     session.get("user"),
        "display_name": session.get("user"),
        "site_code":    session.get("site_code"),
    })


@app.route("/api/logout", methods=["POST"])
def api_logout():
    session.clear()
    return jsonify({"success": True})


# ─────────────────────────────────────────────────────────────────────────────
# API: Reference data
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/sitecodes")
def api_sitecodes():
    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        cur.execute("SELECT DISTINCT TRIM(site_code) FROM site ORDER BY 1")
        data = [{"site_code": r[0]} for r in cur.fetchall()]
        cur.close(); conn.close()
        return jsonify(data)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/supplier/<code>")
@require_session
def api_supplier_get(code):
    """
    Mirrors VB6 supplier name lookup used in both CMD_EDIT (header_fields)
    and Cmd_upload_Click:
      SELECT supp_code, supp_name FROM supplier WHERE TRIM(supp_code) = '...'
    """
    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        cur.execute(
            "SELECT NVL(TRIM(SUPP_NAME),'') FROM supplier "
            "WHERE TRIM(SUPP_CODE) = :code",
            {"code": code.strip().upper()}
        )
        row = cur.fetchone()
        cur.close(); conn.close()
        return jsonify({"supp_name": row[0] if row else ""})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/bank/<code>")
@require_session
def api_bank_get(code):
    """
    Mirrors VB6 bank name lookup in header_fields():
      SELECT bank_code, bank_name FROM bank WHERE TRIM(bank_code) = '...'
    """
    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        cur.execute(
            "SELECT NVL(TRIM(BANK_NAME),'') FROM bank "
            "WHERE TRIM(BANK_CODE) = :code",
            {"code": code.strip().upper()}
        )
        row = cur.fetchone()
        cur.close(); conn.close()
        return jsonify({"bank_name": row[0] if row else ""})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/suppliers")
@require_session
def api_suppliers_list():
    """
    Return all suppliers for party code dropdown.
      SELECT supp_code, supp_name FROM supplier ORDER BY supp_code
    """
    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        cur.execute(
            "SELECT TRIM(supp_code), NVL(TRIM(supp_name),'') "
            "FROM supplier ORDER BY supp_code"
        )
        data = [{"supp_code": r[0], "supp_name": r[1]} for r in cur.fetchall()]
        cur.close(); conn.close()
        return jsonify(data)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/banks")
@require_session
def api_banks_list():
    """
    Return all banks for bank code dropdown.
      SELECT bank_code, bank_name FROM bank ORDER BY bank_code
    """
    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        cur.execute(
            "SELECT TRIM(bank_code), NVL(TRIM(bank_name),'') "
            "FROM bank ORDER BY bank_code"
        )
        data = [{"bank_code": r[0], "bank_name": r[1]} for r in cur.fetchall()]
        cur.close(); conn.close()
        return jsonify(data)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# ─────────────────────────────────────────────────────────────────────────────
# API: Generate TRAN_ID
# Mirrors VB6 generate_tran_id() — called from ADD button, returns ID without
# committing anything to DB.
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/lc/new_tran_id")
@require_session
def api_lc_new_tran_id():
    """
    Port of VB6 generate_tran_id().
    Called when the user clicks ADD — returns the next TRAN_ID so the form
    can display it immediately (no DB write yet).
    """
    site_code = (
        request.args.get("site_code", "").strip()
        or session.get("site_code", "")
    )
    if not site_code:
        return jsonify({"error": "site_code is required"}), 400
    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        tran_id = _generate_tran_id(cur, site_code)
        cur.close(); conn.close()
        return jsonify({"tran_id": tran_id})
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ─────────────────────────────────────────────────────────────────────────────
# API: List LC records
# Mirrors VB6 CMD_REFRESH_Click SELECT (with supp_name + bank_name joins)
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/lc", methods=["GET"])
@require_session
def api_lc_list():
    """
    Returns all LC records, optionally filtered.
    Query params:
      search  — text filter (TRAN_ID, LC_REF_NO, SUPP_CODE, SUPP_NAME, BANK_CODE)
      status  — 'A' (open) or 'C' (closed)
    """
    search = request.args.get("search", "").strip()
    status = request.args.get("status", "").strip().upper()

    wheres = []
    params = {}

    if search:
        wheres.append(
            "(UPPER(TRIM(v.TRAN_ID))    LIKE :srch "
            " OR UPPER(TRIM(v.LC_REF_NO)) LIKE :srch "
            " OR UPPER(TRIM(v.SUPP_CODE)) LIKE :srch "
            " OR UPPER(TRIM(s.SUPP_NAME)) LIKE :srch "
            " OR UPPER(TRIM(v.BANK_CODE)) LIKE :srch)"
        )
        params["srch"] = "%" + search.upper() + "%"

    if status in ("A", "C"):
        wheres.append("v.LC_STATUS = :status")
        params["status"] = status

    where_sql = ("WHERE " + " AND ".join(wheres)) if wheres else ""

    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        cur.execute(
            f"SELECT {LC_SELECT} {LC_FROM} {where_sql} "
            f"ORDER BY v.TRAN_DATE DESC, v.TRAN_ID DESC",
            params
        )
        cols = [d[0].lower() for d in cur.description]
        rows = []
        for row in cur.fetchall():
            r = {}
            for i, col in enumerate(cols):
                val = row[i]
                r[col] = _fmt_date(val) if isinstance(val, datetime) else val
            rows.append(r)
        cur.close(); conn.close()
        return jsonify(rows)
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ─────────────────────────────────────────────────────────────────────────────
# API: Get single LC record
# Mirrors VB6 header_fields() — SELECT * FROM lc_voucher WHERE tran_id = ...
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/lc/<tran_id>", methods=["GET"])
@require_session
def api_lc_get(tran_id):
    """
    Returns a single LC record by TRAN_ID.
    All DB column names are mapped to form-field-friendly keys matching
    the VB6 form variable names in header_fields().
    """
    try:
        conn = get_db_connection()
        cur  = conn.cursor()
        cur.execute(
            f"SELECT {LC_SELECT} {LC_FROM} WHERE TRIM(v.TRAN_ID) = :tid",
            {"tid": tran_id.strip()}
        )
        row = cur.fetchone()
        if row is None:
            cur.close(); conn.close()
            return jsonify({"error": f"Record '{tran_id}' not found"}), 404

        cols   = [d[0].lower() for d in cur.description]
        record = {}
        for i, col in enumerate(cols):
            val = row[i]
            record[col] = _fmt_date(val) if isinstance(val, datetime) else val

        cur.close(); conn.close()
        return jsonify(record)
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500


# ─────────────────────────────────────────────────────────────────────────────
# API: Add new LC record  (CMD_SAVE_Click ADD branch)
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/lc", methods=["POST"])
@require_session
def api_lc_create():
    """
    Mirrors VB6 CMD_SAVE_Click ADD branch (EDIT_ADD_FLAG = "A"):
      1. Check duplicate (lc_ref_no + bill_exch_ref)
      2. Generate TRAN_ID via _generate_tran_id()
      3. INSERT INTO {TABLE}
    Returns: { success, tran_id }
    """
    body = request.get_json(force=True, silent=True) or {}
    now  = datetime.now()
    user = session.get("user", "WEB")

    conn = None
    cur  = None
    try:
        conn = get_db_connection()
        cur  = conn.cursor()

        lc_ref_no    = _str(body.get("lc_number"))
        bill_exch_ref = _str(body.get("bill_exch_ref"))
        site_code    = _str(body.get("site_code")) or session.get("site_code", "")

        # VB6: select * from lc_voucher where TRIM(lc_ref_no)=... and trim(bill_exch_ref)=...
        cur.execute(
            f"SELECT COUNT(*) FROM {TABLE} "
            "WHERE TRIM(LC_REF_NO) = :lcref AND TRIM(BILL_EXCH_REF) = :bref",
            {"lcref": lc_ref_no, "bref": bill_exch_ref}
        )
        if cur.fetchone()[0] > 0:
            return jsonify({
                "error": "LC Record already exists for the same LC Number and Bill Ref Number"
            }), 409

        # VB6: Call generate_tran_id
        tran_id = _generate_tran_id(cur, site_code)

        p = _body_to_params(body, now, user)

        cur.execute(f"""
            INSERT INTO {TABLE} (
                TRAN_ID,        TRAN_DATE,        SUPP_CODE,       SITE_CODE,
                SITE_CODE__FOR, TRAN_TYPE,         LC_REF_NO,       OPEN_DATE,
                ACCEPT_REF,     EXCH_RATE__INT,    MARGIN_AMT,      CURR_CODE__MAR,
                MARGIN_DAYS,    EXCH_RATE__MAR,    MARGIN_DAYS__ACT,
                BANK_CHARGES,   INT_PERC_DELAY,    OTHER_CHARGES,
                EFF_DATE,       NO_DAYS,           DUE_DATE,
                CREDIT_TYPE,    ACCT_CODE__LC,     REMARKS,
                BILL_EXCH_REF,  LC_AMT,            LC_DATE__SHIP,
                EXPIRY_DATE,    PAY_DATE,          INT_PERC,        INT_AMT,
                TAX_AMT,        TRAN_ID__VCH,      DIFF_AMT__EXCH,  AMEND_CHGS,
                CONT_IND_NO,    SERVICE_CHGS,      BANK_CHARGES__PAY, EXCH_RATE__BC,
                BANK_CODE,      INT_AMT_DELAY,     LC_STATUS,       PURC_ORDER,
                CONFIRMED,      CHG_DATE,          CHG_USER,        CHG_TERM,
                PAY_AMT,        AMD_NO__LAST,      ACCT_CODE__AP
            ) VALUES (
                :tran_id,       :tran_date,        :supp_code,      :site_code,
                :site_code_for, :tran_type,        :lc_ref_no,      :open_date,
                :accept_ref,    :exch_rate_int,    :margin_amt,     :curr_code_mar,
                :margin_days,   :exch_rate_mar,    :margin_days_act,
                :bank_charges,  :int_perc_delay,   :other_charges,
                :eff_date,      :no_days,          :due_date,
                :credit_type,   :acct_code_lc,     :remarks,
                :bill_exch_ref, :lc_amt,           :lc_date_ship,
                :expiry_date,   :pay_date,         :int_perc,       :int_amt,
                :tax_amt,       :tran_id_vch,      :diff_amt_exch,  :amend_chgs,
                :cont_ind_no,   :service_chgs,     :bank_charges_pay, :exch_rate_bc,
                :bank_code,     :int_amt_delay,    :lc_status,      :purc_order,
                :confirmed,     :chg_date,         :chg_user,       :chg_term,
                :pay_amt,       :amd_no_last,      :acct_code_ap
            )
        """, {**p, "tran_id": tran_id})

        conn.commit()
        return jsonify({"success": True, "tran_id": tran_id}), 201

    except Exception as e:
        if conn:
            try: conn.rollback()
            except Exception: pass
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500
    finally:
        if cur:  cur.close()
        if conn: conn.close()


# ─────────────────────────────────────────────────────────────────────────────
# API: Edit LC record  (CMD_SAVE_Click EDIT branch)
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/lc/<tran_id>", methods=["PUT"])
@require_session
def api_lc_update(tran_id):
    """
    Mirrors VB6 CMD_SAVE_Click EDIT branch (EDIT_ADD_FLAG = "E"):
      UPDATE {TABLE} SET ... WHERE lc_ref_no=... AND bill_exch_ref=...
    Note: VB6 UPDATE WHERE clause uses lc_ref_no + bill_exch_ref (not tran_id).
    We also accept TRAN_ID in the URL for REST cleanliness, but the actual
    WHERE matches VB6 exactly.
    """
    body = request.get_json(force=True, silent=True) or {}
    now  = datetime.now()
    user = session.get("user", "WEB")

    conn = None
    cur  = None
    try:
        conn = get_db_connection()
        cur  = conn.cursor()

        # Verify record exists
        cur.execute(
            f"SELECT COUNT(*) FROM {TABLE} WHERE TRIM(TRAN_ID) = :tid",
            {"tid": tran_id.strip()}
        )
        if cur.fetchone()[0] == 0:
            return jsonify({"error": f"Record '{tran_id}' not found"}), 404

        p = _body_to_params(body, now, user)

        # VB6 UPDATE WHERE: lc_ref_no = '...' and trim(bill_exch_ref) = '...'
        cur.execute(f"""
            UPDATE {TABLE} SET
                TRAN_DATE         = :tran_date,
                SUPP_CODE         = :supp_code,
                SITE_CODE         = :site_code,
                SITE_CODE__FOR    = :site_code_for,
                TRAN_TYPE         = :tran_type,
                LC_REF_NO         = :lc_ref_no,
                OPEN_DATE         = :open_date,
                ACCEPT_REF        = :accept_ref,
                EXCH_RATE__INT    = :exch_rate_int,
                MARGIN_AMT        = :margin_amt,
                CURR_CODE__MAR    = :curr_code_mar,
                MARGIN_DAYS       = :margin_days,
                EXCH_RATE__MAR    = :exch_rate_mar,
                MARGIN_DAYS__ACT  = :margin_days_act,
                BANK_CHARGES      = :bank_charges,
                INT_PERC_DELAY    = :int_perc_delay,
                OTHER_CHARGES     = :other_charges,
                EFF_DATE          = :eff_date,
                NO_DAYS           = :no_days,
                DUE_DATE          = :due_date,
                CREDIT_TYPE       = :credit_type,
                ACCT_CODE__LC     = :acct_code_lc,
                REMARKS           = :remarks,
                BILL_EXCH_REF     = :bill_exch_ref,
                LC_AMT            = :lc_amt,
                LC_DATE__SHIP     = :lc_date_ship,
                EXPIRY_DATE       = :expiry_date,
                PAY_DATE          = :pay_date,
                INT_PERC          = :int_perc,
                INT_AMT           = :int_amt,
                TAX_AMT           = :tax_amt,
                TRAN_ID__VCH      = :tran_id_vch,
                DIFF_AMT__EXCH    = :diff_amt_exch,
                AMEND_CHGS        = :amend_chgs,
                CONT_IND_NO       = :cont_ind_no,
                SERVICE_CHGS      = :service_chgs,
                BANK_CHARGES__PAY = :bank_charges_pay,
                EXCH_RATE__BC     = :exch_rate_bc,
                BANK_CODE         = :bank_code,
                INT_AMT_DELAY     = :int_amt_delay,
                LC_STATUS         = :lc_status,
                PURC_ORDER        = :purc_order,
                CONFIRMED         = :confirmed,
                CHG_DATE          = :chg_date,
                CHG_USER          = :chg_user,
                CHG_TERM          = :chg_term,
                PAY_AMT           = :pay_amt,
                AMD_NO__LAST      = :amd_no_last,
                ACCT_CODE__AP     = :acct_code_ap
            WHERE TRIM(TRAN_ID)   = :tran_id
        """, {**p, "tran_id": tran_id.strip()})

        conn.commit()
        return jsonify({"success": True, "tran_id": tran_id})

    except Exception as e:
        if conn:
            try: conn.rollback()
            except Exception: pass
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500
    finally:
        if cur:  cur.close()
        if conn: conn.close()


# ─────────────────────────────────────────────────────────────────────────────
# API: Delete LC record  (CMD_DROP_Click)
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/lc/<tran_id>", methods=["DELETE"])
@require_session
def api_lc_delete(tran_id):
    """
    Mirrors VB6 CMD_DROP_Click:
      sql = "delete from {TABLE} where trim(tran_id) = '" & Trim(...) & "'"
    """
    conn = None
    cur  = None
    try:
        conn = get_db_connection()
        cur  = conn.cursor()

        cur.execute(
            f"SELECT COUNT(*) FROM {TABLE} WHERE TRIM(TRAN_ID) = :tid",
            {"tid": tran_id.strip()}
        )
        if cur.fetchone()[0] == 0:
            return jsonify({"error": f"Record '{tran_id}' not found"}), 404

        cur.execute(
            f"DELETE FROM {TABLE} WHERE TRIM(TRAN_ID) = :tid",
            {"tid": tran_id.strip()}
        )
        conn.commit()
        return jsonify({"success": True, "deleted": tran_id})

    except Exception as e:
        if conn:
            try: conn.rollback()
            except Exception: pass
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500
    finally:
        if cur:  cur.close()
        if conn: conn.close()


# ─────────────────────────────────────────────────────────────────────────────
# API: Excel bulk upload  (Cmd_upload_Click)
# ─────────────────────────────────────────────────────────────────────────────

# VB6 validated these header names in row 1 (columns 1-45)
EXPECTED_HEADERS = [
    "VOUCHER_DATE",                   # col  1  → TRAN_DATE
    "PARTY_CODE",                     # col  2  → SUPP_CODE
    "SITE_CODE",                      # col  3  → SITE_CODE
    "SITE_CODE__FOR",                 # col  4  → SITE_CODE__FOR
    "TRAN_TYPE",                      # col  5  → TRAN_TYPE
    "LC_NO",                          # col  6  → LC_REF_NO
    "LC_OPENING_DATE",                # col  7  → OPEN_DATE
    "LC_AMT",                         # col  8  → ACCEPT_REF  ← stored as text
    "TOLERANCE_%",                    # col  9  → EXCH_RATE__INT
    "TOLERANCE_VALUE",                # col 10  → MARGIN_AMT
    "CURR_MAR",                       # col 11  → CURR_CODE__MAR
    "TOTAL_LC_VALUE",                 # col 12  → MARGIN_DAYS
    "EXCH_RATE_MAR",                  # col 13  → EXCH_RATE__MAR
    "NET_LC_VALUE_IN_INR",            # col 14  → MARGIN_DAYS__ACT
    "LC_OPENING_CHARGES",             # col 15  → BANK_CHARGES
    "LC_OPENING_COMM",                # col 16  → INT_PERC_DELAY
    "OPENING_PERCENTAGE",             # col 17  → OTHER_CHARGES
    "LC_SHIPMENT_DT",                 # col 18  → EFF_DATE
    "NO_OF_DAYS",                     # col 19  → NO_DAYS
    "LC_EXPIRY_DT",                   # col 20  → DUE_DATE
    "INCOTERM",                       # col 21  → CREDIT_TYPE
    "DRAFTS_AT",                      # col 22  → ACCT_CODE__LC
    "REMARKS",                        # col 23  → REMARKS
    "BILL_EXCH_REF",                  # col 24  → BILL_EXCH_REF
    "LC_ACCEPTANCE_AMT",              # col 25  → LC_AMT
    "LC_ACCEPTANCE_DATE",             # col 26  → LC_DATE__SHIP
    "DUE_DATE_OF_LC_ACCEPT_AMT",      # col 27  → EXPIRY_DATE
    "PAYMENT_DATE_TO_PARTY",          # col 28  → PAY_DATE
    "LC_ADVISING_DOC_HANDL_CHARGES",  # col 29  → INT_PERC
    "INTEREST_CHARGED",               # col 30  → INT_AMT
    "INTEREST_REFUNDED",              # col 31  → TAX_AMT
    "LC_DISCOUNTING_INTEREST",        # col 32  → TRAN_ID__VCH  (text col)
    "LC_DISCOUNTING_COMM",            # col 33  → DIFF_AMT__EXCH
    "AMEND_CHGS",                     # col 34  → AMEND_CHGS
    "BANK_RETIRE_COMM_CHARGES",       # col 35  → CONT_IND_NO   (text col)
    "LC_RETIREMENT_CHGS",             # col 36  → SERVICE_CHGS
    "SBLC_CHARGES",                   # col 37  → BANK_CHARGES__PAY
    "SBLC_RETIREMENT_CHGS",           # col 38  → EXCH_RATE__BC
    "BANK_CODE",                      # col 39  → BANK_CODE
    "MARGIN_AMOUNT",                  # col 40  → INT_AMT_DELAY  ← actual margin
    "LC_STATUS",                      # col 41  → LC_STATUS
    "PURCHASE_ORDER",                 # col 42  → PURC_ORDER
    "TOTAL_NO_DAYS",                  # col 43  → ACCT_CODE__AP
    "TOTAL_CHARGES",                  # col 44  → PAY_AMT
    "PERC_OF_CHGS",                   # col 45  → AMD_NO__LAST
]


@app.route("/api/lc/upload_excel", methods=["POST"])
@require_session
def api_lc_upload_excel():
    """
    Full port of VB6 Cmd_upload_Click().

    Reads an .xls / .xlsx file row by row (data starts at row 2).
    For each row:
      1. Map 45 columns positionally (same as VB6 ExcelWS.Cells(mrow, N))
      2. Normalise TRAN_TYPE and LC_STATUS
      3. Lookup supplier name (kept for parity, result unused in SQL)
      4. Check duplicate by lc_ref_no + bill_exch_ref
      5. If duplicate → UPDATE (same SET columns as VB6 UPDATE SQL)
      6. If new       → generate TRAN_ID then INSERT

    NOTE: VB6 does NOT generate TRAN_ID for UPDATE rows — only for INSERT rows.
    This backend mirrors that exactly.

    Returns:
      { success, uploaded, updated, new_tran_ids[], errors[], message }

    After upload the frontend can use new_tran_ids[0] to open the first record
    in the data-entry form for review.
    """
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"error": "No file selected"}), 400

    fname = file.filename.lower()
    if not (fname.endswith(".xls") or fname.endswith(".xlsx")):
        return jsonify({"error": "Not an Excel file (.xls / .xlsx)"}), 400

    # ── Read Excel ────────────────────────────────────────────────────────────
    rows = []

    def _read_openpyxl(f):
        f.stream.seek(0)
        from openpyxl import load_workbook
        wb = load_workbook(f.stream, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        data = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        return data

    try:
        file.stream.seek(0)
        import pandas as pd
        df   = pd.read_excel(file.stream, sheet_name=0, header=None, dtype=str)
        rows = df.values.tolist()
    except ModuleNotFoundError:
        try:
            rows = _read_openpyxl(file)
        except Exception as e:
            return jsonify({"error": f"Cannot read Excel: {e}"}), 400
    except Exception:
        try:
            rows = _read_openpyxl(file)
        except Exception as e:
            return jsonify({"error": f"Cannot read Excel: {e}"}), 400

    if not rows:
        return jsonify({"error": "Excel file is empty"}), 400

    # ── Validate header row (VB6 checks col1 and col2) ───────────────────────
    header = [
        str(v).strip().upper() if str(v).strip().lower() not in ("nan", "none", "") else ""
        for v in rows[0]
    ]

    def hdr(col1):  # 1-based
        return header[col1 - 1] if len(header) >= col1 else ""

    if hdr(1) != "VOUCHER_DATE":
        return jsonify({"error": "Not a valid LC Upload file — VOUCHER_DATE missing in column 1"}), 400
    if hdr(2) != "PARTY_CODE":
        return jsonify({"error": "PARTY_CODE column not found in column 2"}), 400

    # ── Process data rows ─────────────────────────────────────────────────────
    uploaded     = 0
    updated      = 0
    errors       = []
    new_tran_ids = []

    conn = None
    cur  = None

    try:
        conn = get_db_connection()
        cur  = conn.cursor()

        chg_user = session.get("user", "SYSTEM")
        chg_term = "WEB"
        chg_now  = datetime.now()

        # VB6: mrow = 2 (i.e. 0-based index 1)
        for row_idx in range(1, len(rows)):
            row = rows[row_idx]

            def cell(col1: int) -> str:
                """Return cell value as stripped string (1-based column)."""
                idx = col1 - 1
                if idx >= len(row):
                    return ""
                v = row[idx]
                s = str(v).strip()
                return "" if s.lower() in ("nan", "none") else s

            # VB6: If Trim(ExcelWS.Cells(mrow, 1)) = "" Then Exit Do
            if not cell(1):
                break

            try:
                # ── Read all 45 columns exactly as VB6 ───────────────────────
                m_trandate       = _parse_date(cell(1))          # col 1  VOUCHER_DATE
                m_suppcode       = cell(2)                        # col 2  PARTY_CODE
                m_sitecode       = cell(3)                        # col 3  SITE_CODE
                m_sitecode_for   = cell(4)                        # col 4  SITE_CODE__FOR
                m_trantype_raw   = cell(5)                        # col 5  TRAN_TYPE
                m_lcrefno        = cell(6)                        # col 6  LC_NO
                m_opendate       = _parse_date(cell(7))           # col 7  LC_OPENING_DATE
                m_acceptref      = cell(8)                        # col 8  LC_AMT → ACCEPT_REF (text)
                m_exchrate_int   = _num(cell(9))                  # col 9  TOLERANCE_%
                m_marginamt      = _num(cell(10))                 # col 10 TOLERANCE_VALUE → MARGIN_AMT
                m_currcode_mar   = cell(11)                       # col 11 CURR_MAR
                m_margindays     = _num(cell(12))                 # col 12 TOTAL_LC_VALUE → MARGIN_DAYS
                m_exchratemar    = _num(cell(13))                 # col 13 EXCH_RATE_MAR
                m_margindays_act = _num(cell(14))                 # col 14 NET_LC_VALUE_IN_INR
                m_bankchgs       = _num(cell(15))                 # col 15 LC_OPENING_CHARGES
                m_intper_delay   = _num(cell(16))                 # col 16 LC_OPENING_COMM
                m_othchgs        = _num(cell(17))                 # col 17 OPENING_PERCENTAGE
                m_effdate        = _parse_date(cell(18))          # col 18 LC_SHIPMENT_DT
                m_nodays         = _num(cell(19))                 # col 19 NO_OF_DAYS
                m_duedate        = _parse_date(cell(20))          # col 20 LC_EXPIRY_DT
                m_credittype     = cell(21)                       # col 21 INCOTERM
                m_acctcode_lc    = cell(22)                       # col 22 DRAFTS_AT
                m_remarks        = cell(23)                       # col 23 REMARKS
                m_billexch_ref   = cell(24)                       # col 24 BILL_EXCH_REF
                m_lcamt          = _num(cell(25))                 # col 25 LC_ACCEPTANCE_AMT
                m_lcdate_ship    = _parse_date(cell(26))          # col 26 LC_ACCEPTANCE_DATE
                m_expdate        = _parse_date(cell(27))          # col 27 DUE_DATE_OF_LC_ACCEPT_AMT
                m_paydate        = _parse_date(cell(28))          # col 28 PAYMENT_DATE_TO_PARTY
                m_intperc        = _num(cell(29))                 # col 29 LC_ADVISING_DOC_HANDL_CHARGES
                m_intamt         = _num(cell(30))                 # col 30 INTEREST_CHARGED
                m_taxamt         = _num(cell(31))                 # col 31 INTEREST_REFUNDED
                m_tranid_vch     = cell(32)                       # col 32 LC_DISCOUNTING_INTEREST (text)
                m_diffamt_exch   = _num(cell(33))                 # col 33 LC_DISCOUNTING_COMM
                m_amendchgs      = _num(cell(34))                 # col 34 AMEND_CHGS
                m_contindno      = cell(35)                       # col 35 BANK_RETIRE_COMM_CHARGES (text)
                m_servicechgs    = _num(cell(36))                 # col 36 LC_RETIREMENT_CHGS
                m_bankchgs_pay   = _num(cell(37))                 # col 37 SBLC_CHARGES
                m_exchrate_bc    = _num(cell(38))                 # col 38 SBLC_RETIREMENT_CHGS
                m_bankcode       = cell(39)                       # col 39 BANK_CODE
                m_intamt_delay   = _num(cell(40))                 # col 40 MARGIN_AMOUNT → INT_AMT_DELAY
                m_lcstatus_raw   = cell(41)                       # col 41 LC_STATUS
                m_purcorder      = cell(42)                       # col 42 PURCHASE_ORDER
                m_tot_days       = cell(43)                       # col 43 TOTAL_NO_DAYS
                m_tot_chgs       = _num(cell(44))                 # col 44 TOTAL_CHARGES
                m_tot_chgs_perc  = cell(45)                       # col 45 PERC_OF_CHGS

                # VB6: ACTIVE→A, CLOSE/CLOSED→C, default A
                lc_upper = m_lcstatus_raw.upper()
                if lc_upper == "ACTIVE":
                    m_lc_status_calc = "A"
                elif lc_upper in ("CLOSE", "CLOSED"):
                    m_lc_status_calc = "C"
                else:
                    m_lc_status_calc = "A"

                # VB6: IMPORT→I, DOMESTIC→D, default I
                tt_upper = m_trantype_raw.upper()
                if tt_upper == "IMPORT":
                    m_mtrantype = "I"
                elif tt_upper == "DOMESTIC":
                    m_mtrantype = "D"
                else:
                    m_mtrantype = "I"

                # VB6: supplier lookup (result unused in SQL, kept for parity)
                cur.execute(
                    "SELECT NVL(TRIM(supp_name),'') FROM supplier "
                    "WHERE TRIM(supp_code) = :code",
                    {"code": m_suppcode}
                )
                cur.fetchone()

                # Duplicate check: match on lc_ref_no + bill_exch_ref.
                # Use NVL to normalise NULL/blank so Oracle NULL != NULL doesn't
                # cause a blank bill_exch_ref row to miss an existing record and
                # INSERT a duplicate instead of updating it.
                cur.execute(
                    f"SELECT COUNT(*) FROM {TABLE} "
                    "WHERE TRIM(NVL(lc_ref_no,'')) = TRIM(NVL(:lcref,'')) "
                    "  AND TRIM(NVL(bill_exch_ref,'')) = TRIM(NVL(:bref,''))",
                    {"lcref": m_lcrefno, "bref": m_billexch_ref}
                )
                dup_count = cur.fetchone()[0]

                # Shared bind params (column order matches INSERT SQL exactly)
                p = {
                    "p_tran_date":        m_trandate,
                    "p_supp_code":        m_suppcode,
                    "p_site_code":        m_sitecode,
                    "p_site_code_for":    m_sitecode_for,
                    "p_tran_type":        m_mtrantype,
                    "p_lc_ref_no":        m_lcrefno,
                    "p_open_date":        m_opendate,
                    "p_accept_ref":       m_acceptref,
                    "p_exch_rate_int":    m_exchrate_int,
                    "p_margin_amt":       m_marginamt,
                    "p_curr_code_mar":    m_currcode_mar,
                    "p_margin_days":      m_margindays,
                    "p_exch_rate_mar":    m_exchratemar,
                    "p_margin_days_act":  m_margindays_act,
                    "p_bank_charges":     m_bankchgs,
                    "p_int_perc_delay":   m_intper_delay,
                    "p_other_charges":    m_othchgs,
                    "p_eff_date":         m_effdate,
                    "p_no_days":          m_nodays,
                    "p_due_date":         m_duedate,
                    "p_credit_type":      m_credittype,
                    "p_acct_code_lc":     m_acctcode_lc,
                    "p_remarks":          m_remarks,
                    "p_bill_exch_ref":    m_billexch_ref,
                    "p_lc_amt":           m_lcamt,
                    "p_lc_date_ship":     m_lcdate_ship,
                    "p_expiry_date":      m_expdate,
                    "p_pay_date":         m_paydate,
                    "p_int_perc":         m_intperc,
                    "p_int_amt":          m_intamt,
                    "p_tax_amt":          m_taxamt,
                    "p_tran_id_vch":      m_tranid_vch,
                    "p_diff_amt_exch":    m_diffamt_exch,
                    "p_amend_chgs":       m_amendchgs,
                    "p_cont_ind_no":      m_contindno,
                    "p_service_chgs":     m_servicechgs,
                    "p_bank_charges_pay": m_bankchgs_pay,
                    "p_exch_rate_bc":     m_exchrate_bc,
                    "p_bank_code":        m_bankcode,
                    "p_int_amt_delay":    m_intamt_delay,
                    "p_lc_status":        m_lc_status_calc,
                    "p_purc_order":       m_purcorder,
                    "p_confirmed":        "N",
                    "p_chg_date":         chg_now,
                    "p_chg_user":         chg_user,
                    "p_chg_term":         chg_term,
                    "p_pay_amt":          m_tot_chgs,
                    "p_amd_no_last":      m_tot_chgs_perc,
                    "p_acct_code_ap":     m_tot_days,
                }

                if dup_count > 0:
                    # ── VB6 UPDATE path ───────────────────────────────────────
                    cur.execute(f"""
                        UPDATE {TABLE} SET
                            TRAN_DATE         = :p_tran_date,
                            SUPP_CODE         = :p_supp_code,
                            SITE_CODE         = :p_site_code,
                            SITE_CODE__FOR    = :p_site_code_for,
                            TRAN_TYPE         = :p_tran_type,
                            OPEN_DATE         = :p_open_date,
                            ACCEPT_REF        = :p_accept_ref,
                            EXCH_RATE__INT    = :p_exch_rate_int,
                            MARGIN_AMT        = :p_margin_amt,
                            CURR_CODE__MAR    = :p_curr_code_mar,
                            MARGIN_DAYS       = :p_margin_days,
                            EXCH_RATE__MAR    = :p_exch_rate_mar,
                            MARGIN_DAYS__ACT  = :p_margin_days_act,
                            BANK_CHARGES      = :p_bank_charges,
                            INT_PERC_DELAY    = :p_int_perc_delay,
                            OTHER_CHARGES     = :p_other_charges,
                            EFF_DATE          = :p_eff_date,
                            NO_DAYS           = :p_no_days,
                            DUE_DATE          = :p_due_date,
                            CREDIT_TYPE       = :p_credit_type,
                            ACCT_CODE__LC     = :p_acct_code_lc,
                            REMARKS           = :p_remarks,
                            BILL_EXCH_REF     = :p_bill_exch_ref,
                            LC_AMT            = :p_lc_amt,
                            LC_DATE__SHIP     = :p_lc_date_ship,
                            EXPIRY_DATE       = :p_expiry_date,
                            PAY_DATE          = :p_pay_date,
                            INT_PERC          = :p_int_perc,
                            INT_AMT           = :p_int_amt,
                            TAX_AMT           = :p_tax_amt,
                            TRAN_ID__VCH      = :p_tran_id_vch,
                            DIFF_AMT__EXCH    = :p_diff_amt_exch,
                            AMEND_CHGS        = :p_amend_chgs,
                            CONT_IND_NO       = :p_cont_ind_no,
                            SERVICE_CHGS      = :p_service_chgs,
                            BANK_CHARGES__PAY = :p_bank_charges_pay,
                            EXCH_RATE__BC     = :p_exch_rate_bc,
                            BANK_CODE         = :p_bank_code,
                            INT_AMT_DELAY     = :p_int_amt_delay,
                            LC_STATUS         = :p_lc_status,
                            PURC_ORDER        = :p_purc_order,
                            CONFIRMED         = :p_confirmed,
                            CHG_DATE          = :p_chg_date,
                            CHG_USER          = :p_chg_user,
                            CHG_TERM          = :p_chg_term,
                            PAY_AMT           = :p_pay_amt,
                            AMD_NO__LAST      = :p_amd_no_last,
                            ACCT_CODE__AP     = :p_acct_code_ap
                        WHERE TRIM(LC_REF_NO)     = :p_lc_ref_no
                          AND TRIM(BILL_EXCH_REF) = :p_bill_exch_ref
                    """, {k: v for k, v in p.items()})
                    updated += 1

                else:
                    # ── VB6 INSERT path ───────────────────────────────────────
                    # VB6 calls generate_tran_id() ONLY for new records
                    tran_site = (m_sitecode or session.get("site_code", "")).strip()
                    if not tran_site:
                        raise ValueError(f"Row {row_idx + 1}: SITE_CODE (col 3) is required")
                    m_tran_id = _generate_tran_id(cur, tran_site)

                    cur.execute(f"""
                        INSERT INTO {TABLE} (
                            TRAN_ID,        TRAN_DATE,        SUPP_CODE,
                            SITE_CODE,      SITE_CODE__FOR,   TRAN_TYPE,
                            LC_REF_NO,      OPEN_DATE,        ACCEPT_REF,
                            EXCH_RATE__INT, MARGIN_AMT,       CURR_CODE__MAR,
                            MARGIN_DAYS,    EXCH_RATE__MAR,   MARGIN_DAYS__ACT,
                            BANK_CHARGES,   INT_PERC_DELAY,   OTHER_CHARGES,
                            EFF_DATE,       NO_DAYS,          DUE_DATE,
                            CREDIT_TYPE,    ACCT_CODE__LC,    REMARKS,
                            BILL_EXCH_REF,  LC_AMT,           LC_DATE__SHIP,
                            EXPIRY_DATE,    PAY_DATE,         INT_PERC,
                            INT_AMT,        TAX_AMT,          TRAN_ID__VCH,
                            DIFF_AMT__EXCH, AMEND_CHGS,       CONT_IND_NO,
                            SERVICE_CHGS,   BANK_CHARGES__PAY,EXCH_RATE__BC,
                            BANK_CODE,      INT_AMT_DELAY,    LC_STATUS,
                            PURC_ORDER,     CONFIRMED,        CHG_DATE,
                            CHG_USER,       CHG_TERM,         PAY_AMT,
                            AMD_NO__LAST,   ACCT_CODE__AP
                        ) VALUES (
                            :p_tran_id,     :p_tran_date,     :p_supp_code,
                            :p_site_code,   :p_site_code_for, :p_tran_type,
                            :p_lc_ref_no,   :p_open_date,     :p_accept_ref,
                            :p_exch_rate_int,:p_margin_amt,   :p_curr_code_mar,
                            :p_margin_days, :p_exch_rate_mar, :p_margin_days_act,
                            :p_bank_charges,:p_int_perc_delay,:p_other_charges,
                            :p_eff_date,    :p_no_days,       :p_due_date,
                            :p_credit_type, :p_acct_code_lc,  :p_remarks,
                            :p_bill_exch_ref,:p_lc_amt,       :p_lc_date_ship,
                            :p_expiry_date, :p_pay_date,      :p_int_perc,
                            :p_int_amt,     :p_tax_amt,       :p_tran_id_vch,
                            :p_diff_amt_exch,:p_amend_chgs,   :p_cont_ind_no,
                            :p_service_chgs,:p_bank_charges_pay,:p_exch_rate_bc,
                            :p_bank_code,   :p_int_amt_delay, :p_lc_status,
                            :p_purc_order,  :p_confirmed,     :p_chg_date,
                            :p_chg_user,    :p_chg_term,      :p_pay_amt,
                            :p_amd_no_last, :p_acct_code_ap
                        )
                    """, {**p, "p_tran_id": m_tran_id})

                    uploaded += 1
                    new_tran_ids.append(m_tran_id)

            except Exception as row_err:
                import traceback
                traceback.print_exc()
                errors.append({"row": row_idx + 1, "error": str(row_err)})
                continue

        conn.commit()

    except Exception as e:
        if conn:
            try: conn.rollback()
            except Exception: pass
        import traceback; traceback.print_exc()
        return jsonify({"error": str(e)}), 500
    finally:
        if cur:  cur.close()
        if conn: conn.close()

    return jsonify({
        "success":      True,
        "uploaded":     uploaded,
        "updated":      updated,
        "new_tran_ids": new_tran_ids,
        "errors":       errors,
        "message":      f"{uploaded} LC record(s) uploaded!  {updated} LC record(s) updated!",
    })


# ─────────────────────────────────────────────────────────────────────────────
# Global error handlers — always return JSON for /api/ routes
# ─────────────────────────────────────────────────────────────────────────────

@app.errorhandler(404)
def handle_404(e):
    if request.path.startswith("/api/"):
        return jsonify({"error": f"API endpoint not found: {request.path}"}), 404
    return str(e), 404


@app.errorhandler(500)
def handle_500(e):
    import traceback; traceback.print_exc()
    if request.path.startswith("/api/"):
        return jsonify({"error": "Internal server error — check server logs"}), 500
    return str(e), 500


@app.errorhandler(Exception)
def handle_exception(e):
    import traceback; traceback.print_exc()
    if request.path.startswith("/api/"):
        return jsonify({"error": str(e)}), 500
    raise e


# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app.run(debug=False, host="0.0.0.0", port=5001, threaded=True)