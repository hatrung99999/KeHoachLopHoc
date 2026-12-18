import argparse
import base64
import json
import mimetypes
import os
import re
import unicodedata
from datetime import datetime
import pandas as pd


def load_logo_data_uri(logo_path: str) -> str:
    """Đọc file logo và mã hóa Data URI để nhúng trực tiếp vào index.html."""
    candidates = [logo_path]
    if logo_path == "input/Logo.jpg":
        candidates.extend(["input/logo.jpg", "input/Logo.png", "input/logo.png"])
    for p in candidates:
        if p and os.path.exists(p):
            mime, _ = mimetypes.guess_type(p)
            mime = mime or "image/jpeg"
            with open(p, "rb") as f:
                b64 = base64.b64encode(f.read()).decode("ascii")
            return f"data:{mime};base64,{b64}"
    return ""


def norm_str(val):
    if pd.isna(val) or val is None:
        return ""
    s = unicodedata.normalize("NFC", str(val)).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    return re.sub(r"\s+", " ", s)


def to_int(val):
    if pd.isna(val) or val is None or val == "":
        return 0
    try:
        return int(round(float(val)))
    except (ValueError, TypeError):
        return 0


def fmt_date(val):
    if pd.isna(val) or val is None or str(val).strip() == "":
        return ""
    try:
        dt = pd.to_datetime(val)
        return dt.strftime("%Y-%m-%d")
    except Exception:
        return norm_str(val)


def process_excel_to_json(source_path, out_dir, auth_url="", write_json=True, logo_path="input/Logo.jpg"):
    os.makedirs(out_dir, exist_ok=True)
    json_path = os.path.join(out_dir, "data.json")
    records = []

    if write_json:
        # 1. Đọc 4 sheet với header tại dòng 2 (header=1) và ép kiểu str cho mã
        df_dv = pd.read_excel(source_path, sheet_name="01_DM_DON_VI", header=1, dtype=str)
        df_ct = pd.read_excel(source_path, sheet_name="02_DIM_CHUONG_TRINH", header=1, dtype=str)
        df_kh = pd.read_excel(source_path, sheet_name="03_KE_HOACH_LOP", header=1, dtype=str)
        df_tt = pd.read_excel(source_path, sheet_name="04_NHAP_LIEU_THUC_TE", header=1, dtype=str)
    else:
        df_dv = df_ct = df_kh = df_tt = pd.DataFrame()

    # 2. Chuẩn hóa 01_DM_DON_VI
    units = []
    unit_map = {}
    for _, r in df_dv.iterrows():
        ma_dv = norm_str(r.get("Ma_Don_Vi"))
        if not ma_dv:
            continue
        ten_dv = norm_str(r.get("Ten_Don_Vi"))
        khoi = norm_str(r.get("Khu_Vuc_Khoi")) or "Đơn vị mở rộng / Khác"
        item = {
            "ma_dv": ma_dv,
            "ky_hieu": norm_str(r.get("Ky_Hieu")) or ma_dv,
            "ten_dv": ten_dv,
            "khoi": khoi,
            "trang_thai": norm_str(r.get("Trang_Thai")) or "Đang hoạt động",
        }
        units.append(item)
        unit_map[ma_dv] = item

    # 3. Chuẩn hóa 02_DIM_CHUONG_TRINH (Quy tắc 3: Doi_Tuong fallback sang Mo_Ta_Lop_Hoc)
    programs = []
    prog_map = {}
    for _, r in df_ct.iterrows():
        ma_ct = norm_str(r.get("Ma_Chuong_Trinh"))
        if not ma_ct:
            continue
        doi_tuong_raw = norm_str(r.get("Doi_Tuong"))
        mo_ta_raw = norm_str(r.get("Mo_Ta_Lop_Hoc"))
        doi_tuong_hien_thi = doi_tuong_raw if doi_tuong_raw else (mo_ta_raw or "Chưa cập nhật đối tượng")
        nguon_dt = "Doi_Tuong" if doi_tuong_raw else "Mo_Ta_Lop_Hoc"

        item = {
            "ma_ct": ma_ct,
            "ten_ct": norm_str(r.get("Ten_Chuong_Trinh")),
            "mo_ta": mo_ta_raw,
            "doi_tuong": doi_tuong_hien_thi,
            "nguon_doi_tuong": nguon_dt,
            "tong_so_lop_kh": to_int(r.get("Tong_So_Lop_KH")),
            "cb_phu_trach": norm_str(r.get("Can_Bo_Phu_Trach_CT")),
            "trang_thai": norm_str(r.get("Trang_Thai")) or "Kế hoạch",
        }
        programs.append(item)
        prog_map[ma_ct] = item

    # 4. Chuẩn hóa & Gom nhóm 03_KE_HOACH_LOP theo Ma_Lop duy nhất (tránh nhân đôi lớp Kết hợp)
    class_groups = {}
    unscheduled_programs = []

    for _, r in df_kh.iterrows():
        ma_ct = norm_str(r.get("Ma_Chuong_Trinh"))
        ma_lop = norm_str(r.get("Ma_Lop"))
        hinh_thuc = norm_str(r.get("Hinh_Thuc_To_Chuc"))
        ngay_bd = fmt_date(r.get("Ngay_Bat_Dau"))
        ngay_kt = fmt_date(r.get("Ngay_Ket_Thuc"))
        dia_diem = norm_str(r.get("Dia_Diem_Nen_Tang"))
        cbql = norm_str(r.get("CBQL"))

        if not ma_lop:
            if ma_ct:
                unscheduled_programs.append({
                    "ma_ct": ma_ct,
                    "ten_ct": prog_map.get(ma_ct, {}).get("ten_ct", ma_ct),
                    "doi_tuong": prog_map.get(ma_ct, {}).get("doi_tuong", ""),
                })
            continue

        if ma_lop not in class_groups:
            thang = 0
            quy = ""
            if ngay_bd:
                try:
                    m = int(ngay_bd.split("-")[1])
                    thang = m
                    quy = f"Q{(m - 1) // 3 + 1}"
                except Exception:
                    pass
            class_groups[ma_lop] = {
                "ma_lop": ma_lop,
                "ma_ct": ma_ct,
                "hinh_thuc_set": [],
                "ngay_bat_dau": ngay_bd,
                "ngay_ket_thuc": ngay_kt,
                "thang": thang,
                "quy": quy,
                "dia_diem_list": [],
                "cbql": cbql,
            }

        grp = class_groups[ma_lop]
        if hinh_thuc and hinh_thuc not in grp["hinh_thuc_set"]:
            grp["hinh_thuc_set"].append(hinh_thuc)
        if dia_diem:
            label = f"{dia_diem} ({hinh_thuc})" if len(grp["hinh_thuc_set"]) > 1 or hinh_thuc else dia_diem
            if dia_diem not in [x.split(" (")[0] for x in grp["dia_diem_list"]]:
                grp["dia_diem_list"].append(label)
        if not grp["ngay_bat_dau"] and ngay_bd:
            grp["ngay_bat_dau"] = ngay_bd
        if not grp["ngay_ket_thuc"] and ngay_kt:
            grp["ngay_ket_thuc"] = ngay_kt

    classes = []
    class_map = {}
    for ma_lop, grp in class_groups.items():
        ht_set = grp["hinh_thuc_set"]
        if "Trực tiếp" in ht_set and "Trực tuyến" in ht_set:
            ht_final = "Kết hợp"
        elif ht_set:
            ht_final = ht_set[0]
        else:
            ht_final = "Trực tiếp"

        item = {
            "ma_lop": ma_lop,
            "ma_ct": grp["ma_ct"],
            "hinh_thuc": ht_final,
            "ngay_bat_dau": grp["ngay_bat_dau"],
            "ngay_ket_thuc": grp["ngay_ket_thuc"],
            "thang": grp["thang"],
            "quy": grp["quy"],
            "dia_diem": " | ".join(grp["dia_diem_list"]) if grp["dia_diem_list"] else "Chưa cập nhật địa điểm",
            "cbql": grp["cbql"],
        }
        classes.append(item)
        class_map[ma_lop] = item

    # 5. Chuẩn hóa 04_NHAP_LIEU_THUC_TE
    records = []
    for _, r in df_tt.iterrows():
        ma_lop = norm_str(r.get("Ma_Lop"))
        ma_dv = norm_str(r.get("Ma_DV"))
        if not ma_lop or not ma_dv:
            continue

        kh_tt = to_int(r.get("KH_Truc_Tiep"))
        kh_on = to_int(r.get("KH_Truc_Tuyen"))
        tt_tt = to_int(r.get("TT_Truc_Tiep"))
        tt_on = to_int(r.get("TT_Truc_Tuyen"))
        vang_tt = max(0, kh_tt - tt_tt)
        vang_on = max(0, kh_on - tt_on)

        cls_info = class_map.get(ma_lop, {})
        ma_ct = cls_info.get("ma_ct", ma_lop.split("/")[0])

        records.append({
            "id": to_int(r.get("ID")),
            "ma_lop": ma_lop,
            "ma_ct": ma_ct,
            "hinh_thuc": norm_str(r.get("Hinh_Thuc_Lop")) or cls_info.get("hinh_thuc", ""),
            "ma_dv": ma_dv,
            "kh_tt": kh_tt,
            "kh_on": kh_on,
            "tt_tt": tt_tt,
            "tt_on": tt_on,
            "vang_tt": vang_tt,
            "vang_on": vang_on,
            "canh_bao": norm_str(r.get("Canh_Bao_Doi_Soat")),
        })

    logo_uri = load_logo_data_uri(logo_path)
    if logo_uri:
        logo_header_html = (
            '<div class="w-10 h-10 rounded-[3px] overflow-hidden border border-white/90 bg-[#AF0B35] flex items-center justify-center shrink-0">'
            f'<img src="{logo_uri}" alt="Logo Agribank" class="w-full h-full object-cover scale-[1.14]" />'
            '</div>'
        )
        logo_auth_html = (
            '<div class="w-11 h-11 rounded-[4px] overflow-hidden border border-slate-200 bg-[#AF0B35] flex items-center justify-center shrink-0 shadow-sm">'
            f'<img src="{logo_uri}" alt="Logo Agribank" class="w-full h-full object-cover scale-[1.14]" />'
            '</div>'
        )
        favicon_html = f'<link rel="icon" href="{logo_uri}" />'
    else:
        logo_header_html = (
            '<div class="w-11 h-11 rounded-xl bg-white/95 text-[#AE1C3F] font-display font-extrabold flex items-center justify-center text-lg shadow-md ring-2 ring-white/25 shrink-0">'
            'AB'
            '</div>'
        )
        logo_auth_html = (
            '<div class="w-12 h-12 rounded-2xl bg-rose-50 text-[#AE1C3F] flex items-center justify-center shrink-0 border border-rose-200">'
            '<i data-lucide="shield-check" class="w-6 h-6"></i>'
            '</div>'
        )
        favicon_html = ""

    html_output = (
        HTML_TEMPLATE
        .replace("__AUTH_ENABLED__", "true" if auth_url else "false")
        .replace("__AUTH_WEB_APP_URL__", json.dumps(auth_url or ""))
        .replace("__FAVICON_TAG__", favicon_html)
        .replace("__LOGO_HEADER_HTML__", logo_header_html)
        .replace("__LOGO_AUTH_HTML__", logo_auth_html)
    )
    html_path = os.path.join(out_dir, "index.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_output)

    if write_json:
        payload = {
            "meta": {
                "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "source_file": os.path.basename(source_path),
                "kpi_formula": "TT / KH (Phương án B)",
                "total_units": len(units),
                "total_programs": len(programs),
                "total_classes": len(classes),
                "total_records": len(records),
            },
            "units": units,
            "programs": programs,
            "classes": classes,
            "unscheduled_programs": unscheduled_programs,
            "records": records,
        }
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
        print(f"[THÀNH CÔNG] Đã xuất bản Dashboard tại thư mục '{out_dir}/':")
        print(f"  - {json_path} ({os.path.getsize(json_path):,} bytes | {len(records):,} bản ghi)")
    else:
        if os.path.exists(json_path):
            os.remove(json_path)
            print(f"[BẢO MẬT] Đã xóa {json_path} khỏi thư mục xuất bản (--no-json).")
        print(f"[THÀNH CÔNG] Đã xuất bản Dashboard chế độ Auth tại thư mục '{out_dir}/':")

    print(f"  - {html_path} ({os.path.getsize(html_path):,} bytes | Auth={'ON' if auth_url else 'OFF'})")


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Dashboard Quản lý Đào tạo Agribank 2026 - TĐTCB</title>
  __FAVICON_TAG__
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Plus+Jakarta+Sans:wght@600;700;800&display=swap" rel="stylesheet" />
  <script src="https://cdn.tailwindcss.com"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
  <script src="https://unpkg.com/lucide@latest"></script>
  <style>
    :root {
      --color-primary: #AE1C3F;
      --color-primary-dark: #881337;
      --color-primary-soft: #FFF1F2;
      --color-primary-border: #FECDD3;
      --color-success: #0F5132;
      --color-success-mid: #10B981;
      --color-success-soft: #ECFDF5;
      --color-warning: #B45309;
      --color-warning-mid: #F59E0B;
      --color-warning-soft: #FFFBEB;
      --color-info: #0369A1;
      --color-info-mid: #0EA5E9;
      --color-info-soft: #F0F9FF;
      --color-canvas: #F1F5F9;
      --color-surface: #FFFFFF;
      --color-surface-subtle: #F8FAFC;
      --color-border: #E2E8F0;
      --color-border-strong: #CBD5E1;
      --color-text: #0F172A;
      --color-text-secondary: #334155;
      --color-text-muted: #475569;
      --radius-card: 16px;
      --radius-control: 10px;
      --shadow-card: 0 1px 2px 0 rgba(15, 23, 42, 0.05);
      --shadow-card-hover: 0 10px 24px -6px rgba(15, 23, 42, 0.09), 0 4px 10px -6px rgba(15, 23, 42, 0.04);
      --ease-out: cubic-bezier(0.16, 1, 0.3, 1);
      --agri-red: var(--color-primary);
      --agri-dark: var(--color-primary-dark);
      --agri-green: var(--color-success);
      --agri-emerald: var(--color-success-mid);
      --agri-amber: var(--color-warning);
      --canvas-bg: var(--color-canvas);
    }
    html { scroll-behavior: smooth; }
    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
      background-color: var(--color-canvas);
      color: var(--color-text);
      line-height: 1.5;
      overflow-x: clip;
    }
    h1, h2, h3, h4, .font-display {
      font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
      text-wrap: balance;
    }
    .tabular-nums { font-variant-numeric: tabular-nums; }
    .wrap-anywhere { overflow-wrap: anywhere; }
    .bg-agri-gradient {
      background: #AF0B35;
    }
    .text-agri { color: var(--color-primary); }
    .border-agri { border-color: var(--color-primary); }
    .exec-card {
      background: var(--color-surface);
      border: 1px solid var(--color-border);
      border-radius: var(--radius-card);
      box-shadow: var(--shadow-card);
      transition: transform 0.2s var(--ease-out), box-shadow 0.2s var(--ease-out), border-color 0.2s var(--ease-out);
      scroll-margin-top: 136px;
    }
    .exec-card:hover {
      transform: translateY(-1px);
      box-shadow: var(--shadow-card-hover);
      border-color: var(--color-border-strong);
    }
    button, a, select, input, [role="button"], .th-sort {
      touch-action: manipulation;
    }
    select {
      max-width: 100%;
      min-width: 0;
      text-overflow: ellipsis;
    }
    button, [role="button"], .th-sort, label[for] {
      cursor: pointer;
    }
    button:focus-visible, a:focus-visible, select:focus-visible, input:focus-visible, [tabindex]:focus-visible, .th-sort:focus-visible {
      outline: 2px solid var(--color-primary);
      outline-offset: 2px;
    }
    .tab-btn {
      position: relative;
      color: var(--color-text-muted);
      font-weight: 600;
      transition: color 0.15s ease, background-color 0.15s ease;
    }
    .tab-btn:hover { color: var(--color-text); background: var(--color-surface-subtle); }
    .tab-btn.tab-active {
      color: var(--color-primary);
      background: var(--color-primary-soft);
    }
    .tab-btn.tab-active::after {
      content: "";
      position: absolute;
      left: 0; right: 0; bottom: 0;
      height: 3px;
      background: linear-gradient(90deg, var(--color-primary), var(--color-primary-dark));
      border-radius: 3px 3px 0 0;
    }
    .table-sticky th {
      position: sticky;
      top: 0;
      z-index: 10;
      background: var(--color-surface-subtle);
      box-shadow: inset 0 -1px 0 var(--color-border);
      color: var(--color-text-secondary);
    }
    .th-sort { user-select: none; transition: background-color 0.15s ease, color 0.15s ease; }
    .th-sort:hover { background: #F1F5F9; color: var(--color-primary); }
    .glass-bar {
      background: rgba(255, 255, 255, 0.94);
      backdrop-filter: blur(12px);
      -webkit-backdrop-filter: blur(12px);
    }
    .pill-active {
      background: linear-gradient(135deg, var(--color-primary) 0%, var(--color-primary-dark) 100%);
      color: #FFFFFF;
      border-color: transparent;
      box-shadow: 0 2px 6px rgba(174, 28, 63, 0.25);
    }
    .skeleton-pulse {
      background: linear-gradient(90deg, #E2E8F0 25%, #F1F5F9 50%, #E2E8F0 75%);
      background-size: 200% 100%;
      animation: shimmer 1.4s infinite;
    }
    @keyframes shimmer {
      0% { background-position: 200% 0; }
      100% { background-position: -200% 0; }
    }
    @media (prefers-reduced-motion: reduce) {
      html { scroll-behavior: auto; }
      *, *::before, *::after {
        animation-duration: 0.01ms !important;
        animation-iteration-count: 1 !important;
        transition-duration: 0.01ms !important;
      }
      .exec-card:hover { transform: none; }
    }
    ::-webkit-scrollbar { width: 7px; height: 7px; }
    ::-webkit-scrollbar-thumb { background: var(--color-border-strong); border-radius: 9999px; }
    ::-webkit-scrollbar-thumb:hover { background: #94A3B8; }
  </style>
</head>
<body class="min-h-screen flex flex-col antialiased">
  <a href="#app-main" class="sr-only focus:not-sr-only focus:fixed focus:top-3 focus:left-3 focus:z-50 focus:px-4 focus:py-2 focus:rounded-xl focus:bg-[#AE1C3F] focus:text-white focus:text-xs focus:font-bold focus:shadow-lg">
    Chuyển nhanh tới nội dung chính
  </a>

  <!-- TOP EXECUTIVE HEADER -->
  <header class="bg-agri-gradient text-white shadow-lg">
    <div class="max-w-[1640px] mx-auto px-4 sm:px-6 py-3.5 flex flex-wrap items-center justify-between gap-3">
      <div class="flex items-center gap-3.5">
        __LOGO_HEADER_HTML__
        <div>
          <div class="flex items-center gap-2">
            <h1 class="text-base sm:text-xl font-bold tracking-tight">HỆ THỐNG THEO DÕI ĐÀO TẠO AGRIBANK 2026</h1>
            <span class="hidden md:inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold bg-white/15 text-rose-50 border border-white/20">
              <i data-lucide="sparkles" class="w-3 h-3"></i> Executive BI
            </span>
          </div>
          <p class="text-xs text-rose-100/90 mt-0.5">Trường Đào tạo Cán bộ (TĐTCB) • Theo dõi tách bạch Trực tiếp &amp; Trực tuyến</p>
        </div>
      </div>

      <div class="flex flex-wrap items-center gap-2 text-xs">
        <span id="auth-user-pill" class="hidden inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full bg-white/15 border border-white/25 text-white font-semibold">
          <i data-lucide="user-check" class="w-3.5 h-3.5"></i>
          <span id="auth-user-label"></span>
        </span>
        <span id="data-source-badge" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full bg-black/20 border border-white/20 text-rose-50 font-medium">
          <i data-lucide="database" class="w-3.5 h-3.5"></i>
          <span>Đang khởi tạo...</span>
        </span>
        <button id="btn-auth-refresh" onclick="refreshAuthSession()" class="hidden inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-white/15 hover:bg-white/25 text-white font-semibold transition border border-white/20">
          <i data-lucide="refresh-cw" class="w-3.5 h-3.5"></i>
          <span>Làm mới</span>
        </button>
        <label id="upload-label" class="cursor-pointer inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-white text-[#AE1C3F] font-semibold hover:bg-rose-50 transition shadow-sm">
          <i data-lucide="upload" class="w-3.5 h-3.5"></i>
          <span>Nạp Excel / JSON</span>
          <input type="file" id="file-uploader" accept=".xlsx,.xls,.json" class="hidden" />
        </label>
        <button id="btn-export-excel" class="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-[#0F5132] hover:bg-emerald-800 text-white font-semibold transition shadow-sm border border-emerald-500/30">
          <i data-lucide="file-spreadsheet" class="w-3.5 h-3.5"></i>
          <span>Xuất báo cáo Excel</span>
        </button>
        <button id="btn-auth-logout" onclick="logoutAuthSession()" class="hidden inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-black/25 hover:bg-black/40 text-white font-semibold transition border border-white/20">
          <i data-lucide="log-out" class="w-3.5 h-3.5"></i>
          <span>Đăng xuất</span>
        </button>
      </div>
    </div>

    <!-- NAVIGATION TABS -->
    <nav id="main-nav" aria-label="Chuyển góc nhìn Dashboard" class="bg-white border-b border-slate-200">
      <div role="tablist" class="max-w-[1640px] mx-auto px-4 sm:px-6 flex gap-1 overflow-x-auto">
        <button id="tab-btn-mgmt" role="tab" aria-selected="true" onclick="switchTab('mgmt')" class="tab-btn tab-active px-4 sm:px-5 py-3 text-sm inline-flex items-center gap-2 whitespace-nowrap shrink-0">
          <i data-lucide="bar-chart-3" class="w-4 h-4 shrink-0"></i>
          <span>1. Góc nhìn Quản lý (TĐTCB) - Điều hành &amp; Hiệu suất</span>
        </button>
        <button id="tab-btn-unit" role="tab" aria-selected="false" onclick="switchTab('unit')" class="tab-btn px-4 sm:px-5 py-3 text-sm inline-flex items-center gap-2 whitespace-nowrap shrink-0">
          <i data-lucide="calendar-range" class="w-4 h-4 shrink-0"></i>
          <span>2. Góc nhìn Đơn vị - Cổng tra cứu Kế hoạch theo Tháng</span>
        </button>
      </div>
    </nav>
  </header>

  <!-- MÀN HÌNH ĐĂNG NHẬP PHÂN QUYỀN (KHI AUTH_CONFIG.enabled = true) -->
  <section id="auth-screen" class="hidden flex-1 flex items-center justify-center px-4 py-10">
    <div class="w-full max-w-md exec-card p-6 sm:p-8 space-y-6 border-t-4 border-t-[#AE1C3F]">
      <div class="flex items-center gap-3">
        __LOGO_AUTH_HTML__
        <div>
          <h2 class="text-lg font-extrabold text-slate-900">Đăng nhập Cổng Đào tạo 2026</h2>
          <p class="text-xs text-slate-500 mt-0.5">Mỗi đơn vị đăng nhập bằng tài khoản riêng để xem Kế hoạch đào tạo</p>
        </div>
      </div>

      <form id="auth-login-form" onsubmit="handleAuthLogin(event)" class="space-y-4">
        <div class="space-y-1.5">
          <label for="auth-username" class="block text-xs font-bold uppercase tracking-wide text-slate-700">Tên đăng nhập (Mã đơn vị)</label>
          <div class="relative">
            <i data-lucide="user" class="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"></i>
            <input id="auth-username" type="text" required autocomplete="username" placeholder="VD: 1200, TTTM, TTTT hoặc ADMIN" class="w-full pl-9 pr-3 py-2.5 rounded-xl border border-slate-200 text-sm font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]" />
          </div>
        </div>

        <div class="space-y-1.5">
          <label for="auth-password" class="block text-xs font-bold uppercase tracking-wide text-slate-700">Mật khẩu</label>
          <div class="relative">
            <i data-lucide="lock" class="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"></i>
            <input id="auth-password" type="password" required autocomplete="current-password" placeholder="Nhập mật khẩu được TĐTCB cấp..." class="w-full pl-9 pr-10 py-2.5 rounded-xl border border-slate-200 text-sm font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]" />
            <button type="button" onclick="toggleAuthPassVis()" aria-label="Hiện hoặc ẩn mật khẩu" class="absolute right-2.5 top-1/2 -translate-y-1/2 p-1 rounded-lg text-slate-400 hover:text-slate-700">
              <i id="auth-eye-icon" data-lucide="eye" class="w-4 h-4"></i>
            </button>
          </div>
        </div>

        <div id="auth-error" class="hidden rounded-xl border border-rose-200 bg-rose-50 px-3.5 py-2.5 text-xs font-semibold text-[#AE1C3F]"></div>

        <button id="auth-submit-btn" type="submit" class="w-full inline-flex items-center justify-center gap-2 py-2.5 px-4 rounded-xl bg-agri-gradient text-white text-sm font-bold shadow-sm hover:opacity-95 transition">
          <i data-lucide="log-in" class="w-4 h-4"></i>
          <span>Đăng nhập hệ thống</span>
        </button>
      </form>

      <div class="pt-3 border-t border-slate-100 text-[11px] text-slate-500 flex items-start gap-2">
        <i data-lucide="info" class="w-4 h-4 text-slate-400 shrink-0 mt-0.5"></i>
        <span>Dữ liệu được phân quyền trực tiếp từ máy chủ Google Sheets của TĐTCB. Liên hệ Quản trị viên TĐTCB nếu cần cấp mới hoặc đặt lại mật khẩu.</span>
      </div>
    </div>
  </section>

  <!-- LOADING SKELETON -->
  <div id="loading-skeleton" class="max-w-[1640px] mx-auto w-full px-4 sm:px-6 py-6 space-y-5">
    <div class="bg-white rounded-2xl p-4 border border-slate-200 flex items-center gap-3">
      <div class="w-5 h-5 rounded-full border-2 border-[#AE1C3F] border-t-transparent animate-spin"></div>
      <span class="text-sm font-medium text-slate-600">Đang nạp và chuẩn hóa dữ liệu đào tạo 2026...</span>
    </div>
    <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
      <div class="h-32 rounded-2xl skeleton-pulse"></div>
      <div class="h-32 rounded-2xl skeleton-pulse"></div>
      <div class="h-32 rounded-2xl skeleton-pulse"></div>
      <div class="h-32 rounded-2xl skeleton-pulse"></div>
      <div class="h-32 rounded-2xl skeleton-pulse"></div>
    </div>
  </div>

  <!-- FALLBACK UPLOAD BANNER (Khi mở file:// bị chặn CORS) -->
  <div id="cors-banner" class="hidden max-w-[1640px] mx-auto w-full px-4 sm:px-6 mt-5">
    <div class="p-4 rounded-2xl bg-amber-50 border border-amber-300 text-amber-900 flex flex-wrap items-center justify-between gap-3 shadow-sm">
      <div class="flex items-start gap-3 text-sm">
        <div class="p-2 rounded-xl bg-amber-100 text-amber-700 shrink-0">
          <i data-lucide="alert-triangle" class="w-5 h-5"></i>
        </div>
        <div>
          <strong class="font-semibold">Chế độ mở file trực tiếp (file://):</strong>
          <p class="text-xs text-amber-800 mt-0.5">Trình duyệt chặn tự động đọc <code>data.json</code> từ ổ đĩa cục bộ. Hãy chọn file <code>data.json</code> hoặc <code>Data 2026.xlsx</code> bên cạnh (hoặc mở qua local server / web host).</p>
        </div>
      </div>
      <button onclick="document.getElementById('file-uploader').click()" class="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-amber-600 text-white text-sm font-semibold hover:bg-amber-700 transition shadow-sm">
        <i data-lucide="folder-open" class="w-4 h-4"></i>
        <span>Chọn file data.json / Data 2026.xlsx</span>
      </button>
    </div>
  </div>

  <!-- MAIN CONTENT -->
  <main id="app-main" class="hidden max-w-[1640px] mx-auto w-full px-4 sm:px-6 py-5 flex-1">

    <!-- ==================== TAB 1: QUẢN LÝ TĐTCB (4-TIER BENTO GRID) ==================== -->
    <section id="view-mgmt" class="space-y-5">

      <!-- TẦNG 1: STICKY GLASSMORPHISM FILTER BAR -->
      <div class="lg:sticky lg:top-2 z-30 glass-bar rounded-2xl border border-slate-200/90 shadow-sm p-3.5 sm:p-4 space-y-3">
        <div id="mgmt-filter-grid" class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-3">
          <div class="min-w-0">
            <label for="f-khoi" class="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">
              <i data-lucide="layers" class="w-3.5 h-3.5 text-[#AE1C3F] shrink-0"></i><span class="truncate">Khối / Khu vực</span>
            </label>
            <select id="f-khoi" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
              <option value="">Tất cả Khối / Khu vực</option>
            </select>
          </div>
          <div class="min-w-0">
            <label for="f-dv" class="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">
              <i data-lucide="building-2" class="w-3.5 h-3.5 text-[#AE1C3F] shrink-0"></i><span class="truncate">Đơn vị / Chi nhánh</span>
            </label>
            <select id="f-dv" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
              <option value="">Tất cả Đơn vị</option>
            </select>
          </div>
          <div class="min-w-0">
            <label for="f-ct" class="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">
              <i data-lucide="book-open" class="w-3.5 h-3.5 text-[#AE1C3F] shrink-0"></i><span class="truncate">Chương trình ĐT</span>
            </label>
            <select id="f-ct" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
              <option value="">Tất cả Chương trình</option>
            </select>
          </div>
          <div class="min-w-0">
            <label for="f-lop" class="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">
              <i data-lucide="graduation-cap" class="w-3.5 h-3.5 text-[#AE1C3F] shrink-0"></i><span class="truncate">Lớp học cụ thể</span>
            </label>
            <select id="f-lop" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
              <option value="">Tất cả Lớp học</option>
            </select>
          </div>
          <div class="min-w-0">
            <label for="f-hinhthuc" class="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">
              <i data-lucide="git-merge" class="w-3.5 h-3.5 text-[#AE1C3F] shrink-0"></i><span class="truncate">Hình thức học</span>
            </label>
            <select id="f-hinhthuc" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
              <option value="">Tất cả hình thức</option>
              <option value="Trực tiếp">Trực tiếp</option>
              <option value="Trực tuyến">Trực tuyến</option>
              <option value="Kết hợp">Kết hợp</option>
            </select>
          </div>
          <div class="min-w-0 flex items-end">
            <button id="btn-reset-filters" onclick="resetMgmtFilters()" class="w-full inline-flex items-center justify-center gap-1.5 py-2 px-3 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-semibold transition border border-slate-200 whitespace-nowrap">
              <i data-lucide="rotate-ccw" class="w-3.5 h-3.5 shrink-0"></i>
              <span id="btn-reset-label">Đặt lại bộ lọc</span>
            </button>
          </div>
        </div>

        <!-- Bộ lọc Thời gian (Ngày bắt đầu lớp học) -->
        <div id="mgmt-time-filter-bar" class="pt-2.5 border-t border-slate-200/70 space-y-2">
          <div class="grid grid-cols-1 md:grid-cols-12 gap-3 items-end">
            <div class="md:col-span-3 min-w-0">
              <label for="f-time-mode" class="flex items-center gap-1.5 text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">
                <i data-lucide="calendar-range" class="w-3.5 h-3.5 text-[#AE1C3F] shrink-0"></i><span class="truncate">Lọc theo Thời gian</span>
              </label>
              <select id="f-time-mode" onchange="onMgmtTimeModeChange()" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
                <option value="all">Cả năm (Tất cả kỳ)</option>
                <option value="month">Theo Tháng</option>
                <option value="quarter">Theo Quý</option>
                <option value="half">Theo 6 tháng</option>
                <option value="year">Theo Năm</option>
                <option value="custom">Khoảng thời gian tự chọn</option>
                <option value="unscheduled">Lớp chưa chốt ngày</option>
              </select>
            </div>

            <div class="md:col-span-5 min-w-0">
              <div id="f-time-wrap-all" class="rounded-xl border border-dashed border-slate-200 bg-slate-50/80 px-3 py-2 text-xs text-slate-600 truncate">
                Hiển thị toàn bộ dữ liệu đào tạo (bao gồm cả lớp chưa chốt lịch)
              </div>
              <div id="f-time-wrap-month" class="hidden">
                <label for="f-time-month" class="block text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">Chọn Tháng</label>
                <select id="f-time-month" onchange="onMgmtTimeValueChange()" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]"></select>
              </div>
              <div id="f-time-wrap-quarter" class="hidden">
                <label for="f-time-quarter" class="block text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">Chọn Quý</label>
                <select id="f-time-quarter" onchange="onMgmtTimeValueChange()" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
                  <option value="1">Quý I (Tháng 01 - 03)</option>
                  <option value="2">Quý II (Tháng 04 - 06)</option>
                  <option value="3">Quý III (Tháng 07 - 09)</option>
                  <option value="4">Quý IV (Tháng 10 - 12)</option>
                </select>
              </div>
              <div id="f-time-wrap-half" class="hidden">
                <label for="f-time-half" class="block text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">Chọn Kỳ 6 tháng</label>
                <select id="f-time-half" onchange="onMgmtTimeValueChange()" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
                  <option value="1">6 tháng đầu năm (Tháng 01 - 06)</option>
                  <option value="2">6 tháng cuối năm (Tháng 07 - 12)</option>
                </select>
              </div>
              <div id="f-time-wrap-year" class="hidden">
                <label for="f-time-year" class="block text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">Chọn Năm</label>
                <select id="f-time-year" onchange="onMgmtTimeValueChange()" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]"></select>
              </div>
              <div id="f-time-wrap-custom" class="hidden grid grid-cols-2 gap-2">
                <div class="min-w-0">
                  <label for="f-date-from" class="block text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">Từ ngày</label>
                  <input id="f-date-from" type="date" onchange="onMgmtTimeValueChange()" class="w-full min-w-0 rounded-xl border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]" />
                </div>
                <div class="min-w-0">
                  <label for="f-date-to" class="block text-[11px] font-semibold uppercase tracking-wide text-slate-600 mb-1">Đến ngày</label>
                  <input id="f-date-to" type="date" onchange="onMgmtTimeValueChange()" class="w-full min-w-0 rounded-xl border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]" />
                </div>
              </div>
              <div id="f-time-wrap-unscheduled" class="hidden rounded-xl border border-amber-200 bg-amber-50 px-3 py-2 text-xs font-medium text-amber-800 truncate">
                Chỉ lọc các lớp chưa có ngày bắt đầu (Chờ lịch)
              </div>
            </div>

            <div class="md:col-span-4 min-w-0 flex flex-wrap items-center gap-1.5 justify-start md:justify-end">
              <span class="text-[11px] font-semibold text-slate-500 mr-0.5 whitespace-nowrap">Nhanh:</span>
              <button type="button" onclick="applyMgmtTimePreset('all')" id="tpreset-all" class="px-2.5 py-1 rounded-lg text-[11px] font-semibold border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition whitespace-nowrap">Cả năm</button>
              <button type="button" onclick="applyMgmtTimePreset('q1')" id="tpreset-q1" class="px-2.5 py-1 rounded-lg text-[11px] font-semibold border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition whitespace-nowrap">Q1</button>
              <button type="button" onclick="applyMgmtTimePreset('q2')" id="tpreset-q2" class="px-2.5 py-1 rounded-lg text-[11px] font-semibold border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition whitespace-nowrap">Q2</button>
              <button type="button" onclick="applyMgmtTimePreset('q3')" id="tpreset-q3" class="px-2.5 py-1 rounded-lg text-[11px] font-semibold border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition whitespace-nowrap">Q3</button>
              <button type="button" onclick="applyMgmtTimePreset('q4')" id="tpreset-q4" class="px-2.5 py-1 rounded-lg text-[11px] font-semibold border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition whitespace-nowrap">Q4</button>
              <button type="button" onclick="applyMgmtTimePreset('h1')" id="tpreset-h1" class="px-2.5 py-1 rounded-lg text-[11px] font-semibold border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition whitespace-nowrap">6T đầu</button>
              <button type="button" onclick="applyMgmtTimePreset('h2')" id="tpreset-h2" class="px-2.5 py-1 rounded-lg text-[11px] font-semibold border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition whitespace-nowrap">6T cuối</button>
            </div>
          </div>
        </div>

        <!-- Quick Filter Pills + Collapse Toggle -->
        <div id="mgmt-quick-row" class="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-200/70">
          <div class="flex flex-wrap items-center gap-2 min-w-0">
            <span class="text-[11px] font-semibold text-slate-600 uppercase tracking-wide mr-1">Lọc nhanh:</span>
            <button id="qpill-all" onclick="setQuickFilter('all')" class="px-3 py-1 rounded-full text-xs font-semibold border transition whitespace-nowrap pill-active">
              Tất cả
            </button>
            <button id="qpill-rate100" onclick="setQuickFilter('rate100')" class="inline-flex items-center gap-1 px-3 py-1 rounded-full text-xs font-semibold border border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100 transition whitespace-nowrap">
              <i data-lucide="check-circle-2" class="w-3.5 h-3.5 shrink-0"></i> Đạt ≥ 100%
            </button>
            <button id="qpill-missing" onclick="setQuickFilter('missing')" class="inline-flex items-center gap-1 px-3 py-1 rounded-full text-xs font-semibold border border-amber-200 bg-amber-50 text-amber-900 hover:bg-amber-100 transition whitespace-nowrap">
              <i data-lucide="alert-circle" class="w-3.5 h-3.5 shrink-0"></i> Thiếu học viên
            </button>
            <button id="qpill-hybrid" onclick="setQuickFilter('hybrid')" class="inline-flex items-center gap-1 px-3 py-1 rounded-full text-xs font-semibold border border-violet-200 bg-violet-50 text-violet-800 hover:bg-violet-100 transition whitespace-nowrap">
              <i data-lucide="git-merge" class="w-3.5 h-3.5 shrink-0"></i> Lớp Kết hợp
            </button>
          </div>
          <div class="flex items-center gap-2.5 ml-auto">
            <div id="active-filter-summary" class="text-[11px] text-slate-600 font-medium"></div>
            <button id="btn-toggle-filters" onclick="toggleMgmtFilterBar()" aria-expanded="true" class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 text-[11px] font-semibold border border-slate-200 transition whitespace-nowrap">
              <i data-lucide="chevron-up" class="w-3.5 h-3.5 shrink-0"></i><span>Thu gọn</span>
            </button>
          </div>
        </div>
      </div>

      <!-- TẦNG 2: 5 HERO KPI CARDS -->
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
        <!-- KPI 1: Quy mô Đào tạo -->
        <div class="exec-card p-4 flex flex-col justify-between border-t-2 border-t-[#AE1C3F]">
          <div class="flex items-start justify-between gap-2">
            <div class="min-w-0">
              <span class="text-[11px] font-bold uppercase tracking-wider text-slate-600">Quy mô Đào tạo</span>
              <div class="mt-1.5 flex items-baseline gap-1.5 flex-wrap">
                <span id="kpi-classes" class="font-display text-[28px] leading-tight font-extrabold text-slate-900 tabular-nums">0</span>
                <span id="kpi-classes-plan" class="text-xs font-semibold text-slate-600 tabular-nums">/ 0 lớp KH</span>
              </div>
            </div>
            <div class="w-10 h-10 rounded-xl bg-rose-50 text-[#AE1C3F] flex items-center justify-center shrink-0">
              <i data-lucide="book-open-check" class="w-5 h-5"></i>
            </div>
          </div>
          <div class="mt-3 space-y-1.5">
            <div class="w-full h-1.5 bg-slate-100 rounded-full overflow-hidden">
              <div id="kpi-classes-bar" class="h-full bg-agri-gradient rounded-full transition-all duration-300" style="width: 0%"></div>
            </div>
            <div id="kpi-programs" class="text-xs text-slate-600 font-medium">Thuộc 0 chương trình</div>
          </div>
        </div>

        <!-- KPI 2: Chỉ tiêu Kế hoạch -->
        <div class="exec-card p-4 flex flex-col justify-between border-t-2 border-t-slate-600">
          <div class="flex items-start justify-between gap-2">
            <div>
              <span class="text-[11px] font-bold uppercase tracking-wider text-slate-600">Chỉ tiêu Kế hoạch</span>
              <div id="kpi-kh-total" class="font-display text-[28px] leading-tight font-extrabold text-slate-900 mt-1.5 tabular-nums">0</div>
            </div>
            <div class="w-10 h-10 rounded-xl bg-slate-100 text-slate-700 flex items-center justify-center shrink-0">
              <i data-lucide="target" class="w-5 h-5"></i>
            </div>
          </div>
          <div class="mt-3 space-y-1.5">
            <div class="w-full h-2 bg-slate-100 rounded-full overflow-hidden flex">
              <div id="kpi-kh-bar-tt" class="h-full bg-[#AE1C3F] transition-all duration-300" style="width: 50%"></div>
              <div id="kpi-kh-bar-on" class="h-full bg-sky-600 transition-all duration-300" style="width: 50%"></div>
            </div>
            <div id="kpi-kh-split" class="text-[11px] text-slate-700 flex items-center justify-between gap-1 tabular-nums">
              <span>TT: 0</span><span>Online: 0</span>
            </div>
          </div>
        </div>

        <!-- KPI 3: Thực tế Tham dự -->
        <div class="exec-card p-4 flex flex-col justify-between border-t-2 border-t-[#0F5132]">
          <div class="flex items-start justify-between gap-2">
            <div>
              <span class="text-[11px] font-bold uppercase tracking-wider text-slate-600">Thực tế Tham dự</span>
              <div class="mt-1.5 flex items-center gap-2 flex-wrap">
                <span id="kpi-tt-total" class="font-display text-[28px] leading-tight font-extrabold text-[#0F5132] tabular-nums">0</span>
                <span id="kpi-tt-badge" class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-emerald-50 text-emerald-800 border border-emerald-200 tabular-nums">0%</span>
              </div>
            </div>
            <div class="w-10 h-10 rounded-xl bg-emerald-50 text-emerald-800 flex items-center justify-center shrink-0">
              <i data-lucide="user-check" class="w-5 h-5"></i>
            </div>
          </div>
          <div class="mt-3 space-y-1.5">
            <div class="w-full h-2 bg-slate-100 rounded-full overflow-hidden flex">
              <div id="kpi-tt-bar-tt" class="h-full bg-[#10B981] transition-all duration-300" style="width: 50%"></div>
              <div id="kpi-tt-bar-on" class="h-full bg-teal-500 transition-all duration-300" style="width: 50%"></div>
            </div>
            <div id="kpi-tt-split" class="text-[11px] text-slate-700 flex items-center justify-between gap-1 tabular-nums">
              <span>TT: 0</span><span>Online: 0</span>
            </div>
          </div>
        </div>

        <!-- KPI 4: Độ hụt Quân số (Vắng) -->
        <div class="exec-card p-4 flex flex-col justify-between border-t-2 border-t-amber-600">
          <div class="flex items-start justify-between gap-2">
            <div>
              <span class="text-[11px] font-bold uppercase tracking-wider text-slate-600">Độ hụt Quân số (Vắng)</span>
              <div class="mt-1.5 flex items-center gap-2 flex-wrap">
                <span id="kpi-vang-total" class="font-display text-[28px] leading-tight font-extrabold text-[#B45309] tabular-nums">0</span>
                <span id="kpi-vang-badge" class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-amber-50 text-amber-900 border border-amber-200 tabular-nums">0%</span>
              </div>
            </div>
            <div class="w-10 h-10 rounded-xl bg-amber-50 text-[#B45309] flex items-center justify-center shrink-0">
              <i data-lucide="user-x" class="w-5 h-5"></i>
            </div>
          </div>
          <div class="mt-3 space-y-1.5">
            <div class="w-full h-2 bg-slate-100 rounded-full overflow-hidden flex">
              <div id="kpi-vang-bar-tt" class="h-full bg-amber-600 transition-all duration-300" style="width: 50%"></div>
              <div id="kpi-vang-bar-on" class="h-full bg-amber-300 transition-all duration-300" style="width: 50%"></div>
            </div>
            <div id="kpi-vang-split" class="text-[11px] text-slate-700 flex items-center justify-between gap-1 tabular-nums">
              <span>Vắng TT: 0</span><span>Vắng Online: 0</span>
            </div>
          </div>
        </div>

        <!-- KPI 5: Hiệu suất Tham gia (TT / KH) + Semi-Donut Gauge -->
        <div class="exec-card p-4 flex flex-col justify-between border-t-2 border-t-[#AE1C3F]">
          <div class="flex items-start justify-between gap-2">
            <div>
              <span class="text-[11px] font-bold uppercase tracking-wider text-slate-600">Hiệu suất (TT / KH)</span>
              <div class="mt-1 flex items-center gap-2">
                <svg viewBox="0 0 120 68" class="w-24 h-14 overflow-visible" role="img" aria-label="Đồng hồ hiệu suất tham gia">
                  <path d="M 12 60 A 48 48 0 0 1 108 60" fill="none" stroke="#E2E8F0" stroke-width="11" stroke-linecap="round" />
                  <path id="kpi-gauge-arc" d="M 12 60 A 48 48 0 0 1 108 60" fill="none" stroke="#AE1C3F" stroke-width="11" stroke-linecap="round" stroke-dasharray="150.8" stroke-dashoffset="150.8" class="transition-all duration-500" />
                  <text id="kpi-rate-total" x="60" y="56" text-anchor="middle" class="font-display font-extrabold fill-slate-900 text-[18px] tabular-nums">0.0%</text>
                </svg>
              </div>
            </div>
            <div id="kpi-rate-icon-box" class="w-10 h-10 rounded-xl bg-rose-50 text-[#AE1C3F] flex items-center justify-center shrink-0">
              <i data-lucide="trending-up" class="w-5 h-5"></i>
            </div>
          </div>
          <div id="kpi-rate-split" class="mt-2 flex items-center justify-between gap-1.5 text-[11px] font-semibold tabular-nums">
            <span class="px-2 py-0.5 rounded-md bg-slate-100 text-slate-700">TT: 0%</span>
            <span class="px-2 py-0.5 rounded-md bg-sky-50 text-sky-800">Online: 0%</span>
          </div>
        </div>
      </div>

      <!-- TẦNG 3: VISUAL ANALYTICS GRID (6 - 3 - 3) -->
      <div class="grid grid-cols-1 lg:grid-cols-12 gap-5">
        <!-- Chart 1 (6 cols): Top 12 Chương trình -->
        <div class="exec-card p-5 lg:col-span-6 flex flex-col">
          <div class="flex items-center justify-between gap-2 mb-3">
            <div class="flex items-center gap-2.5">
              <div class="w-8 h-8 rounded-lg bg-rose-50 text-[#AE1C3F] flex items-center justify-center">
                <i data-lucide="bar-chart-horizontal" class="w-4 h-4"></i>
              </div>
              <div>
                <h3 class="text-sm font-bold text-slate-800">Top 12 Chương trình: Kế hoạch vs Thực tế</h3>
                <p class="text-[11px] text-slate-500">Hiển thị kèm tỷ lệ hoàn thành (%) ngay trên thanh Thực tế</p>
              </div>
            </div>
          </div>
          <div class="h-80 flex-1"><canvas id="chart-program"></canvas></div>
        </div>

        <!-- Chart 2 (3 cols): Cơ cấu Tham dự theo Hình thức -->
        <div class="exec-card p-5 lg:col-span-3 flex flex-col">
          <div class="flex items-center gap-2.5 mb-3">
            <div class="w-8 h-8 rounded-lg bg-emerald-50 text-emerald-700 flex items-center justify-center">
              <i data-lucide="pie-chart" class="w-4 h-4"></i>
            </div>
            <div>
              <h3 class="text-sm font-bold text-slate-800">Cơ cấu theo Hình thức</h3>
              <p class="text-[11px] text-slate-500">Tổng học viên thực tế</p>
            </div>
          </div>
          <div class="relative h-56 flex items-center justify-center">
            <canvas id="chart-mode"></canvas>
            <div class="absolute inset-0 flex flex-col items-center justify-center pointer-events-none">
              <span class="text-[10px] uppercase font-bold text-slate-400">Tổng TT</span>
              <span id="chart-mode-center" class="font-display text-lg font-extrabold text-slate-800 tabular-nums">0</span>
            </div>
          </div>
          <div id="chart-mode-legend" class="mt-3 space-y-1.5 text-xs"></div>
        </div>

        <!-- Chart 3 (3 cols): Xếp hạng Hiệu suất theo Khối / Khu vực -->
        <div class="exec-card p-5 lg:col-span-3 flex flex-col">
          <div class="flex items-center gap-2.5 mb-3">
            <div class="w-8 h-8 rounded-lg bg-amber-50 text-amber-700 flex items-center justify-center">
              <i data-lucide="award" class="w-4 h-4"></i>
            </div>
            <div>
              <h3 class="text-sm font-bold text-slate-800">Hiệu suất theo Khối (%)</h3>
              <p class="text-[11px] text-slate-500">Đường chuẩn 100% kế hoạch</p>
            </div>
          </div>
          <div class="h-80 flex-1"><canvas id="chart-khoi"></canvas></div>
        </div>
      </div>

      <!-- TẦNG 3.5: TIME SCHEDULE - LỊCH TỔ CHỨC CÁC LỚP HỌC TOÀN HỆ THỐNG -->
      <div id="mgmt-schedule-section" class="exec-card p-5 space-y-4">
        <div class="flex flex-wrap items-center justify-between gap-3">
          <div class="flex items-center gap-2.5 min-w-0">
            <div class="w-9 h-9 rounded-xl bg-rose-50 text-[#AE1C3F] flex items-center justify-center shrink-0">
              <i data-lucide="calendar-clock" class="w-5 h-5"></i>
            </div>
            <div class="min-w-0">
              <div class="flex flex-wrap items-center gap-2">
                <h3 class="text-base font-bold text-slate-800">Time Schedule - Lịch tổ chức Lớp học Toàn hệ thống</h3>
                <span id="m-sched-unsched-badge" class="hidden inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 text-amber-800 border border-amber-200 whitespace-nowrap"></span>
              </div>
              <p id="m-sched-subtitle" class="text-xs text-slate-600">Theo dõi tiến độ tổ chức lớp học, lịch trùng và mật độ học viên theo bộ lọc thời gian</p>
            </div>
          </div>

          <div class="inline-flex flex-wrap rounded-xl bg-slate-100 p-1 border border-slate-200 gap-0.5" role="group" aria-label="Chế độ xem Time Schedule">
            <button id="m-sched-btn-all" onclick="setMgmtSchedMode('all')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition whitespace-nowrap">
              <i data-lucide="layout-dashboard" class="w-3.5 h-3.5 shrink-0"></i><span>Tất cả (3 Visual)</span>
            </button>
            <button id="m-sched-btn-gantt" onclick="setMgmtSchedMode('gantt')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
              <i data-lucide="gantt-chart" class="w-3.5 h-3.5 shrink-0"></i><span>Gantt Timeline</span>
            </button>
            <button id="m-sched-btn-calendar" onclick="setMgmtSchedMode('calendar')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
              <i data-lucide="calendar-days" class="w-3.5 h-3.5 shrink-0"></i><span>Lịch Tháng</span>
            </button>
            <button id="m-sched-btn-load" onclick="setMgmtSchedMode('load')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
              <i data-lucide="bar-chart-2" class="w-3.5 h-3.5 shrink-0"></i><span>Mật độ Lớp &amp; HV</span>
            </button>
          </div>
        </div>

        <!-- Banner khi đang lọc theo 1 ngày cụ thể trên Lịch / Biểu đồ -->
        <div id="m-date-filter-banner" class="hidden flex-wrap items-center justify-between gap-2 rounded-xl bg-rose-50 border border-rose-200 px-3.5 py-2 text-xs text-[#AE1C3F]">
          <span id="m-date-filter-text" class="font-semibold"></span>
          <button onclick="clearMgmtSchedDate()" class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-white hover:bg-rose-100 text-[#AE1C3F] border border-rose-200 font-bold transition whitespace-nowrap">
            <i data-lucide="x" class="w-3.5 h-3.5"></i> Bỏ lọc ngày
          </button>
        </div>

        <!-- Gantt Timeline Toàn hệ thống -->
        <div id="m-vis-gantt-card" class="rounded-2xl border border-slate-200 bg-white p-4 space-y-3">
          <div class="flex flex-wrap items-center justify-between gap-2.5">
            <div class="flex items-center gap-2">
              <div class="w-8 h-8 rounded-lg bg-emerald-50 text-[#0F5132] flex items-center justify-center shrink-0">
                <i data-lucide="gantt-chart" class="w-4 h-4"></i>
              </div>
              <div>
                <h4 class="text-sm font-bold text-slate-800">Gantt Timeline Lớp học (TĐTCB)</h4>
                <p id="m-gantt-sub" class="text-[11px] text-slate-600">Mã lớp • Hình thức • Thời gian (dd/mm) • Địa điểm • TT/KH HV • Số đơn vị</p>
              </div>
            </div>
            <div class="flex flex-wrap items-center gap-3">
              <div class="relative w-full sm:w-56 min-w-0">
                <i data-lucide="search" class="w-3.5 h-3.5 text-slate-400 absolute left-3 top-2.5"></i>
                <input id="m-sched-search" type="text" oninput="renderMgmtScheduleSection()" placeholder="Lọc nhanh mã lớp, địa điểm..." class="w-full min-w-0 pl-8 pr-3 py-1.5 rounded-xl border border-slate-200 text-xs focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]" />
              </div>
              <div class="flex flex-wrap items-center gap-2.5 text-[11px] font-medium text-slate-600">
                <span class="inline-flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-sm bg-[#AE1C3F] inline-block"></span>Trực tiếp</span>
                <span class="inline-flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-sm bg-[#0F5132] inline-block"></span>Trực tuyến</span>
                <span class="inline-flex items-center gap-1"><span class="w-2.5 h-2.5 rounded-sm bg-[#4F46E5] inline-block"></span>Kết hợp</span>
              </div>
            </div>
          </div>

          <div id="m-gantt-container" class="overflow-x-auto max-h-[480px]"></div>

          <!-- Panel chi tiết nhanh khi bấm vào 1 lớp trên Gantt -->
          <div id="m-gantt-inspector" class="hidden rounded-xl border border-slate-200 bg-slate-50/90 p-3.5 text-xs"></div>
        </div>

        <!-- Grid dưới: Lịch Tháng Tương tác + Biểu đồ Mật độ Lớp & HV -->
        <div id="m-vis-bottom-grid" class="grid grid-cols-1 lg:grid-cols-12 gap-4">
          <!-- Lịch Tháng Tương tác -->
          <div id="m-vis-cal-card" class="lg:col-span-7 rounded-2xl border border-slate-200 bg-white p-4 space-y-3 flex flex-col">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div class="flex items-center gap-2 min-w-0">
                <div class="w-8 h-8 rounded-lg bg-rose-50 text-[#AE1C3F] flex items-center justify-center shrink-0">
                  <i data-lucide="calendar" class="w-4 h-4"></i>
                </div>
                <div class="min-w-0">
                  <h4 id="m-cal-title" class="text-sm font-bold text-slate-800 truncate">Lịch Tháng Tương tác</h4>
                  <p class="text-[11px] text-slate-600">Bấm vào một ngày để xem các lớp tổ chức trong ngày đó</p>
                </div>
              </div>
              <div class="flex flex-wrap items-center gap-1.5 text-[10px] font-semibold">
                <span class="px-2 py-0.5 rounded bg-emerald-50 text-emerald-800 border border-emerald-200">1-2 lớp</span>
                <span class="px-2 py-0.5 rounded bg-amber-50 text-amber-800 border border-amber-200">3-4 lớp</span>
                <span class="px-2 py-0.5 rounded bg-rose-50 text-[#AE1C3F] border border-rose-200">≥ 5 lớp</span>
              </div>
            </div>

            <!-- Chọn nhanh tháng khi đang lọc nhiều tháng (Quý / 6T / Năm / Tự chọn) -->
            <div id="m-cal-month-pills" class="hidden flex-wrap gap-1.5 pb-1 border-b border-slate-100"></div>

            <div class="overflow-x-auto">
              <div class="min-w-[540px]">
                <div class="grid grid-cols-7 gap-1.5 text-center text-[11px] font-bold uppercase text-slate-500 pb-1.5">
                  <div>T2</div><div>T3</div><div>T4</div><div>T5</div><div>T6</div><div class="text-[#AE1C3F]">T7</div><div class="text-[#AE1C3F]">CN</div>
                </div>
                <div id="m-calendar-grid" class="grid grid-cols-7 gap-1.5"></div>
              </div>
            </div>
          </div>

          <!-- Biểu đồ Mật độ Lớp & Học viên -->
          <div id="m-vis-load-card" class="lg:col-span-5 rounded-2xl border border-slate-200 bg-white p-4 space-y-3 flex flex-col">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div class="flex items-center gap-2 min-w-0">
                <div class="w-8 h-8 rounded-lg bg-amber-50 text-amber-700 flex items-center justify-center shrink-0">
                  <i data-lucide="bar-chart-2" class="w-4 h-4"></i>
                </div>
                <div class="min-w-0">
                  <h4 id="m-load-title" class="text-sm font-bold text-slate-800">Mật độ Lớp &amp; Học viên</h4>
                  <p id="m-load-sub" class="text-[11px] text-slate-600">So sánh Kế hoạch, Thực tế và Số lớp tổ chức</p>
                </div>
              </div>
              <span id="m-peak-badge" class="px-2.5 py-1 rounded-full bg-rose-50 text-[#AE1C3F] text-[11px] font-bold border border-rose-200 whitespace-nowrap">-</span>
            </div>
            <div class="h-80 flex-1 min-h-[280px]"><canvas id="chart-mgmt-load"></canvas></div>
          </div>
        </div>
      </div>

      <!-- TẦNG 4: VISUAL DATA TABLE -->
      <div class="exec-card overflow-hidden">
        <div class="p-4 sm:p-5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div class="flex items-center gap-2.5">
            <div class="w-9 h-9 rounded-xl bg-rose-50 text-[#AE1C3F] flex items-center justify-center">
              <i data-lucide="table-2" class="w-4 h-4"></i>
            </div>
            <div>
              <h3 class="text-base font-bold text-slate-800">Bảng phân tích chi tiết Đơn vị &amp; Tiến độ</h3>
              <p class="text-xs text-slate-500">Bấm tiêu đề cột để sắp xếp • Công thức Tỷ lệ = Thực tế / Kế hoạch</p>
            </div>
          </div>
          <div class="flex flex-wrap items-center gap-2 w-full sm:w-auto">
            <div class="inline-flex flex-wrap rounded-xl bg-slate-100 p-1 border border-slate-200">
              <button id="grp-btn-unit-prog" onclick="setGroupMode('unit_prog')" class="px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition whitespace-nowrap">
                Đơn vị × Chương trình
              </button>
              <button id="grp-btn-unit-class" onclick="setGroupMode('unit_class')" class="px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
                Đơn vị × Lớp học
              </button>
              <button id="grp-btn-unit" onclick="setGroupMode('unit')" class="px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
                Tổng hợp Đơn vị
              </button>
            </div>
            <div class="relative w-full sm:w-56 min-w-0">
              <i data-lucide="search" class="w-3.5 h-3.5 text-slate-500 absolute left-3 top-1/2 -translate-y-1/2"></i>
              <input type="text" id="search-mgmt-table" placeholder="Tìm đơn vị / mã lớp..." class="w-full pl-8 pr-3 py-1.5 rounded-xl border border-slate-200 text-xs focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]" />
            </div>
          </div>
        </div>

        <div class="overflow-x-auto max-h-[580px]">
          <table class="w-full text-xs text-left border-collapse table-sticky">
            <thead class="text-slate-600 uppercase text-[11px] tracking-wider border-b border-slate-200">
              <tr>
                <th class="p-3 th-sort" onclick="sortMgmtBy('ma_dv')">Mã ĐV <span id="sort-ma_dv" class="text-[10px]"></span></th>
                <th class="p-3 th-sort" onclick="sortMgmtBy('ten_dv')">Tên Đơn vị <span id="sort-ten_dv" class="text-[10px]"></span></th>
                <th class="p-3 th-sort" onclick="sortMgmtBy('khoi')">Khối / Khu vực <span id="sort-khoi" class="text-[10px]"></span></th>
                <th id="th-dim-col" class="p-3 th-sort" onclick="sortMgmtBy('dimLabel')">Chương trình đào tạo <span id="sort-dimLabel" class="text-[10px]"></span></th>
                <th class="p-3 text-right th-sort" onclick="sortMgmtBy('kh_tt')">KH Trực tiếp <span id="sort-kh_tt" class="text-[10px]"></span></th>
                <th class="p-3 text-right th-sort" onclick="sortMgmtBy('kh_on')">KH Trực tuyến <span id="sort-kh_on" class="text-[10px]"></span></th>
                <th class="p-3 text-right font-bold bg-slate-100/80 th-sort" onclick="sortMgmtBy('kh_all')">Tổng KH <span id="sort-kh_all" class="text-[10px]"></span></th>
                <th class="p-3 text-right th-sort" onclick="sortMgmtBy('tt_tt')">TT Trực tiếp <span id="sort-tt_tt" class="text-[10px]"></span></th>
                <th class="p-3 text-right th-sort" onclick="sortMgmtBy('tt_on')">TT Trực tuyến <span id="sort-tt_on" class="text-[10px]"></span></th>
                <th class="p-3 text-right font-bold bg-emerald-50/70 text-[#0F5132] th-sort" onclick="sortMgmtBy('tt_all')">Tổng TT <span id="sort-tt_all" class="text-[10px]"></span></th>
                <th class="p-3 text-right text-amber-700 th-sort" onclick="sortMgmtBy('vang')">Vắng (KH-TT) <span id="sort-vang" class="text-[10px]"></span></th>
                <th class="p-3 w-40 th-sort" onclick="sortMgmtBy('rate')">Tỷ lệ HV (TT/KH) <span id="sort-rate" class="text-[10px]"></span></th>
                <th class="p-3 text-right col-unit-only hidden th-sort" onclick="sortMgmtBy('ct_kh')">CT KH <span id="sort-ct_kh" class="text-[10px]"></span></th>
                <th class="p-3 text-right col-unit-only hidden th-sort" onclick="sortMgmtBy('ct_td')">CT Tham dự <span id="sort-ct_td" class="text-[10px]"></span></th>
                <th class="p-3 w-40 col-unit-only hidden th-sort" onclick="sortMgmtBy('ct_rate')">Tỷ lệ CT (%) <span id="sort-ct_rate" class="text-[10px]"></span></th>
              </tr>
            </thead>
            <tbody id="tbody-mgmt" class="divide-y divide-slate-100 tabular-nums"></tbody>
          </table>
        </div>

        <!-- Pagination Footer -->
        <div class="px-4 py-3 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
          <div id="mgmt-table-footer" class="font-medium"></div>
          <div class="flex items-center gap-3">
            <label class="inline-flex items-center gap-1.5">
              <span>Hiển thị:</span>
              <select id="mgmt-page-size" onchange="changePageSize()" class="rounded-lg border border-slate-300 bg-white px-2 py-1 text-xs font-semibold">
                <option value="25" selected>25 dòng</option>
                <option value="50">50 dòng</option>
                <option value="100">100 dòng</option>
              </select>
            </label>
            <div class="inline-flex items-center gap-1">
              <button id="btn-prev-page" onclick="goPage(-1)" class="px-2.5 py-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed font-semibold">
                Trước
              </button>
              <span id="mgmt-page-info" class="px-2 font-semibold tabular-nums">1 / 1</span>
              <button id="btn-next-page" onclick="goPage(1)" class="px-2.5 py-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed font-semibold">
                Sau
              </button>
            </div>
          </div>
        </div>
      </div>

      <!-- TẦNG 5: THEO DÕI THAM DỰ ĐƠN VỊ THEO CHƯƠNG TRÌNH ĐÀO TẠO -->
      <div class="exec-card overflow-hidden">
        <div class="p-4 sm:p-5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
          <div class="flex items-center gap-2.5">
            <div class="w-9 h-9 rounded-xl bg-emerald-50 text-emerald-700 flex items-center justify-center">
              <i data-lucide="clipboard-check" class="w-4 h-4"></i>
            </div>
            <div>
              <h3 class="text-base font-bold text-slate-800">Tham dự của từng Đơn vị theo Chương trình đào tạo</h3>
              <p class="text-xs text-slate-500">Đã tham dự CT = có ít nhất 1 HV thực tế (TT &gt; 0) • Tỷ lệ CT tính trên CT có KH &gt; 0 (tách riêng Ngoài KH)</p>
            </div>
          </div>
          <div class="flex flex-wrap items-center gap-2">
            <div class="inline-flex rounded-xl bg-slate-100 p-1 border border-slate-200">
              <button id="prog-view-list-btn" onclick="setProgViewMode('list')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition">
                <i data-lucide="list-checks" class="w-3.5 h-3.5"></i> Danh sách Trạng thái
              </button>
              <button id="prog-view-matrix-btn" onclick="setProgViewMode('matrix')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition">
                <i data-lucide="grid-3x3" class="w-3.5 h-3.5"></i> Ma trận ĐV × CT
              </button>
            </div>
            <button onclick="exportProgStatusExcel()" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-[#0F5132] hover:bg-emerald-800 text-white text-xs font-semibold transition shadow-sm">
              <i data-lucide="download" class="w-3.5 h-3.5"></i> Xuất Excel CT
            </button>
          </div>
        </div>

        <!-- 4 Mini-KPI Cards + Status Pills -->
        <div class="p-4 bg-slate-50/70 border-b border-slate-200 space-y-3">
          <div class="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <div onclick="setProgStatusFilter('all')" class="cursor-pointer rounded-xl bg-white border border-slate-200 p-3 hover:border-slate-300 transition">
              <div class="text-[11px] font-bold uppercase text-slate-500">Lượt (ĐV × CT) trong KH</div>
              <div id="ps-kpi-kh" class="font-display text-xl font-extrabold text-slate-900 mt-1 tabular-nums">0</div>
              <div class="text-[11px] text-slate-500 mt-0.5">Tổng lượt phân bổ KH &gt; 0</div>
            </div>
            <div onclick="setProgStatusFilter('attended')" class="cursor-pointer rounded-xl bg-white border border-emerald-200 p-3 hover:border-emerald-300 transition">
              <div class="text-[11px] font-bold uppercase text-emerald-700">Đã tham dự CT (trong KH)</div>
              <div class="mt-1 flex items-baseline gap-2">
                <span id="ps-kpi-td" class="font-display text-xl font-extrabold text-[#0F5132] tabular-nums">0</span>
                <span id="ps-kpi-td-pct" class="text-xs font-bold text-emerald-700 tabular-nums">0%</span>
              </div>
              <div class="text-[11px] text-slate-500 mt-0.5">KH &gt; 0 &amp; có TT &gt; 0</div>
            </div>
            <div onclick="setProgStatusFilter('not_attended')" class="cursor-pointer rounded-xl bg-white border border-rose-200 p-3 hover:border-rose-300 transition">
              <div class="text-[11px] font-bold uppercase text-[#AE1C3F]">Chưa tham dự CT (0 HV)</div>
              <div class="mt-1 flex items-baseline gap-2">
                <span id="ps-kpi-miss" class="font-display text-xl font-extrabold text-[#AE1C3F] tabular-nums">0</span>
                <span id="ps-kpi-miss-pct" class="text-xs font-bold text-rose-700 tabular-nums">0%</span>
              </div>
              <div class="text-[11px] text-slate-500 mt-0.5">Có KH &gt; 0 nhưng TT = 0</div>
            </div>
            <div onclick="setProgStatusFilter('out_of_plan')" class="cursor-pointer rounded-xl bg-white border border-sky-200 p-3 hover:border-sky-300 transition">
              <div class="text-[11px] font-bold uppercase text-sky-700">Tham dự Ngoài KH</div>
              <div id="ps-kpi-oop" class="font-display text-xl font-extrabold text-sky-700 mt-1 tabular-nums">0</div>
              <div class="text-[11px] text-slate-500 mt-0.5">KH = 0 nhưng phát sinh TT &gt; 0</div>
            </div>
          </div>

          <div class="flex flex-wrap items-center justify-between gap-2">
            <div class="flex flex-wrap items-center gap-1.5">
              <span class="text-[11px] font-semibold text-slate-500 uppercase mr-1">Trạng thái CT:</span>
              <button id="ps-pill-all" onclick="setProgStatusFilter('all')" class="px-3 py-1 rounded-full text-xs font-semibold border transition pill-active">Tất cả</button>
              <button id="ps-pill-full" onclick="setProgStatusFilter('full')" class="px-3 py-1 rounded-full text-xs font-semibold border border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100 transition">Đạt ≥ 100%</button>
              <button id="ps-pill-partial" onclick="setProgStatusFilter('partial')" class="px-3 py-1 rounded-full text-xs font-semibold border border-amber-200 bg-amber-50 text-amber-800 hover:bg-amber-100 transition">Tham dự thiếu</button>
              <button id="ps-pill-not_attended" onclick="setProgStatusFilter('not_attended')" class="px-3 py-1 rounded-full text-xs font-semibold border border-rose-200 bg-rose-50 text-[#AE1C3F] hover:bg-rose-100 transition">Chưa tham dự</button>
              <button id="ps-pill-out_of_plan" onclick="setProgStatusFilter('out_of_plan')" class="px-3 py-1 rounded-full text-xs font-semibold border border-sky-200 bg-sky-50 text-sky-800 hover:bg-sky-100 transition">Ngoài KH</button>
            </div>
            <div class="relative w-full sm:w-60 min-w-0">
              <i data-lucide="search" class="w-3.5 h-3.5 text-slate-500 absolute left-3 top-1/2 -translate-y-1/2"></i>
              <input type="text" id="search-prog-status" placeholder="Tìm đơn vị / mã chương trình..." class="w-full pl-8 pr-3 py-1.5 rounded-xl border border-slate-200 bg-white text-xs focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]" />
            </div>
          </div>
        </div>

        <!-- View A: Danh sách Trạng thái ĐV × CT -->
        <div id="prog-list-wrap" class="overflow-x-auto max-h-[540px]">
          <table class="w-full text-xs text-left border-collapse table-sticky">
            <thead class="text-slate-600 uppercase text-[11px] tracking-wider border-b border-slate-200">
              <tr>
                <th class="p-3 th-sort" onclick="sortProgBy('ma_dv')">Mã ĐV <span id="psort-ma_dv" class="text-[10px]"></span></th>
                <th class="p-3 th-sort" onclick="sortProgBy('ten_dv')">Tên Đơn vị <span id="psort-ten_dv" class="text-[10px]"></span></th>
                <th class="p-3 th-sort" onclick="sortProgBy('khoi')">Khối <span id="psort-khoi" class="text-[10px]"></span></th>
                <th class="p-3 th-sort" onclick="sortProgBy('ma_ct')">Chương trình ĐT <span id="psort-ma_ct" class="text-[10px]"></span></th>
                <th class="p-3 text-center th-sort" onclick="sortProgBy('lop_td')">Lớp TT / KH <span id="psort-lop_td" class="text-[10px]"></span></th>
                <th class="p-3 text-right th-sort" onclick="sortProgBy('kh')">KH (HV) <span id="psort-kh" class="text-[10px]"></span></th>
                <th class="p-3 text-right th-sort" onclick="sortProgBy('tt')">TT (HV) <span id="psort-tt" class="text-[10px]"></span></th>
                <th class="p-3 text-right th-sort" onclick="sortProgBy('rate')">Tỷ lệ HV (%) <span id="psort-rate" class="text-[10px]"></span></th>
                <th class="p-3 th-sort" onclick="sortProgBy('status')">Trạng thái Tham dự CT <span id="psort-status" class="text-[10px]"></span></th>
              </tr>
            </thead>
            <tbody id="tbody-prog-status" class="divide-y divide-slate-100 tabular-nums"></tbody>
          </table>
        </div>

        <!-- View B: Ma trận ĐV × CT -->
        <div id="prog-matrix-wrap" class="hidden overflow-x-auto max-h-[580px]">
          <table class="w-full text-[11px] text-left border-collapse">
            <thead id="thead-prog-matrix" class="sticky top-0 z-20 bg-slate-100 text-slate-700 border-b border-slate-200"></thead>
            <tbody id="tbody-prog-matrix" class="divide-y divide-slate-100 tabular-nums"></tbody>
          </table>
        </div>

        <!-- Footer Pagination -->
        <div class="px-4 py-3 bg-slate-50 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600">
          <div id="prog-table-footer" class="font-medium"></div>
          <div class="flex items-center gap-2">
            <button id="btn-prog-prev" onclick="goProgPage(-1)" class="px-2.5 py-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed font-semibold">Trước</button>
            <span id="prog-page-info" class="px-2 font-semibold tabular-nums">1 / 1</span>
            <button id="btn-prog-next" onclick="goProgPage(1)" class="px-2.5 py-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed font-semibold">Sau</button>
          </div>
        </div>
      </div>
    </section>

    <!-- ==================== TAB 2: GÓC NHÌN ĐƠN VỊ (TRAINING PORTAL) ==================== -->
    <section id="view-unit" class="hidden space-y-5">

      <!-- KHỐI 1: BANNER CHỌN ĐƠN VỊ & 12 THÁNG PILLS -->
      <div class="exec-card p-4 sm:p-5 space-y-4">
        <div class="grid grid-cols-1 md:grid-cols-12 gap-4 items-end">
          <div class="md:col-span-6 lg:col-span-5 min-w-0 space-y-1.5">
            <div class="flex items-center justify-between gap-2">
              <label for="u-select-dv" class="flex items-center gap-1.5 text-xs font-bold text-slate-700 uppercase min-w-0">
                <i data-lucide="building-2" class="w-4 h-4 text-[#AE1C3F] shrink-0"></i>
                <span class="truncate">1. Chọn Đơn vị / Chi nhánh tra cứu</span>
              </label>
              <span id="u-unit-match-badge" class="px-2 py-0.5 rounded-full text-[11px] font-bold bg-slate-100 text-slate-700 border border-slate-200 whitespace-nowrap shrink-0 tabular-nums"></span>
            </div>
            <div class="flex flex-col sm:flex-row gap-2 min-w-0">
              <div id="u-search-wrap" class="relative sm:w-44 shrink-0 min-w-0">
                <i data-lucide="search" class="w-3.5 h-3.5 text-slate-500 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"></i>
                <input type="text" id="u-search-dv" aria-label="Tìm nhanh mã hoặc tên đơn vị" placeholder="Tìm mã / tên ĐV..." class="w-full pl-8 pr-7 py-2.5 rounded-xl border border-slate-200 bg-white text-xs text-slate-800 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]" />
                <button type="button" id="u-search-clear" onclick="clearUnitSearch()" aria-label="Xóa từ khóa tìm đơn vị" class="hidden absolute right-2 top-1/2 -translate-y-1/2 w-5 h-5 rounded-full bg-slate-200 hover:bg-slate-300 text-slate-700 flex items-center justify-center transition">
                  <i data-lucide="x" class="w-3 h-3"></i>
                </button>
              </div>
              <select id="u-select-dv" class="w-full sm:flex-1 min-w-0 truncate rounded-xl border-2 border-[#AE1C3F]/35 bg-white px-3 py-2 text-sm font-semibold text-slate-800 focus:outline-none focus:border-[#AE1C3F]"></select>
            </div>
          </div>

          <div class="md:col-span-6 lg:col-span-4 min-w-0 space-y-1.5">
            <label for="u-select-ct" class="flex items-center gap-1.5 text-xs font-bold text-slate-700 uppercase">
              <i data-lucide="book-open" class="w-4 h-4 text-[#AE1C3F] shrink-0"></i>
              <span class="truncate">2. Lọc theo Chương trình đào tạo</span>
            </label>
            <select id="u-select-ct" class="w-full min-w-0 truncate rounded-xl border border-slate-200 bg-white px-3 py-2.5 text-sm text-slate-800 focus:outline-none focus:ring-2 focus:ring-[#AE1C3F]/20 focus:border-[#AE1C3F]">
              <option value="">Tất cả Chương trình của đơn vị</option>
            </select>
          </div>

          <div class="md:col-span-12 lg:col-span-3 min-w-0 flex items-center justify-end gap-2">
            <div class="inline-flex rounded-xl bg-slate-100 p-1 border border-slate-200 w-full justify-center">
              <button id="u-view-table-btn" onclick="setUnitViewMode('table')" class="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition whitespace-nowrap">
                <i data-lucide="table" class="w-3.5 h-3.5 shrink-0"></i><span>Bảng chuẩn</span>
              </button>
              <button id="u-view-card-btn" onclick="setUnitViewMode('cards')" class="flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
                <i data-lucide="layout-grid" class="w-3.5 h-3.5 shrink-0"></i><span>Lịch trình</span>
              </button>
            </div>
          </div>
        </div>

        <!-- Thanh chọn nhanh 12 Tháng dạng Pills có chấm tròn / số lớp -->
        <div class="pt-3 border-t border-slate-100">
          <div class="flex flex-wrap items-center justify-between gap-2 mb-2">
            <span class="text-xs font-bold text-slate-700 uppercase flex items-center gap-1.5">
              <i data-lucide="calendar-days" class="w-3.5 h-3.5 text-[#AE1C3F] shrink-0"></i>
              <span>Chọn nhanh theo Tháng (hiển thị số lớp có lịch của đơn vị)</span>
            </span>
            <span id="u-unit-banner-badge" class="text-xs font-medium text-slate-600 min-w-0 wrap-anywhere"></span>
          </div>
          <div id="u-month-pills" class="flex flex-wrap gap-1.5"></div>
        </div>
      </div>

      <!-- KHỐI 2: 4 THẺ TÓM TẮT CHỈ TIÊU KẾ HOẠCH CỦA ĐƠN VỊ -->
      <div class="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div class="exec-card p-4 flex items-start justify-between gap-3">
          <div>
            <div class="text-[11px] font-bold text-slate-500 uppercase tracking-wider">Chương trình tham dự</div>
            <div id="u-kpi-ct" class="font-display text-2xl font-extrabold text-slate-900 mt-1.5 tabular-nums">0</div>
            <div id="u-kpi-period" class="text-xs text-slate-500 mt-1">Cả năm 2026</div>
          </div>
          <div class="w-10 h-10 rounded-xl bg-rose-50 text-[#AE1C3F] flex items-center justify-center shrink-0">
            <i data-lucide="layers" class="w-5 h-5"></i>
          </div>
        </div>

        <div class="exec-card p-4 flex items-start justify-between gap-3">
          <div>
            <div class="text-[11px] font-bold text-slate-500 uppercase tracking-wider">Số lớp được phân bổ</div>
            <div id="u-kpi-lop" class="font-display text-2xl font-extrabold text-blue-700 mt-1.5 tabular-nums">0 lớp</div>
            <div class="text-xs text-slate-500 mt-1">Theo kế hoạch đào tạo</div>
          </div>
          <div class="w-10 h-10 rounded-xl bg-blue-50 text-blue-700 flex items-center justify-center shrink-0">
            <i data-lucide="calendar-days" class="w-5 h-5"></i>
          </div>
        </div>

        <div class="exec-card p-4 flex items-start justify-between gap-3">
          <div>
            <div class="text-[11px] font-bold text-slate-500 uppercase tracking-wider">Tổng chỉ tiêu HV Kế hoạch</div>
            <div id="u-kpi-kh" class="font-display text-2xl font-extrabold text-[#0F5132] mt-1.5 tabular-nums">0 học viên</div>
            <div id="u-kpi-name" class="text-xs text-slate-500 mt-1 truncate max-w-[200px]">-</div>
          </div>
          <div class="w-10 h-10 rounded-xl bg-emerald-50 text-emerald-700 flex items-center justify-center shrink-0">
            <i data-lucide="users" class="w-5 h-5"></i>
          </div>
        </div>

        <div class="exec-card p-4 flex flex-col justify-between">
          <div class="flex items-start justify-between gap-3">
            <div>
              <div class="text-[11px] font-bold text-slate-500 uppercase tracking-wider">Phân bổ Trực tiếp / Trực tuyến</div>
              <div id="u-kpi-kh-split" class="text-sm font-bold text-slate-800 mt-1.5 tabular-nums">TT: 0 | Online: 0</div>
            </div>
            <div class="w-10 h-10 rounded-xl bg-amber-50 text-amber-700 flex items-center justify-center shrink-0">
              <i data-lucide="split" class="w-5 h-5"></i>
            </div>
          </div>
          <div class="mt-3 space-y-1">
            <div class="w-full h-2 bg-slate-100 rounded-full overflow-hidden flex">
              <div id="u-kh-bar-tt" class="h-full bg-[#AE1C3F] transition-all duration-300" style="width: 50%"></div>
              <div id="u-kh-bar-on" class="h-full bg-sky-500 transition-all duration-300" style="width: 50%"></div>
            </div>
            <div id="u-kpi-khoi" class="text-[11px] text-slate-500 truncate">-</div>
          </div>
        </div>
      </div>

      <!-- KHỐI 2.5: TRỰC QUAN HÓA LỊCH & THỜI GIAN THAM DỰ (SCHEDULE & DATE VISUALS) -->
      <div id="u-visual-section" class="exec-card p-5 space-y-4">
        <div class="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-100">
          <div class="flex items-center gap-2.5">
            <div class="w-9 h-9 rounded-xl bg-rose-50 text-[#AE1C3F] flex items-center justify-center shrink-0">
              <i data-lucide="calendar-clock" class="w-5 h-5"></i>
            </div>
            <div>
              <h3 class="text-base font-bold text-slate-800">Trực quan hóa Lịch &amp; Thời gian Tham dự Lớp học</h3>
              <p id="u-vis-subtitle" class="text-xs text-slate-600">Theo dõi ngày trùng lịch, dòng thời gian (Gantt) và mật độ quân số đi học theo từng ngày</p>
            </div>
          </div>

          <div id="u-vis-switcher" class="inline-flex flex-wrap rounded-xl bg-slate-100 p-1 border border-slate-200 gap-0.5">
            <button id="u-vis-btn-all" onclick="setUnitVisualMode('all')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition whitespace-nowrap">
              <i data-lucide="layout-dashboard" class="w-3.5 h-3.5 shrink-0"></i><span>Tất cả (3 Visual)</span>
            </button>
            <button id="u-vis-btn-calendar" onclick="setUnitVisualMode('calendar')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
              <i data-lucide="calendar-days" class="w-3.5 h-3.5 shrink-0"></i><span>Lịch Tháng</span>
            </button>
            <button id="u-vis-btn-gantt" onclick="setUnitVisualMode('gantt')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
              <i data-lucide="gantt-chart" class="w-3.5 h-3.5 shrink-0"></i><span>Gantt Timeline</span>
            </button>
            <button id="u-vis-btn-load" onclick="setUnitVisualMode('load')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap">
              <i data-lucide="bar-chart-2" class="w-3.5 h-3.5 shrink-0"></i><span>Mật độ Quân số</span>
            </button>
          </div>
        </div>

        <!-- Note when Chờ lịch (month 0) -->
        <div id="u-vis-unscheduled-note" class="hidden p-5 rounded-xl bg-amber-50/80 border border-amber-200 text-amber-950 text-xs flex items-center gap-3">
          <i data-lucide="clock" class="w-5 h-5 text-[#B45309] shrink-0"></i>
          <span>Các lớp ở mục <strong>Chờ lịch</strong> chưa có ngày bắt đầu / kết thúc cụ thể nên chưa thể hiển thị trên lịch ngày. Hãy chọn một tháng cụ thể (T1-T12) hoặc "Tất cả".</span>
        </div>

        <!-- Year 12-Month Combo Trend (when UNIT_MONTH === 'ALL') -->
        <div id="u-vis-year-wrap" class="hidden space-y-3">
          <div class="flex flex-wrap items-center justify-between gap-2">
            <div class="flex flex-wrap items-center gap-2 text-xs font-bold text-slate-700">
              <span class="px-2.5 py-0.5 rounded-full bg-rose-50 text-[#AE1C3F] border border-rose-200">Xu hướng 12 Tháng năm 2026</span>
              <span class="text-slate-600 font-normal">Số lớp phân bổ (Cột) &amp; Tổng chỉ tiêu học viên (Đường) - Bấm vào tháng trên thanh Pills để xem Lịch ngày, Gantt &amp; Mật độ</span>
            </div>
          </div>
          <div class="h-72"><canvas id="chart-unit-year"></canvas></div>
        </div>

        <!-- Monthly Bento Grid (when UNIT_MONTH in 1..12) -->
        <div id="u-vis-month-grid" class="hidden grid grid-cols-1 lg:grid-cols-12 gap-5">
          <!-- Visual A: Interactive Monthly Calendar Grid -->
          <div id="u-vis-cal-card" class="lg:col-span-12 rounded-2xl border border-slate-200 bg-slate-50/50 p-4 space-y-3">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div class="flex items-center gap-2">
                <span class="w-7 h-7 rounded-lg bg-rose-50 text-[#AE1C3F] flex items-center justify-center shrink-0">
                  <i data-lucide="calendar" class="w-4 h-4"></i>
                </span>
                <div>
                  <h4 id="u-cal-title" class="text-sm font-bold text-slate-800">Lịch Tháng</h4>
                  <p class="text-[11px] text-slate-600">Bấm vào ô ngày hoặc chip mã lớp để lọc bảng lịch học bên dưới theo đúng ngày đó</p>
                </div>
              </div>
              <div class="flex flex-wrap items-center gap-2 text-[11px]">
                <span class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-800 font-semibold whitespace-nowrap">1 lớp</span>
                <span class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-amber-50 border border-amber-300 text-amber-900 font-semibold whitespace-nowrap">2 lớp</span>
                <span class="inline-flex items-center gap-1 px-2 py-0.5 rounded bg-rose-50 border border-[#AE1C3F] text-[#AE1C3F] font-semibold whitespace-nowrap">≥ 3 lớp (Cao điểm)</span>
                <button id="u-clear-date-btn" onclick="clearSelectedUnitDate()" class="hidden inline-flex items-center gap-1 px-2.5 py-1 rounded-full bg-[#AE1C3F] text-white font-semibold hover:bg-[#881337] transition shadow-sm whitespace-nowrap">
                  <i data-lucide="x" class="w-3 h-3 shrink-0"></i><span>Bỏ lọc ngày</span>
                </button>
              </div>
            </div>

            <div class="grid grid-cols-7 gap-1.5 text-center text-[11px] font-bold text-slate-600 uppercase tracking-wider">
              <div class="py-1">T2</div><div class="py-1">T3</div><div class="py-1">T4</div><div class="py-1">T5</div><div class="py-1">T6</div>
              <div class="py-1 text-amber-800">T7</div><div class="py-1 text-rose-800">CN</div>
            </div>
            <div id="u-calendar-grid" class="grid grid-cols-7 gap-1.5"></div>
          </div>

          <!-- Visual B: Gantt Timeline Chart -->
          <div id="u-vis-gantt-card" class="lg:col-span-7 rounded-2xl border border-slate-200 bg-white p-4 space-y-3 flex flex-col">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div class="flex items-center gap-2">
                <span class="w-7 h-7 rounded-lg bg-emerald-50 text-[#0F5132] flex items-center justify-center shrink-0">
                  <i data-lucide="gantt-chart" class="w-4 h-4"></i>
                </span>
                <div>
                  <h4 class="text-sm font-bold text-slate-800">Dòng thời gian Lớp học (Gantt Timeline)</h4>
                  <p id="u-gantt-sub" class="text-[11px] text-slate-600">Các lớp diễn ra song song và kéo dài qua ngày</p>
                </div>
              </div>
              <div class="flex flex-wrap items-center gap-2.5 text-[11px] font-semibold">
                <span class="inline-flex items-center gap-1 text-[#AE1C3F] whitespace-nowrap"><span class="w-2.5 h-2.5 rounded-sm bg-[#AE1C3F]"></span>Trực tiếp</span>
                <span class="inline-flex items-center gap-1 text-[#0F5132] whitespace-nowrap"><span class="w-2.5 h-2.5 rounded-sm bg-[#0F5132]"></span>Trực tuyến</span>
                <span class="inline-flex items-center gap-1 text-indigo-700 whitespace-nowrap"><span class="w-2.5 h-2.5 rounded-sm bg-[#6366F1]"></span>Kết hợp</span>
              </div>
            </div>
            <div id="u-gantt-container" class="overflow-x-auto max-h-[460px] flex-1"></div>
          </div>

          <!-- Visual C: Daily Headcount Load Chart -->
          <div id="u-vis-load-card" class="lg:col-span-5 rounded-2xl border border-slate-200 bg-white p-4 space-y-3 flex flex-col">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <div class="flex items-center gap-2">
                <span class="w-7 h-7 rounded-lg bg-amber-50 text-[#B45309] flex items-center justify-center shrink-0">
                  <i data-lucide="users" class="w-4 h-4"></i>
                </span>
                <div>
                  <h4 class="text-sm font-bold text-slate-800">Mật độ Quân số Đi học Theo Ngày</h4>
                  <p class="text-[11px] text-slate-600">Tổng HV của đơn vị đang học mỗi ngày (Trực tiếp vs Trực tuyến)</p>
                </div>
              </div>
              <span id="u-peak-day-badge" class="px-2.5 py-0.5 rounded-full text-[11px] font-bold bg-rose-50 text-[#AE1C3F] border border-rose-200 whitespace-nowrap"></span>
            </div>
            <div class="h-[390px] flex-1"><canvas id="chart-unit-load"></canvas></div>
          </div>
        </div>
      </div>

      <!-- Active Date Filter Banner above Table/Cards -->
      <div id="u-date-filter-banner" class="hidden px-4 py-2.5 rounded-xl bg-rose-50 border border-[#AE1C3F]/30 text-xs text-slate-800 flex flex-wrap items-center justify-between gap-2">
        <div class="flex items-center gap-2">
          <i data-lucide="filter" class="w-4 h-4 text-[#AE1C3F] shrink-0"></i>
          <span id="u-date-filter-text" class="font-semibold"></span>
        </div>
        <button onclick="clearSelectedUnitDate()" class="inline-flex items-center gap-1 px-3 py-1 rounded-full bg-[#AE1C3F] text-white font-semibold hover:bg-[#881337] transition whitespace-nowrap">
          <i data-lucide="x" class="w-3 h-3 shrink-0"></i><span>Bỏ lọc ngày</span>
        </button>
      </div>

      <!-- KHỐI 3: HIỂN THỊ LỊCH HỌC (TABLE VIEW & AGENDA TIMELINE CARDS) -->
      <div id="u-table-container" class="exec-card overflow-hidden">
        <div class="p-4 sm:p-5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h3 class="text-base font-bold text-slate-800">Lịch tổ chức lớp học &amp; Chỉ tiêu Kế hoạch phân bổ của Đơn vị</h3>
            <p class="text-xs text-slate-500">Chỉ hiển thị Chỉ tiêu Kế hoạch, thời gian, địa điểm/nền tảng và đối tượng học viên</p>
          </div>
          <span class="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-rose-50 text-[#AE1C3F] text-xs font-semibold border border-rose-200">
            <i data-lucide="shield-check" class="w-3.5 h-3.5"></i> Chỉ tiêu Kế hoạch (Tách bạch Trực tiếp &amp; Trực tuyến)
          </span>
        </div>

        <div class="overflow-x-auto max-h-[600px]">
          <table class="w-full text-xs text-left border-collapse table-sticky">
            <thead class="text-slate-600 uppercase text-[11px] tracking-wider border-b border-slate-200">
              <tr>
                <th class="p-3 w-16">Tháng</th>
                <th class="p-3 w-36">Thời gian học</th>
                <th class="p-3">Chương trình đào tạo</th>
                <th class="p-3">Mã lớp</th>
                <th class="p-3">Hình thức</th>
                <th class="p-3">Địa điểm / Nền tảng</th>
                <th class="p-3">Đối tượng học viên</th>
                <th class="p-3 text-right">KH Trực tiếp</th>
                <th class="p-3 text-right">KH Trực tuyến</th>
                <th class="p-3 text-right font-bold bg-rose-50/70 text-[#AE1C3F]">Tổng KH Lớp</th>
              </tr>
            </thead>
            <tbody id="tbody-unit" class="divide-y divide-slate-100 tabular-nums"></tbody>
          </table>
        </div>
      </div>

      <div id="u-cards-container" class="hidden space-y-5"></div>
    </section>

  </main>

  <script>
    // =========================================================================
    // CẤU HÌNH NGUỒN DỮ LIỆU REALTIME GOOGLE SHEETS (GIAI ĐOẠN 2)
    // Khi chuyển sang chạy realtime từ Google Sheets:
    // 1. Đổi enabled: true
    // 2. Điền sheetId của file Google Sheets (chia sẻ quyền xem công khai hoặc nội bộ)
    // =========================================================================
    const AUTH_CONFIG = {
      enabled: __AUTH_ENABLED__,
      webAppUrl: __AUTH_WEB_APP_URL__
    };
    const AUTH_STORAGE_KEY = "AGRI_DASH_AUTH_TOKEN_2026";
    let CURRENT_SESSION = null;
    let LAST_UNIT_EXPORT_ROWS = [];

    const GOOGLE_SHEETS_CONFIG = {
      enabled: false,
      sheetId: "",
      headerRow: 2,
      sheets: {
        units: "01_DM_DON_VI",
        programs: "02_DIM_CHUONG_TRINH",
        classes: "03_KE_HOACH_LOP",
        records: "04_NHAP_LIEU_THUC_TE"
      }
    };

    let DB = null;
    let CURRENT_TAB = "mgmt";
    let GROUP_MODE = "unit_prog";
    let QUICK_FILTER = "all";
    let SORT_STATE = { key: "kh_all", dir: "desc" };
    let PAGE_STATE = { page: 1, size: 25 };
    let PROG_STATUS_FILTER = "all";
    let PROG_VIEW_MODE = "list";
    let PROG_SORT = { key: "kh", dir: "desc" };
    let PROG_PAGE = { page: 1, size: 25 };
    let UNIT_MONTH = "ALL";
    let UNIT_VIEW_MODE = "table";
    let UNIT_VISUAL_MODE = "all";
    let UNIT_SELECTED_DATE = "";
    let MGMT_SCHED_MODE = "all";
    let MGMT_SCHED_DATE = "";
    let MGMT_CAL_MONTH = "";
    let MGMT_SELECTED_CLASS = "";
    let LAST_MGMT_FILTERED = [];
    let LAST_MGMT_TIME_BOUNDS = null;
    let CHART_PROG = null;
    let CHART_MODE = null;
    let CHART_KHOI = null;
    let CHART_MGMT_LOAD = null;
    let CHART_UNIT_YEAR = null;
    let CHART_UNIT_LOAD = null;
    let LAST_EXPORT_ROWS = [];
    let LAST_PROG_EXPORT_ROWS = [];

    const fmtNum = (n) => Number(n || 0).toLocaleString("vi-VN");
    const fmtPct = (num, den) => den > 0 ? ((num / den) * 100).toFixed(1) + "%" : "-";
    const esc = (s) => String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    const toCleanNum = (v) => {
      if (typeof v === "number") return Number.isFinite(v) ? v : 0;
      const cleaned = String(v ?? "").replace(/,/g, "").trim();
      const n = Number(cleaned);
      return Number.isFinite(n) ? n : 0;
    };

    if (window.Chart) {
      Chart.defaults.font.family = "'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif";
      Chart.defaults.color = "#475569";
      Chart.defaults.plugins.tooltip.backgroundColor = "#0F172A";
      Chart.defaults.plugins.tooltip.padding = 10;
      Chart.defaults.plugins.tooltip.cornerRadius = 10;
      Chart.defaults.plugins.tooltip.titleFont = { family: "'Plus Jakarta Sans', 'Inter', sans-serif", weight: "700", size: 12 };
      Chart.defaults.plugins.tooltip.bodyFont = { size: 11 };
    }

    function refreshIcons() {
      if (window.lucide && typeof window.lucide.createIcons === "function") {
        window.lucide.createIcons();
        document.querySelectorAll("svg.lucide").forEach(svg => {
          if (!svg.hasAttribute("aria-hidden")) svg.setAttribute("aria-hidden", "true");
        });
      }
    }

    function modeBadgeHTML(mode) {
      if (mode === "Trực tuyến") {
        return `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold bg-sky-50 text-sky-800 border border-sky-200 whitespace-nowrap"><i data-lucide="video" class="w-3 h-3 shrink-0"></i><span>Trực tuyến</span></span>`;
      }
      if (mode === "Kết hợp") {
        return `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold bg-violet-50 text-violet-800 border border-violet-200 whitespace-nowrap"><i data-lucide="git-merge" class="w-3 h-3 shrink-0"></i><span>Kết hợp</span></span>`;
      }
      return `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-semibold bg-rose-50 text-[#AE1C3F] border border-rose-200 whitespace-nowrap"><i data-lucide="building-2" class="w-3 h-3 shrink-0"></i><span>Trực tiếp</span></span>`;
    }

    function switchTab(tab) {
      if (tab === "mgmt" && CURRENT_SESSION && CURRENT_SESSION.role === "UNIT") {
        tab = "unit";
      }
      CURRENT_TAB = tab;
      document.getElementById("view-mgmt").classList.toggle("hidden", tab !== "mgmt");
      document.getElementById("view-unit").classList.toggle("hidden", tab !== "unit");
      const btnMgmt = document.getElementById("tab-btn-mgmt");
      const btnUnit = document.getElementById("tab-btn-unit");
      btnMgmt.classList.toggle("tab-active", tab === "mgmt");
      btnUnit.classList.toggle("tab-active", tab === "unit");
      btnMgmt.setAttribute("aria-selected", tab === "mgmt" ? "true" : "false");
      btnUnit.setAttribute("aria-selected", tab === "unit" ? "true" : "false");
      if (tab === "unit") renderUnitView();
      refreshIcons();
    }

    function setGroupMode(mode) {
      GROUP_MODE = mode;
      PAGE_STATE.page = 1;
      const mapIds = {
        unit_prog: "grp-btn-unit-prog",
        unit_class: "grp-btn-unit-class",
        unit: "grp-btn-unit"
      };
      Object.entries(mapIds).forEach(([m, id]) => {
        const btn = document.getElementById(id);
        btn.className = m === mode
          ? "px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition"
          : "px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition";
      });
      renderMgmtView();
    }

    function setQuickFilter(qf) {
      QUICK_FILTER = qf;
      PAGE_STATE.page = 1;
      const styles = {
        all: "px-3 py-1 rounded-full text-xs font-semibold border transition",
        rate100: "inline-flex items-center gap-1 px-3 py-1 rounded-full text-xs font-semibold border border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100 transition",
        missing: "inline-flex items-center gap-1 px-3 py-1 rounded-full text-xs font-semibold border border-amber-200 bg-amber-50 text-amber-800 hover:bg-amber-100 transition",
        hybrid: "inline-flex items-center gap-1 px-3 py-1 rounded-full text-xs font-semibold border border-violet-200 bg-violet-50 text-violet-800 hover:bg-violet-100 transition"
      };
      const ids = { all: "qpill-all", rate100: "qpill-rate100", missing: "qpill-missing", hybrid: "qpill-hybrid" };
      Object.entries(ids).forEach(([k, id]) => {
        const el = document.getElementById(id);
        el.className = k === qf ? `${styles[k]} pill-active` : styles[k];
      });
      renderMgmtView();
    }

    function sortMgmtBy(key) {
      if (SORT_STATE.key === key) {
        SORT_STATE.dir = SORT_STATE.dir === "asc" ? "desc" : "asc";
      } else {
        SORT_STATE.key = key;
        SORT_STATE.dir = (key === "ma_dv" || key === "ten_dv" || key === "khoi" || key === "dimLabel") ? "asc" : "desc";
      }
      PAGE_STATE.page = 1;
      renderMgmtView();
    }

    function changePageSize() {
      PAGE_STATE.size = parseInt(document.getElementById("mgmt-page-size").value, 10) || 25;
      PAGE_STATE.page = 1;
      renderMgmtView();
    }

    function goPage(delta) {
      PAGE_STATE.page += delta;
      renderMgmtView();
    }

    // Parse Google Sheets GViz response
    async function fetchGoogleSheetTab(sheetId, sheetName) {
      const hdr = GOOGLE_SHEETS_CONFIG.headerRow || 1;
      const url = `https://docs.google.com/spreadsheets/d/${sheetId}/gviz/tq?tqx=out:json&headers=${hdr}&sheet=${encodeURIComponent(sheetName)}`;
      const res = await fetch(url);
      const text = await res.text();
      const jsonStr = text.substring(text.indexOf("{"), text.lastIndexOf("}") + 1);
      const parsed = JSON.parse(jsonStr);
      const cols = parsed.table.cols.map(c => (c.label || "").trim());
      return parsed.table.rows.map(r => {
        const obj = {};
        r.c.forEach((cell, idx) => {
          const val = cell ? (cell.v !== null && cell.v !== undefined ? cell.v : (cell.f || "")) : "";
          obj[cols[idx] || `col_${idx}`] = cell && typeof cell.v === "number" ? cell.v : (cell ? (cell.f || cell.v || "") : val);
        });
        return obj;
      });
    }

    function normalizeWorkbookSheets(rawUnits, rawPrograms, rawClasses, rawRecords) {
      const unitMap = {};
      const units = [];
      rawUnits.forEach(r => {
        const ma_dv = String(r.Ma_Don_Vi || "").trim();
        if (!ma_dv) return;
        const item = {
          ma_dv,
          ky_hieu: String(r.Ky_Hieu || ma_dv).trim(),
          ten_dv: String(r.Ten_Don_Vi || "").trim(),
          khoi: String(r.Khu_Vuc_Khoi || "").trim() || "Đơn vị mở rộng / Khác",
          trang_thai: String(r.Trang_Thai || "Đang hoạt động").trim()
        };
        units.push(item);
        unitMap[ma_dv] = item;
      });

      const progMap = {};
      const programs = [];
      rawPrograms.forEach(r => {
        const ma_ct = String(r.Ma_Chuong_Trinh || "").trim();
        if (!ma_ct) return;
        const dt = String(r.Doi_Tuong || "").trim();
        const mt = String(r.Mo_Ta_Lop_Hoc || "").trim();
        const item = {
          ma_ct,
          ten_ct: String(r.Ten_Chuong_Trinh || "").trim(),
          mo_ta: mt,
          doi_tuong: dt || mt || "Chưa cập nhật đối tượng",
          nguon_doi_tuong: dt ? "Doi_Tuong" : "Mo_Ta_Lop_Hoc",
          tong_so_lop_kh: toCleanNum(r.Tong_So_Lop_KH)
        };
        programs.push(item);
        progMap[ma_ct] = item;
      });

      const classGroups = {};
      rawClasses.forEach(r => {
        const ma_ct = String(r.Ma_Chuong_Trinh || "").trim();
        const ma_lop = String(r.Ma_Lop || "").trim();
        if (!ma_lop) return;
        const ht = String(r.Hinh_Thuc_To_Chuc || "").trim();
        const dd = String(r.Dia_Diem_Nen_Tang || "").trim();
        const nbd = String(r.Ngay_Bat_Dau || "").trim().slice(0, 10);
        const nkt = String(r.Ngay_Ket_Thuc || "").trim().slice(0, 10);

        if (!classGroups[ma_lop]) {
          let thang = 0;
          if (nbd && nbd.includes("-")) thang = parseInt(nbd.split("-")[1], 10) || 0;
          classGroups[ma_lop] = {
            ma_lop, ma_ct, hinh_thuc_set: [], ngay_bat_dau: nbd, ngay_ket_thuc: nkt,
            thang, dia_diem_list: []
          };
        }
        const g = classGroups[ma_lop];
        if (ht && !g.hinh_thuc_set.includes(ht)) g.hinh_thuc_set.push(ht);
        if (dd) g.dia_diem_list.push(ht ? `${dd} (${ht})` : dd);
      });

      const classes = Object.values(classGroups).map(g => ({
        ma_lop: g.ma_lop,
        ma_ct: g.ma_ct,
        hinh_thuc: (g.hinh_thuc_set.includes("Trực tiếp") && g.hinh_thuc_set.includes("Trực tuyến"))
          ? "Kết hợp" : (g.hinh_thuc_set[0] || "Trực tiếp"),
        ngay_bat_dau: g.ngay_bat_dau,
        ngay_ket_thuc: g.ngay_ket_thuc,
        thang: g.thang,
        dia_diem: [...new Set(g.dia_diem_list)].join(" | ") || "Chưa cập nhật địa điểm"
      }));

      const classMap = Object.fromEntries(classes.map(c => [c.ma_lop, c]));
      const records = [];
      rawRecords.forEach(r => {
        const ma_lop = String(r.Ma_Lop || "").trim();
        const ma_dv = String(r.Ma_DV || "").trim();
        if (!ma_lop || !ma_dv) return;
        const kh_tt = toCleanNum(r.KH_Truc_Tiep);
        const kh_on = toCleanNum(r.KH_Truc_Tuyen);
        const tt_tt = toCleanNum(r.TT_Truc_Tiep);
        const tt_on = toCleanNum(r.TT_Truc_Tuyen);
        records.push({
          id: toCleanNum(r.ID),
          ma_lop,
          ma_ct: (classMap[ma_lop] && classMap[ma_lop].ma_ct) || ma_lop.split("/")[0],
          hinh_thuc: String(r.Hinh_Thuc_Lop || "").trim() || (classMap[ma_lop] ? classMap[ma_lop].hinh_thuc : ""),
          ma_dv,
          kh_tt, kh_on, tt_tt, tt_on,
          vang_tt: Math.max(0, kh_tt - tt_tt),
          vang_on: Math.max(0, kh_on - tt_on)
        });
      });

      return {
        meta: { generated_at: new Date().toLocaleString("vi-VN"), source_file: "Uploaded / Realtime" },
        units, programs, classes, records
      };
    }

    async function postAuthApi(payload) {
      const res = await fetch(AUTH_CONFIG.webAppUrl, {
        method: "POST",
        headers: { "Content-Type": "text/plain;charset=utf-8" },
        body: JSON.stringify(payload)
      });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      return await res.json();
    }

    function toggleAuthPassVis() {
      const inp = document.getElementById("auth-password");
      const icon = document.getElementById("auth-eye-icon");
      if (!inp) return;
      const show = inp.type === "password";
      inp.type = show ? "text" : "password";
      if (icon) icon.setAttribute("data-lucide", show ? "eye-off" : "eye");
      refreshIcons();
    }

    function showAuthLoginScreen(errorMsg = "") {
      document.getElementById("loading-skeleton").classList.add("hidden");
      document.getElementById("cors-banner").classList.add("hidden");
      document.getElementById("app-main").classList.add("hidden");
      document.getElementById("main-nav").classList.add("hidden");
      document.getElementById("auth-user-pill").classList.add("hidden");
      document.getElementById("btn-auth-refresh").classList.add("hidden");
      document.getElementById("btn-auth-logout").classList.add("hidden");
      document.getElementById("upload-label").classList.add("hidden");
      document.getElementById("auth-screen").classList.remove("hidden");
      setBadgeText("Yêu cầu đăng nhập");
      const errEl = document.getElementById("auth-error");
      if (errorMsg) {
        errEl.textContent = errorMsg;
        errEl.classList.remove("hidden");
      } else {
        errEl.classList.add("hidden");
      }
      refreshIcons();
    }

    function applySessionPermissions() {
      if (!CURRENT_SESSION) return;
      const isUnit = CURRENT_SESSION.role === "UNIT";
      document.getElementById("auth-screen").classList.add("hidden");
      document.getElementById("auth-user-pill").classList.remove("hidden");
      document.getElementById("auth-user-label").textContent = isUnit
        ? `${CURRENT_SESSION.ma_dv} - ${CURRENT_SESSION.ten_hien_thi}`
        : `ADMIN - ${CURRENT_SESSION.ten_hien_thi}`;
      document.getElementById("btn-auth-refresh").classList.remove("hidden");
      document.getElementById("btn-auth-logout").classList.remove("hidden");
      document.getElementById("upload-label").classList.toggle("hidden", AUTH_CONFIG.enabled);

      const mainNav = document.getElementById("main-nav");
      const btnMgmt = document.getElementById("tab-btn-mgmt");
      const viewMgmt = document.getElementById("view-mgmt");
      const searchWrap = document.getElementById("u-search-wrap");
      const matchBadge = document.getElementById("u-unit-match-badge");
      const uSelectDv = document.getElementById("u-select-dv");

      if (isUnit) {
        mainNav.classList.remove("hidden");
        btnMgmt.classList.add("hidden");
        viewMgmt.classList.add("hidden");
        if (searchWrap) searchWrap.classList.add("hidden");
        if (matchBadge) matchBadge.classList.add("hidden");
        uSelectDv.disabled = true;
        uSelectDv.classList.add("bg-slate-50", "cursor-not-allowed");
        switchTab("unit");
      } else {
        mainNav.classList.remove("hidden");
        btnMgmt.classList.remove("hidden");
        if (searchWrap) searchWrap.classList.remove("hidden");
        if (matchBadge) matchBadge.classList.remove("hidden");
        uSelectDv.disabled = false;
        uSelectDv.classList.remove("bg-slate-50", "cursor-not-allowed");
        switchTab("mgmt");
      }
    }

    async function handleAuthLogin(e) {
      e.preventDefault();
      const username = (document.getElementById("auth-username").value || "").trim();
      const password = document.getElementById("auth-password").value || "";
      const errEl = document.getElementById("auth-error");
      const btn = document.getElementById("auth-submit-btn");
      errEl.classList.add("hidden");
      btn.disabled = true;
      btn.innerHTML = `<span class="w-4 h-4 rounded-full border-2 border-white border-t-transparent animate-spin"></span><span>Đang xác thực...</span>`;

      try {
        const res = await postAuthApi({ action: "login", username, password });
        if (!res || !res.ok) {
          errEl.textContent = (res && res.error) || "Đăng nhập không thành công.";
          errEl.classList.remove("hidden");
          return;
        }
        sessionStorage.setItem(AUTH_STORAGE_KEY, res.token);
        CURRENT_SESSION = res.session;
        DB = res.data;
        document.getElementById("auth-password").value = "";
        document.getElementById("app-main").classList.remove("hidden");
        setBadgeText(`${DB.meta.source_file} • ${DB.meta.generated_at}`);
        bootstrapUI();
        applySessionPermissions();
      } catch (err) {
        console.error("Auth login error:", err);
        errEl.textContent = "Không thể kết nối máy chủ xác thực Google Apps Script. Vui lòng thử lại.";
        errEl.classList.remove("hidden");
      } finally {
        btn.disabled = false;
        btn.innerHTML = `<i data-lucide="log-in" class="w-4 h-4"></i><span>Đăng nhập hệ thống</span>`;
        refreshIcons();
      }
    }

    async function refreshAuthSession() {
      if (!AUTH_CONFIG.enabled) return;
      const token = sessionStorage.getItem(AUTH_STORAGE_KEY);
      if (!token) { showAuthLoginScreen(); return; }
      const btn = document.getElementById("btn-auth-refresh");
      if (btn) btn.disabled = true;
      try {
        const res = await postAuthApi({ action: "refresh", token });
        if (!res || !res.ok) {
          sessionStorage.removeItem(AUTH_STORAGE_KEY);
          CURRENT_SESSION = null;
          DB = null;
          showAuthLoginScreen((res && res.error) || "Phiên đăng nhập đã hết hạn.");
          return;
        }
        CURRENT_SESSION = res.session;
        DB = res.data;
        setBadgeText(`${DB.meta.source_file} • ${DB.meta.generated_at}`);
        bootstrapUI();
        applySessionPermissions();
      } catch (err) {
        alert("Lỗi làm mới dữ liệu: " + err.message);
      } finally {
        if (btn) btn.disabled = false;
        refreshIcons();
      }
    }

    function logoutAuthSession() {
      const token = sessionStorage.getItem(AUTH_STORAGE_KEY);
      if (AUTH_CONFIG.enabled && AUTH_CONFIG.webAppUrl && token) {
        postAuthApi({ action: "logout", token }).catch(() => {});
      }
      sessionStorage.removeItem(AUTH_STORAGE_KEY);
      CURRENT_SESSION = null;
      DB = null;
      LAST_EXPORT_ROWS = [];
      LAST_UNIT_EXPORT_ROWS = [];
      showAuthLoginScreen();
    }

    async function initApp() {
      refreshIcons();
      if (AUTH_CONFIG.enabled && AUTH_CONFIG.webAppUrl) {
        const token = sessionStorage.getItem(AUTH_STORAGE_KEY);
        if (!token) {
          showAuthLoginScreen();
          return;
        }
        try {
          const res = await postAuthApi({ action: "refresh", token });
          if (!res || !res.ok) {
            sessionStorage.removeItem(AUTH_STORAGE_KEY);
            showAuthLoginScreen((res && res.error) || "");
            return;
          }
          CURRENT_SESSION = res.session;
          DB = res.data;
          document.getElementById("loading-skeleton").classList.add("hidden");
          document.getElementById("app-main").classList.remove("hidden");
          setBadgeText(`${DB.meta.source_file} • ${DB.meta.generated_at}`);
          bootstrapUI();
          applySessionPermissions();
        } catch (err) {
          showAuthLoginScreen("Không thể kết nối máy chủ xác thực. Vui lòng đăng nhập lại.");
        }
        refreshIcons();
        return;
      }

      try {
        if (GOOGLE_SHEETS_CONFIG.enabled && GOOGLE_SHEETS_CONFIG.sheetId) {
          const [u, p, c, r] = await Promise.all([
            fetchGoogleSheetTab(GOOGLE_SHEETS_CONFIG.sheetId, GOOGLE_SHEETS_CONFIG.sheets.units),
            fetchGoogleSheetTab(GOOGLE_SHEETS_CONFIG.sheetId, GOOGLE_SHEETS_CONFIG.sheets.programs),
            fetchGoogleSheetTab(GOOGLE_SHEETS_CONFIG.sheetId, GOOGLE_SHEETS_CONFIG.sheets.classes),
            fetchGoogleSheetTab(GOOGLE_SHEETS_CONFIG.sheetId, GOOGLE_SHEETS_CONFIG.sheets.records)
          ]);
          DB = normalizeWorkbookSheets(u, p, c, r);
          setBadgeText("Nguồn: Google Sheets Realtime");
        } else {
          const res = await fetch("data.json");
          if (!res.ok) throw new Error("Cannot fetch data.json");
          DB = await res.json();
          setBadgeText(`${DB.meta.source_file} • ${DB.meta.generated_at}`);
        }
        document.getElementById("loading-skeleton").classList.add("hidden");
        document.getElementById("app-main").classList.remove("hidden");
        bootstrapUI();
      } catch (err) {
        console.warn("Auto-load failed, showing manual file picker:", err);
        document.getElementById("loading-skeleton").classList.add("hidden");
        document.getElementById("cors-banner").classList.remove("hidden");
        setBadgeText("Chưa nạp dữ liệu");
      }
      refreshIcons();
    }

    function setBadgeText(txt) {
      const badge = document.getElementById("data-source-badge");
      badge.innerHTML = `<i data-lucide="database" class="w-3.5 h-3.5"></i><span>${esc(txt)}</span>`;
    }

    document.getElementById("file-uploader").addEventListener("change", async (e) => {
      const file = e.target.files[0];
      if (!file) return;
      if (file.name.endsWith(".json")) {
        const text = await file.text();
        DB = JSON.parse(text);
      } else {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: "array" });
        const toRows = (name) => XLSX.utils.sheet_to_json(wb.Sheets[name], { range: 1, defval: "" });
        DB = normalizeWorkbookSheets(
          toRows("01_DM_DON_VI"),
          toRows("02_DIM_CHUONG_TRINH"),
          toRows("03_KE_HOACH_LOP"),
          toRows("04_NHAP_LIEU_THUC_TE")
        );
      }
      document.getElementById("cors-banner").classList.add("hidden");
      document.getElementById("loading-skeleton").classList.add("hidden");
      document.getElementById("app-main").classList.remove("hidden");
      setBadgeText(`Nguồn: ${file.name}`);
      bootstrapUI();
      refreshIcons();
    });

    function populateUnitSelect(filterText = "") {
      const kw = filterText.trim().toLowerCase();
      const select = document.getElementById("u-select-dv");
      const clearBtn = document.getElementById("u-search-clear");
      const matchBadge = document.getElementById("u-unit-match-badge");
      if (clearBtn) clearBtn.classList.toggle("hidden", !filterText.trim());
      const currentVal = select.value;
      const filteredUnits = DB.units.filter(u =>
        !kw || u.ma_dv.toLowerCase().includes(kw) || u.ten_dv.toLowerCase().includes(kw) || u.ky_hieu.toLowerCase().includes(kw)
      );
      if (matchBadge) {
        matchBadge.textContent = kw ? `Khớp ${filteredUnits.length}/${DB.units.length}` : `${DB.units.length} ĐV`;
        matchBadge.className = kw && filteredUnits.length === 0
          ? "px-2 py-0.5 rounded-full text-[11px] font-bold bg-rose-50 text-[#AE1C3F] border border-rose-200 whitespace-nowrap shrink-0 tabular-nums"
          : "px-2 py-0.5 rounded-full text-[11px] font-bold bg-slate-100 text-slate-700 border border-slate-200 whitespace-nowrap shrink-0 tabular-nums";
      }
      select.innerHTML = filteredUnits.length
        ? filteredUnits.map(u => `<option value="${esc(u.ma_dv)}">${esc(u.ma_dv)} - ${esc(u.ten_dv)}</option>`).join("")
        : `<option value="">Không tìm thấy đơn vị</option>`;
      if (filteredUnits.some(u => u.ma_dv === currentVal)) {
        select.value = currentVal;
      }
    }

    function clearUnitSearch() {
      const inp = document.getElementById("u-search-dv");
      inp.value = "";
      UNIT_SELECTED_DATE = "";
      populateUnitSelect("");
      renderUnitView();
      inp.focus();
    }

    function toggleMgmtFilterBar() {
      const grid = document.getElementById("mgmt-filter-grid");
      const timeBar = document.getElementById("mgmt-time-filter-bar");
      const quickRow = document.getElementById("mgmt-quick-row");
      const btn = document.getElementById("btn-toggle-filters");
      const collapsed = !grid.classList.contains("hidden");
      grid.classList.toggle("hidden", collapsed);
      if (timeBar) timeBar.classList.toggle("hidden", collapsed);
      quickRow.classList.toggle("pt-2", !collapsed);
      quickRow.classList.toggle("border-t", !collapsed);
      btn.setAttribute("aria-expanded", collapsed ? "false" : "true");
      btn.innerHTML = collapsed
        ? `<i data-lucide="chevron-down" class="w-3.5 h-3.5 shrink-0"></i><span>Mở rộng</span>`
        : `<i data-lucide="chevron-up" class="w-3.5 h-3.5 shrink-0"></i><span>Thu gọn</span>`;
      refreshIcons();
    }

    function bootstrapUI() {
      DB.unitMap = Object.fromEntries(DB.units.map(u => [u.ma_dv, u]));
      DB.progMap = Object.fromEntries(DB.programs.map(p => [p.ma_ct, p]));
      DB.classMap = Object.fromEntries(DB.classes.map(c => [c.ma_lop, c]));

      const khoiList = [...new Set(DB.units.map(u => u.khoi))].sort();
      document.getElementById("f-khoi").innerHTML = '<option value="">Tất cả Khối / Khu vực</option>' +
        khoiList.map(k => `<option value="${esc(k)}">${esc(k)}</option>`).join("");

      const unitOptions = DB.units.map(u => `<option value="${esc(u.ma_dv)}">${esc(u.ma_dv)} - ${esc(u.ten_dv)}</option>`).join("");
      document.getElementById("f-dv").innerHTML = `<option value="">Tất cả Đơn vị (${DB.units.length})</option>` + unitOptions;
      populateUnitSelect("");

      const progOptions = DB.programs.map(p => `<option value="${esc(p.ma_ct)}">${esc(p.ma_ct)} - ${esc(p.ten_ct)}</option>`).join("");
      document.getElementById("f-ct").innerHTML = `<option value="">Tất cả Chương trình (${DB.programs.length})</option>` + progOptions;

      const classOptions = DB.classes.map(c => `<option value="${esc(c.ma_lop)}">${esc(c.ma_lop)}</option>`).join("");
      document.getElementById("f-lop").innerHTML = `<option value="">Tất cả Lớp học (${DB.classes.length})</option>` + classOptions;

      initMgmtTimeControls();

      ["f-khoi", "f-dv", "f-ct", "f-lop", "f-hinhthuc"].forEach(id => {
        document.getElementById(id).onchange = () => { PAGE_STATE.page = 1; PROG_PAGE.page = 1; MGMT_SCHED_DATE = ""; renderMgmtView(); };
      });
      document.getElementById("search-mgmt-table").oninput = () => { PAGE_STATE.page = 1; renderMgmtView(); };
      document.getElementById("search-prog-status").oninput = () => { PROG_PAGE.page = 1; renderUnitProgramSection(getFilteredMgmtRecords()); };

      document.getElementById("u-search-dv").oninput = (e) => {
        UNIT_SELECTED_DATE = "";
        populateUnitSelect(e.target.value);
        renderUnitView();
      };
      document.getElementById("u-select-dv").onchange = () => { UNIT_SELECTED_DATE = ""; renderUnitView(); };
      document.getElementById("u-select-ct").onchange = () => { UNIT_SELECTED_DATE = ""; renderUnitView(); };

      if (CURRENT_SESSION && CURRENT_SESSION.role === "UNIT") {
        const uSel = document.getElementById("u-select-dv");
        const targetDv = CURRENT_SESSION.ma_dv;
        if (targetDv) {
          const hasOpt = Array.from(uSel.options).some(o => o.value === targetDv);
          if (!hasOpt) {
            uSel.innerHTML = `<option value="${esc(targetDv)}">${esc(targetDv)} - ${esc(CURRENT_SESSION.ten_hien_thi || targetDv)}</option>`;
          }
          uSel.value = targetDv;
        }
        renderUnitView();
      } else {
        renderMgmtView();
        renderUnitView();
      }
      refreshIcons();
    }

    function resetMgmtFilters() {
      ["f-khoi", "f-dv", "f-ct", "f-lop", "f-hinhthuc"].forEach(id => document.getElementById(id).value = "");
      document.getElementById("search-mgmt-table").value = "";
      document.getElementById("f-time-mode").value = "all";
      document.getElementById("f-date-from").value = "";
      document.getElementById("f-date-to").value = "";
      const schedSearch = document.getElementById("m-sched-search");
      if (schedSearch) schedSearch.value = "";
      MGMT_SCHED_DATE = "";
      syncMgmtTimeUI();
      PAGE_STATE.page = 1;
      PROG_PAGE.page = 1;
      setQuickFilter("all");
    }

    function getFilteredMgmtRecords() {
      const khoi = document.getElementById("f-khoi").value;
      const dv = document.getElementById("f-dv").value;
      const ct = document.getElementById("f-ct").value;
      const lop = document.getElementById("f-lop").value;
      const ht = document.getElementById("f-hinhthuc").value;
      const timeBounds = getActiveMgmtTimeBounds();
      return DB.records.filter(r => {
        const u = DB.unitMap[r.ma_dv] || {};
        const cls = DB.classMap[r.ma_lop] || {};
        if (khoi && u.khoi !== khoi) return false;
        if (dv && r.ma_dv !== dv) return false;
        if (ct && r.ma_ct !== ct) return false;
        if (lop && r.ma_lop !== lop) return false;
        if (ht && r.hinh_thuc !== ht) return false;
        if (!matchesMgmtTimeBounds(cls.ngay_bat_dau, timeBounds)) return false;
        if (QUICK_FILTER === "hybrid" && r.hinh_thuc !== "Kết hợp") return false;
        return true;
      });
    }

    function initMgmtTimeControls() {
      const yearsSet = new Set(["2026"]);
      const monthCounts = {};
      DB.classes.forEach(c => {
        if (isValidYMD(c.ngay_bat_dau)) {
          yearsSet.add(c.ngay_bat_dau.slice(0, 4));
          const ym = c.ngay_bat_dau.slice(0, 7);
          monthCounts[ym] = (monthCounts[ym] || 0) + 1;
        }
      });
      const years = [...yearsSet].sort();
      const ySelect = document.getElementById("f-time-year");
      ySelect.innerHTML = years.map(y => `<option value="${y}">Năm ${y}</option>`).join("");
      ySelect.value = years.includes("2026") ? "2026" : years[0];

      const baseYear = ySelect.value || "2026";
      const mSelect = document.getElementById("f-time-month");
      const mOpts = [];
      for (let m = 1; m <= 12; m++) {
        const padM = String(m).padStart(2, "0");
        const ym = `${baseYear}-${padM}`;
        const cnt = monthCounts[ym] || 0;
        mOpts.push(`<option value="${m}">Tháng ${padM}/${baseYear} (${cnt} lớp)</option>`);
      }
      mSelect.innerHTML = mOpts.join("");
      syncMgmtTimeUI();
    }

    function syncMgmtTimeUI() {
      const mode = document.getElementById("f-time-mode").value;
      ["all", "month", "quarter", "half", "year", "custom", "unscheduled"].forEach(k => {
        const el = document.getElementById("f-time-wrap-" + k);
        if (el) el.classList.toggle("hidden", k !== mode);
      });
      const qVal = document.getElementById("f-time-quarter").value;
      const hVal = document.getElementById("f-time-half").value;
      const presetMap = {
        all: mode === "all",
        q1: mode === "quarter" && qVal === "1",
        q2: mode === "quarter" && qVal === "2",
        q3: mode === "quarter" && qVal === "3",
        q4: mode === "quarter" && qVal === "4",
        h1: mode === "half" && hVal === "1",
        h2: mode === "half" && hVal === "2"
      };
      Object.entries(presetMap).forEach(([k, active]) => {
        const btn = document.getElementById("tpreset-" + k);
        if (!btn) return;
        btn.className = active
          ? "px-2.5 py-1 rounded-lg text-[11px] font-bold bg-[#AE1C3F] text-white border border-[#AE1C3F] shadow-sm transition whitespace-nowrap"
          : "px-2.5 py-1 rounded-lg text-[11px] font-semibold border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 transition whitespace-nowrap";
      });
    }

    function onMgmtTimeModeChange() {
      MGMT_SCHED_DATE = "";
      MGMT_CAL_MONTH = "";
      MGMT_SELECTED_CLASS = "";
      syncMgmtTimeUI();
      PAGE_STATE.page = 1;
      PROG_PAGE.page = 1;
      renderMgmtView();
    }

    function onMgmtTimeValueChange() {
      MGMT_SCHED_DATE = "";
      MGMT_CAL_MONTH = "";
      MGMT_SELECTED_CLASS = "";
      syncMgmtTimeUI();
      PAGE_STATE.page = 1;
      PROG_PAGE.page = 1;
      renderMgmtView();
    }

    function applyMgmtTimePreset(preset) {
      const modeEl = document.getElementById("f-time-mode");
      if (preset === "all") {
        modeEl.value = "all";
      } else if (preset.startsWith("q")) {
        modeEl.value = "quarter";
        document.getElementById("f-time-quarter").value = preset.slice(1);
      } else if (preset.startsWith("h")) {
        modeEl.value = "half";
        document.getElementById("f-time-half").value = preset.slice(1);
      }
      onMgmtTimeValueChange();
    }

    function getActiveMgmtTimeBounds() {
      const mode = (document.getElementById("f-time-mode") && document.getElementById("f-time-mode").value) || "all";
      const yearEl = document.getElementById("f-time-year");
      const year = (yearEl && yearEl.value) ? yearEl.value : "2026";
      const yNum = parseInt(year, 10) || 2026;
      const lastDay = (m) => String(new Date(yNum, m, 0).getDate()).padStart(2, "0");

      if (mode === "month") {
        const m = parseInt(document.getElementById("f-time-month").value, 10) || 1;
        const padM = String(m).padStart(2, "0");
        return { mode, year, month: m, label: `Tháng ${padM}/${year}`, startYmd: `${year}-${padM}-01`, endYmd: `${year}-${padM}-${lastDay(m)}` };
      }
      if (mode === "quarter") {
        const q = parseInt(document.getElementById("f-time-quarter").value, 10) || 1;
        const sm = (q - 1) * 3 + 1;
        const em = q * 3;
        const roman = ["I", "II", "III", "IV"][q - 1];
        return {
          mode, year, quarter: q,
          label: `Quý ${roman}/${year}`,
          startYmd: `${year}-${String(sm).padStart(2, "0")}-01`,
          endYmd: `${year}-${String(em).padStart(2, "0")}-${lastDay(em)}`
        };
      }
      if (mode === "half") {
        const h = parseInt(document.getElementById("f-time-half").value, 10) || 1;
        const sm = h === 1 ? 1 : 7;
        const em = h === 1 ? 6 : 12;
        return {
          mode, year, half: h,
          label: h === 1 ? `6 tháng đầu ${year}` : `6 tháng cuối ${year}`,
          startYmd: `${year}-${String(sm).padStart(2, "0")}-01`,
          endYmd: `${year}-${String(em).padStart(2, "0")}-${lastDay(em)}`
        };
      }
      if (mode === "year") {
        return { mode, year, label: `Năm ${year}`, startYmd: `${year}-01-01`, endYmd: `${year}-12-31` };
      }
      if (mode === "custom") {
        let from = document.getElementById("f-date-from").value || "";
        let to = document.getElementById("f-date-to").value || "";
        if (from && to && from > to) {
          const tmp = from; from = to; to = tmp;
        }
        let label = "Khoảng tự chọn";
        if (from && to) label = `${fmtDM(from)} - ${fmtDM(to)}`;
        else if (from) label = `Từ ${fmtDM(from)}`;
        else if (to) label = `Đến ${fmtDM(to)}`;
        return { mode, year, label, startYmd: from, endYmd: to };
      }
      if (mode === "unscheduled") {
        return { mode, year, label: "Chưa chốt ngày", startYmd: "", endYmd: "" };
      }
      return { mode: "all", year, label: "Cả năm", startYmd: "", endYmd: "" };
    }

    function matchesMgmtTimeBounds(ngayBatDau, bounds) {
      if (!bounds || bounds.mode === "all") return true;
      if (bounds.mode === "unscheduled") return !isValidYMD(ngayBatDau);
      if (!isValidYMD(ngayBatDau)) return false;
      if (bounds.startYmd && ngayBatDau < bounds.startYmd) return false;
      if (bounds.endYmd && ngayBatDau > bounds.endYmd) return false;
      return true;
    }

    // ==================== TAB 1 RENDERING ====================
    function renderMgmtView() {
      if (!DB) return;
      const khoi = document.getElementById("f-khoi").value;
      const dv = document.getElementById("f-dv").value;
      const ct = document.getElementById("f-ct").value;
      const lop = document.getElementById("f-lop").value;
      const ht = document.getElementById("f-hinhthuc").value;
      const kw = document.getElementById("search-mgmt-table").value.trim().toLowerCase();
      const timeBounds = getActiveMgmtTimeBounds();

      const filtered = getFilteredMgmtRecords();
      LAST_MGMT_FILTERED = filtered;
      LAST_MGMT_TIME_BOUNDS = timeBounds;

      // Tier 2: KPIs
      let kh_tt = 0, kh_on = 0, tt_tt = 0, tt_on = 0, v_tt = 0, v_on = 0;
      const setLop = new Set(), setCt = new Set();
      filtered.forEach(r => {
        kh_tt += r.kh_tt; kh_on += r.kh_on;
        tt_tt += r.tt_tt; tt_on += r.tt_on;
        v_tt += r.vang_tt; v_on += r.vang_on;
        setLop.add(r.ma_lop); setCt.add(r.ma_ct);
      });

      const kh_all = kh_tt + kh_on;
      const tt_all = tt_tt + tt_on;
      const v_all = v_tt + v_on;

      let plannedLopTotal = 0;
      if (timeBounds.mode === "all") {
        setCt.forEach(mc => {
          const p = DB.progMap[mc];
          if (p && p.tong_so_lop_kh) plannedLopTotal += p.tong_so_lop_kh;
        });
      } else {
        plannedLopTotal = DB.classes.filter(c => {
          if (ct && c.ma_ct !== ct) return false;
          if (lop && c.ma_lop !== lop) return false;
          if (ht && c.hinh_thuc !== ht) return false;
          if (QUICK_FILTER === "hybrid" && c.hinh_thuc !== "Kết hợp") return false;
          return matchesMgmtTimeBounds(c.ngay_bat_dau, timeBounds);
        }).length;
      }
      if (plannedLopTotal < setLop.size) plannedLopTotal = setLop.size;

      document.getElementById("kpi-classes").textContent = `${fmtNum(setLop.size)} lớp`;
      document.getElementById("kpi-classes-plan").textContent = `/ ${fmtNum(plannedLopTotal)} lớp KH`;
      const clsPct = plannedLopTotal > 0 ? Math.min(100, (setLop.size / plannedLopTotal) * 100) : 0;
      document.getElementById("kpi-classes-bar").style.width = `${clsPct.toFixed(1)}%`;
      document.getElementById("kpi-programs").textContent = `Thuộc ${fmtNum(setCt.size)} chương trình`;

      // KPI 2: KH
      document.getElementById("kpi-kh-total").textContent = fmtNum(kh_all);
      const khPctTt = kh_all > 0 ? (kh_tt / kh_all) * 100 : 0;
      const khPctOn = kh_all > 0 ? (kh_on / kh_all) * 100 : 0;
      document.getElementById("kpi-kh-bar-tt").style.width = `${khPctTt.toFixed(1)}%`;
      document.getElementById("kpi-kh-bar-on").style.width = `${khPctOn.toFixed(1)}%`;
      document.getElementById("kpi-kh-split").innerHTML = `<span>TT: <strong>${fmtNum(kh_tt)}</strong> (${khPctTt.toFixed(0)}%)</span><span>Online: <strong>${fmtNum(kh_on)}</strong> (${khPctOn.toFixed(0)}%)</span>`;

      // KPI 3: TT
      document.getElementById("kpi-tt-total").textContent = fmtNum(tt_all);
      document.getElementById("kpi-tt-badge").textContent = `${fmtPct(tt_all, kh_all)} KH`;
      const ttPctTt = tt_all > 0 ? (tt_tt / tt_all) * 100 : 0;
      const ttPctOn = tt_all > 0 ? (tt_on / tt_all) * 100 : 0;
      document.getElementById("kpi-tt-bar-tt").style.width = `${ttPctTt.toFixed(1)}%`;
      document.getElementById("kpi-tt-bar-on").style.width = `${ttPctOn.toFixed(1)}%`;
      document.getElementById("kpi-tt-split").innerHTML = `<span>TT: <strong>${fmtNum(tt_tt)}</strong></span><span>Online: <strong>${fmtNum(tt_on)}</strong></span>`;

      // KPI 4: Vang
      document.getElementById("kpi-vang-total").textContent = fmtNum(v_all);
      document.getElementById("kpi-vang-badge").textContent = `${fmtPct(v_all, kh_all)} trên KH`;
      const vPctTt = v_all > 0 ? (v_tt / v_all) * 100 : 0;
      const vPctOn = v_all > 0 ? (v_on / v_all) * 100 : 0;
      document.getElementById("kpi-vang-bar-tt").style.width = `${vPctTt.toFixed(1)}%`;
      document.getElementById("kpi-vang-bar-on").style.width = `${vPctOn.toFixed(1)}%`;
      document.getElementById("kpi-vang-split").innerHTML = `<span>Vắng TT: <strong>${fmtNum(v_tt)}</strong></span><span>Vắng Online: <strong>${fmtNum(v_on)}</strong></span>`;

      // KPI 5: Gauge Rate
      const rateTotal = kh_all > 0 ? (tt_all / kh_all) * 100 : 0;
      const gaugeMaxLen = 150.8;
      const clampedRatio = Math.min(1, Math.max(0, rateTotal / 100));
      const arc = document.getElementById("kpi-gauge-arc");
      arc.style.strokeDashoffset = (gaugeMaxLen * (1 - clampedRatio)).toFixed(2);
      arc.style.stroke = rateTotal >= 100 ? "#10B981" : (rateTotal >= 80 ? "#F59E0B" : "#AE1C3F");
      document.getElementById("kpi-rate-total").textContent = kh_all > 0 ? `${rateTotal.toFixed(1)}%` : "-";
      document.getElementById("kpi-rate-split").innerHTML =
        `<span class="px-2 py-0.5 rounded-md bg-rose-50 text-[#AE1C3F]">TT: ${fmtPct(tt_tt, kh_tt)}</span>` +
        `<span class="px-2 py-0.5 rounded-md bg-sky-50 text-sky-800">Online: ${fmtPct(tt_on, kh_on)}</span>`;

      const summaryLabels = [];
      if (timeBounds.mode !== "all") summaryLabels.push(`Kỳ: ${timeBounds.label}`);
      if (khoi) summaryLabels.push(`Khối: ${khoi}`);
      if (dv) summaryLabels.push(`ĐV: ${dv}`);
      if (ct) summaryLabels.push(`CT: ${ct}`);
      if (lop) summaryLabels.push(`Lớp: ${lop}`);
      if (ht) summaryLabels.push(`Hình thức: ${ht}`);
      const activeSelectCount = summaryLabels.length;
      if (QUICK_FILTER === "rate100") summaryLabels.push("Lọc nhanh: Đạt ≥ 100%");
      if (QUICK_FILTER === "missing") summaryLabels.push("Lọc nhanh: Thiếu học viên");
      if (QUICK_FILTER === "hybrid") summaryLabels.push("Lọc nhanh: Lớp Kết hợp");
      const totalActiveFilters = activeSelectCount + (QUICK_FILTER !== "all" ? 1 : 0) + (kw ? 1 : 0);
      const resetLbl = document.getElementById("btn-reset-label");
      if (resetLbl) resetLbl.textContent = totalActiveFilters > 0 ? `Đặt lại (${totalActiveFilters})` : "Đặt lại bộ lọc";
      document.getElementById("active-filter-summary").textContent =
        summaryLabels.length ? summaryLabels.join(" • ") : `Toàn bộ ${fmtNum(filtered.length)} bản ghi`;

      renderMgmtCharts(filtered);
      renderMgmtScheduleSection(filtered, timeBounds);
      renderMgmtTable(filtered, kw);
      renderUnitProgramSection(filtered);
    }

    const barLabelPlugin = {
      id: "barLabelPlugin",
      afterDatasetsDraw(chart) {
        const { ctx } = chart;
        const dsMeta0 = chart.getDatasetMeta(0);
        const dsMeta1 = chart.getDatasetMeta(1);
        if (!dsMeta0 || !dsMeta1) return;
        ctx.save();
        ctx.font = "600 10px Inter, sans-serif";
        ctx.textBaseline = "middle";
        dsMeta1.data.forEach((bar, i) => {
          const kh = chart.data.datasets[0].data[i] || 0;
          const tt = chart.data.datasets[1].data[i] || 0;
          const pct = kh > 0 ? ((tt / kh) * 100).toFixed(0) + "%" : "";
          ctx.fillStyle = tt >= kh ? "#0F5132" : "#AE1C3F";
          ctx.fillText(`${fmtNum(tt)} (${pct})`, bar.x + 6, bar.y);
        });
        ctx.restore();
      }
    };

    const refLine100Plugin = {
      id: "refLine100Plugin",
      afterDatasetsDraw(chart) {
        const { ctx, chartArea, scales } = chart;
        if (!scales.x) return;
        const xPos = scales.x.getPixelForValue(100);
        if (xPos < chartArea.left || xPos > chartArea.right) return;
        ctx.save();
        ctx.beginPath();
        ctx.setLineDash([4, 4]);
        ctx.strokeStyle = "#0F172A";
        ctx.lineWidth = 1.5;
        ctx.moveTo(xPos, chartArea.top);
        ctx.lineTo(xPos, chartArea.bottom);
        ctx.stroke();
        ctx.fillStyle = "#0F172A";
        ctx.font = "700 10px Inter, sans-serif";
        ctx.fillText("100%", xPos - 14, chartArea.top - 5);
        ctx.restore();
      }
    };

    function renderMgmtCharts(filtered) {
      // Chart 1: Top 12 Programs Horizontal Grouped Bar
      const progAgg = {};
      filtered.forEach(r => {
        if (!progAgg[r.ma_ct]) progAgg[r.ma_ct] = { kh: 0, tt: 0 };
        progAgg[r.ma_ct].kh += (r.kh_tt + r.kh_on);
        progAgg[r.ma_ct].tt += (r.tt_tt + r.tt_on);
      });
      const topProg = Object.entries(progAgg).sort((a, b) => b[1].kh - a[1].kh).slice(0, 12);

      if (CHART_PROG) CHART_PROG.destroy();
      CHART_PROG = new Chart(document.getElementById("chart-program"), {
        type: "bar",
        data: {
          labels: topProg.map(x => x[0]),
          datasets: [
            { label: "Kế hoạch", data: topProg.map(x => x[1].kh), backgroundColor: "#CBD5E1", borderRadius: 4 },
            { label: "Thực tế", data: topProg.map(x => x[1].tt), backgroundColor: "#AE1C3F", borderRadius: 4 }
          ]
        },
        options: {
          indexAxis: "y",
          responsive: true,
          maintainAspectRatio: false,
          layout: { padding: { right: 68 } },
          plugins: { legend: { position: "top", labels: { boxWidth: 12, font: { size: 11 } } } },
          scales: {
            x: { grid: { color: "#F1F5F9" }, ticks: { font: { size: 10 } } },
            y: { grid: { display: false }, ticks: { font: { size: 11, weight: "600" } } }
          }
        },
        plugins: [barLabelPlugin]
      });

      // Chart 2: Doughnut by Mode (Trực tiếp, Trực tuyến, Kết hợp)
      const modeAgg = { "Trực tiếp": 0, "Trực tuyến": 0, "Kết hợp": 0 };
      filtered.forEach(r => {
        const m = modeAgg.hasOwnProperty(r.hinh_thuc) ? r.hinh_thuc : "Trực tiếp";
        modeAgg[m] += (r.tt_tt + r.tt_on);
      });
      const modeTotal = Object.values(modeAgg).reduce((a, b) => a + b, 0);
      document.getElementById("chart-mode-center").textContent = fmtNum(modeTotal);

      const modeColors = { "Trực tiếp": "#AE1C3F", "Trực tuyến": "#0284C7", "Kết hợp": "#7C3AED" };
      const modeLabels = ["Trực tiếp", "Trực tuyến", "Kết hợp"];
      if (CHART_MODE) CHART_MODE.destroy();
      CHART_MODE = new Chart(document.getElementById("chart-mode"), {
        type: "doughnut",
        data: {
          labels: modeLabels,
          datasets: [{
            data: modeLabels.map(l => modeAgg[l]),
            backgroundColor: modeLabels.map(l => modeColors[l]),
            borderWidth: 2,
            borderColor: "#FFFFFF"
          }]
        },
        options: {
          cutout: "68%",
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { display: false } }
        }
      });

      document.getElementById("chart-mode-legend").innerHTML = modeLabels.map(l => `
        <div class="flex items-center justify-between text-xs">
          <span class="inline-flex items-center gap-2 font-medium text-slate-700">
            <span class="w-2.5 h-2.5 rounded-full shrink-0" style="background:${modeColors[l]}"></span>${l}
          </span>
          <span class="font-semibold text-slate-800 tabular-nums">${fmtNum(modeAgg[l])} <span class="text-slate-600 font-normal">(${fmtPct(modeAgg[l], modeTotal)})</span></span>
        </div>
      `).join("");

      // Chart 3: Khối Performance % with 100% Reference Line
      const khoiAgg = {};
      filtered.forEach(r => {
        const k = (DB.unitMap[r.ma_dv] && DB.unitMap[r.ma_dv].khoi) || "Khác";
        if (!khoiAgg[k]) khoiAgg[k] = { kh: 0, tt: 0 };
        khoiAgg[k].kh += (r.kh_tt + r.kh_on);
        khoiAgg[k].tt += (r.tt_tt + r.tt_on);
      });
      const khoiEntries = Object.entries(khoiAgg)
        .map(([k, v]) => ({ k, kh: v.kh, tt: v.tt, rate: v.kh > 0 ? (v.tt / v.kh) * 100 : 0 }))
        .sort((a, b) => b.rate - a.rate);

      if (CHART_KHOI) CHART_KHOI.destroy();
      CHART_KHOI = new Chart(document.getElementById("chart-khoi"), {
        type: "bar",
        data: {
          labels: khoiEntries.map(x => x.k.length > 18 ? x.k.slice(0, 17) + "…" : x.k),
          datasets: [{
            label: "Tỷ lệ đạt (%)",
            data: khoiEntries.map(x => Number(x.rate.toFixed(1))),
            backgroundColor: khoiEntries.map(x => x.rate >= 100 ? "#10B981" : (x.rate >= 80 ? "#F59E0B" : "#AE1C3F")),
            borderRadius: 4
          }]
        },
        options: {
          indexAxis: "y",
          responsive: true,
          maintainAspectRatio: false,
          layout: { padding: { top: 14 } },
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  const item = khoiEntries[ctx.dataIndex];
                  return ` ${item.rate.toFixed(1)}% (${fmtNum(item.tt)} / ${fmtNum(item.kh)} HV)`;
                }
              }
            }
          },
          scales: {
            x: {
              suggestedMax: 115,
              grid: { color: "#F1F5F9" },
              ticks: { callback: v => v + "%", font: { size: 10 } }
            },
            y: { grid: { display: false }, ticks: { font: { size: 10, weight: "600" } } }
          }
        },
        plugins: [refLine100Plugin]
      });
    }

    function renderMgmtTable(filtered, kw) {
      const isUnitMode = GROUP_MODE === "unit";
      document.querySelectorAll(".col-unit-only").forEach(el => el.classList.toggle("hidden", !isUnitMode));

      const thDim = document.getElementById("th-dim-col");
      if (GROUP_MODE === "unit_prog") thDim.firstChild.textContent = "Chương trình đào tạo ";
      else if (GROUP_MODE === "unit_class") thDim.firstChild.textContent = "Lớp học (Mã lớp) ";
      else thDim.firstChild.textContent = "Số lượng lớp ";

      // Tính trước thống kê theo Chương trình cho mỗi Đơn vị (để dùng khi GROUP_MODE === 'unit')
      const unitProgAgg = {};
      filtered.forEach(r => {
        const upKey = `${r.ma_dv}__${r.ma_ct}`;
        if (!unitProgAgg[upKey]) unitProgAgg[upKey] = { ma_dv: r.ma_dv, kh: 0, tt: 0 };
        unitProgAgg[upKey].kh += (r.kh_tt + r.kh_on);
        unitProgAgg[upKey].tt += (r.tt_tt + r.tt_on);
      });
      const unitProgSummary = {};
      Object.values(unitProgAgg).forEach(up => {
        if (!unitProgSummary[up.ma_dv]) unitProgSummary[up.ma_dv] = { ct_kh: 0, ct_td: 0, ct_oop: 0 };
        if (up.kh > 0) {
          unitProgSummary[up.ma_dv].ct_kh += 1;
          if (up.tt > 0) unitProgSummary[up.ma_dv].ct_td += 1;
        } else if (up.tt > 0) {
          unitProgSummary[up.ma_dv].ct_oop += 1;
        }
      });

      const map = {};
      filtered.forEach(r => {
        const u = DB.unitMap[r.ma_dv] || { ten_dv: r.ma_dv, khoi: "" };
        const p = DB.progMap[r.ma_ct] || { ten_ct: r.ma_ct };
        let key = r.ma_dv;
        let dimLabel = "";
        let hinhThuc = r.hinh_thuc;
        if (GROUP_MODE === "unit_prog") {
          key = `${r.ma_dv}__${r.ma_ct}`;
          dimLabel = `${r.ma_ct} - ${p.ten_ct}`;
        } else if (GROUP_MODE === "unit_class") {
          key = `${r.ma_dv}__${r.ma_lop}`;
          dimLabel = r.ma_lop;
        }

        if (!map[key]) {
          map[key] = {
            ma_dv: r.ma_dv, ten_dv: u.ten_dv, khoi: u.khoi, dimLabel, hinhThuc,
            lopSet: new Set(), kh_tt: 0, kh_on: 0, tt_tt: 0, tt_on: 0, vang: 0
          };
        }
        const row = map[key];
        row.lopSet.add(r.ma_lop);
        row.kh_tt += r.kh_tt;
        row.kh_on += r.kh_on;
        row.tt_tt += r.tt_tt;
        row.tt_on += r.tt_on;
        row.vang += (r.vang_tt + r.vang_on);
      });

      let rows = Object.values(map).map(r => {
        if (GROUP_MODE === "unit") r.dimLabel = `${r.lopSet.size} lớp`;
        r.kh_all = r.kh_tt + r.kh_on;
        r.tt_all = r.tt_tt + r.tt_on;
        r.rate = r.kh_all > 0 ? (r.tt_all / r.kh_all) * 100 : 0;
        const ps = unitProgSummary[r.ma_dv] || { ct_kh: 0, ct_td: 0, ct_oop: 0 };
        r.ct_kh = ps.ct_kh;
        r.ct_td = ps.ct_td;
        r.ct_oop = ps.ct_oop;
        r.ct_rate = ps.ct_kh > 0 ? (ps.ct_td / ps.ct_kh) * 100 : 0;
        return r;
      });

      if (QUICK_FILTER === "rate100") rows = rows.filter(r => r.kh_all > 0 && r.rate >= 100);
      else if (QUICK_FILTER === "missing") rows = rows.filter(r => r.vang > 0);

      if (kw) {
        rows = rows.filter(r =>
          r.ma_dv.toLowerCase().includes(kw) ||
          r.ten_dv.toLowerCase().includes(kw) ||
          r.khoi.toLowerCase().includes(kw) ||
          r.dimLabel.toLowerCase().includes(kw)
        );
      }

      // Sort
      const sk = SORT_STATE.key;
      const sd = SORT_STATE.dir === "asc" ? 1 : -1;
      rows.sort((a, b) => {
        const va = a[sk], vb = b[sk];
        if (typeof va === "number" && typeof vb === "number") return (va - vb) * sd;
        return String(va || "").localeCompare(String(vb || ""), "vi") * sd;
      });

      ["ma_dv","ten_dv","khoi","dimLabel","kh_tt","kh_on","kh_all","tt_tt","tt_on","tt_all","vang","rate","ct_kh","ct_td","ct_rate"].forEach(k => {
        const el = document.getElementById("sort-" + k);
        if (el) {
          el.textContent = k === sk ? (sd === 1 ? "▲" : "▼") : "";
          const th = el.closest("th");
          if (th) th.setAttribute("aria-sort", k === sk ? (sd === 1 ? "ascending" : "descending") : "none");
        }
      });

      LAST_EXPORT_ROWS = rows;

      // Pagination
      const totalPages = Math.max(1, Math.ceil(rows.length / PAGE_STATE.size));
      if (PAGE_STATE.page > totalPages) PAGE_STATE.page = totalPages;
      if (PAGE_STATE.page < 1) PAGE_STATE.page = 1;
      const start = (PAGE_STATE.page - 1) * PAGE_STATE.size;
      const pageRows = rows.slice(start, start + PAGE_STATE.size);

      document.getElementById("tbody-mgmt").innerHTML = pageRows.length ? pageRows.map(r => {
        const barColor = r.rate >= 100 ? "#10B981" : (r.rate >= 80 ? "#F59E0B" : "#AE1C3F");
        const textColor = r.rate >= 100 ? "text-emerald-700" : (r.rate >= 80 ? "text-amber-700" : "text-[#AE1C3F]");
        const barWidth = Math.min(100, Math.max(0, r.rate));
        const khPctTt = r.kh_all > 0 ? (r.kh_tt / r.kh_all) * 100 : 0;
        const ttPctTt = r.tt_all > 0 ? (r.tt_tt / r.tt_all) * 100 : 0;
        const dimCell = GROUP_MODE === "unit_class"
          ? `<div class="flex items-center gap-1.5"><span class="font-mono font-semibold text-slate-800">${esc(r.dimLabel)}</span>${modeBadgeHTML(r.hinhThuc)}</div>`
          : `<span class="text-slate-700 block max-w-xs truncate" title="${esc(r.dimLabel)}">${esc(r.dimLabel)}</span>`;

        const ctBarColor = r.ct_rate >= 100 ? "#10B981" : (r.ct_rate >= 80 ? "#F59E0B" : "#AE1C3F");
        const ctTextColor = r.ct_rate >= 100 ? "text-emerald-700" : (r.ct_rate >= 80 ? "text-amber-700" : "text-[#AE1C3F]");
        const ctBarW = Math.min(100, Math.max(0, r.ct_rate));
        const oopTag = r.ct_oop > 0 ? ` <span class="ml-1 px-1.5 py-0.5 rounded bg-sky-50 text-sky-700 text-[10px] font-semibold">+${r.ct_oop} ngoài KH</span>` : "";
        const unitOnlyCells = isUnitMode ? `
          <td class="p-3 text-right font-semibold text-slate-700">${fmtNum(r.ct_kh)}</td>
          <td class="p-3 text-right font-semibold text-[#0F5132]">${fmtNum(r.ct_td)}${oopTag}</td>
          <td class="p-3">
            <div class="flex items-center justify-between gap-2 mb-1">
              <span class="font-bold ${ctTextColor}">${r.ct_kh > 0 ? r.ct_rate.toFixed(1) + "%" : "-"}</span>
            </div>
            <div class="w-full h-1.5 bg-slate-100 rounded-full overflow-hidden">
              <div class="h-full rounded-full" style="width:${ctBarW.toFixed(1)}%; background:${ctBarColor}"></div>
            </div>
          </td>
        ` : "";

        return `
          <tr class="hover:bg-slate-50/90 transition-colors">
            <td class="p-3 font-mono font-semibold text-slate-700">${esc(r.ma_dv)}</td>
            <td class="p-3 font-medium text-slate-800">${esc(r.ten_dv)}</td>
            <td class="p-3 text-slate-500">${esc(r.khoi)}</td>
            <td class="p-3">${dimCell}</td>
            <td class="p-3 text-right text-slate-600">${fmtNum(r.kh_tt)}</td>
            <td class="p-3 text-right text-slate-600">${fmtNum(r.kh_on)}</td>
            <td class="p-3 text-right bg-slate-50/70">
              <div class="font-bold text-slate-900">${fmtNum(r.kh_all)}</div>
              <div class="w-14 ml-auto h-1 bg-slate-200 rounded-full overflow-hidden flex mt-1">
                <div class="bg-[#AE1C3F]" style="width:${khPctTt.toFixed(0)}%"></div>
                <div class="bg-sky-500" style="width:${(100 - khPctTt).toFixed(0)}%"></div>
              </div>
            </td>
            <td class="p-3 text-right text-emerald-700">${fmtNum(r.tt_tt)}</td>
            <td class="p-3 text-right text-sky-700">${fmtNum(r.tt_on)}</td>
            <td class="p-3 text-right bg-emerald-50/40">
              <div class="font-bold text-[#0F5132]">${fmtNum(r.tt_all)}</div>
              <div class="w-14 ml-auto h-1 bg-slate-200 rounded-full overflow-hidden flex mt-1">
                <div class="bg-emerald-500" style="width:${ttPctTt.toFixed(0)}%"></div>
                <div class="bg-sky-400" style="width:${(100 - ttPctTt).toFixed(0)}%"></div>
              </div>
            </td>
            <td class="p-3 text-right font-semibold ${r.vang > 0 ? "text-[#B45309]" : "text-slate-600"}">${fmtNum(r.vang)}</td>
            <td class="p-3">
              <div class="flex items-center justify-between gap-2 mb-1">
                <span class="font-bold ${textColor}">${r.kh_all > 0 ? r.rate.toFixed(1) + "%" : "-"}</span>
              </div>
              <div class="w-full h-1.5 bg-slate-100 rounded-full overflow-hidden">
                <div class="h-full rounded-full" style="width:${barWidth.toFixed(1)}%; background:${barColor}"></div>
              </div>
            </td>
            ${unitOnlyCells}
          </tr>
        `;
      }).join("") : `<tr><td colspan="${isUnitMode ? 15 : 12}" class="p-8 text-center text-slate-400">Không có dữ liệu phù hợp với bộ lọc hiện tại.</td></tr>`;

      document.getElementById("mgmt-table-footer").textContent =
        `Hiển thị ${rows.length ? start + 1 : 0}-${Math.min(start + PAGE_STATE.size, rows.length)} trên tổng ${fmtNum(rows.length)} dòng (dùng nút Xuất báo cáo Excel để tải toàn bộ).`;
      document.getElementById("mgmt-page-info").textContent = `${PAGE_STATE.page} / ${totalPages}`;
      document.getElementById("btn-prev-page").disabled = PAGE_STATE.page <= 1;
      document.getElementById("btn-next-page").disabled = PAGE_STATE.page >= totalPages;
      refreshIcons();
    }

    // ==================== TẦNG 5: THAM DỰ ĐƠN VỊ THEO CHƯƠNG TRÌNH ====================
    function setProgStatusFilter(status) {
      PROG_STATUS_FILTER = status;
      PROG_PAGE.page = 1;
      const styles = {
        all: "px-3 py-1 rounded-full text-xs font-semibold border transition",
        full: "px-3 py-1 rounded-full text-xs font-semibold border border-emerald-200 bg-emerald-50 text-emerald-800 hover:bg-emerald-100 transition",
        partial: "px-3 py-1 rounded-full text-xs font-semibold border border-amber-200 bg-amber-50 text-amber-800 hover:bg-amber-100 transition",
        not_attended: "px-3 py-1 rounded-full text-xs font-semibold border border-rose-200 bg-rose-50 text-[#AE1C3F] hover:bg-rose-100 transition",
        out_of_plan: "px-3 py-1 rounded-full text-xs font-semibold border border-sky-200 bg-sky-50 text-sky-800 hover:bg-sky-100 transition"
      };
      ["all", "full", "partial", "not_attended", "out_of_plan"].forEach(k => {
        const el = document.getElementById("ps-pill-" + k);
        if (el) el.className = k === status ? `${styles[k]} pill-active` : styles[k];
      });
      renderUnitProgramSection(getFilteredMgmtRecords());
    }

    function setProgViewMode(mode) {
      PROG_VIEW_MODE = mode;
      PROG_PAGE.page = 1;
      const lBtn = document.getElementById("prog-view-list-btn");
      const mBtn = document.getElementById("prog-view-matrix-btn");
      if (mode === "list") {
        lBtn.className = "inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition";
        mBtn.className = "inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition";
      } else {
        mBtn.className = "inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition";
        lBtn.className = "inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition";
      }
      renderUnitProgramSection(getFilteredMgmtRecords());
    }

    function sortProgBy(key) {
      if (PROG_SORT.key === key) {
        PROG_SORT.dir = PROG_SORT.dir === "asc" ? "desc" : "asc";
      } else {
        PROG_SORT.key = key;
        PROG_SORT.dir = (key === "ma_dv" || key === "ten_dv" || key === "khoi" || key === "ma_ct" || key === "status") ? "asc" : "desc";
      }
      PROG_PAGE.page = 1;
      renderUnitProgramSection(getFilteredMgmtRecords());
    }

    function goProgPage(delta) {
      PROG_PAGE.page += delta;
      renderUnitProgramSection(getFilteredMgmtRecords());
    }

    function progStatusBadge(status) {
      if (status === "full") {
        return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-50 text-emerald-700 border border-emerald-200"><i data-lucide="check-circle-2" class="w-3 h-3"></i>Đạt ≥ 100%</span>`;
      }
      if (status === "partial") {
        return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 text-amber-800 border border-amber-200"><i data-lucide="clock" class="w-3 h-3"></i>Tham dự thiếu</span>`;
      }
      if (status === "not_attended") {
        return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-rose-50 text-[#AE1C3F] border border-rose-200"><i data-lucide="x-circle" class="w-3 h-3"></i>Chưa tham dự</span>`;
      }
      return `<span class="inline-flex items-center gap-1 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-sky-50 text-sky-700 border border-sky-200"><i data-lucide="plus-circle" class="w-3 h-3"></i>Ngoài KH</span>`;
    }

    function renderUnitProgramSection(filtered) {
      if (!DB) return;
      const kw = (document.getElementById("search-prog-status").value || "").trim().toLowerCase();

      // Gom theo (ma_dv, ma_ct)
      const pairMap = {};
      const progTotals = {};
      filtered.forEach(r => {
        const u = DB.unitMap[r.ma_dv] || { ten_dv: r.ma_dv, khoi: "" };
        const p = DB.progMap[r.ma_ct] || { ten_ct: r.ma_ct };
        const key = `${r.ma_dv}__${r.ma_ct}`;
        const kh = r.kh_tt + r.kh_on;
        const tt = r.tt_tt + r.tt_on;
        if (!pairMap[key]) {
          pairMap[key] = {
            ma_dv: r.ma_dv, ten_dv: u.ten_dv, khoi: u.khoi,
            ma_ct: r.ma_ct, ten_ct: p.ten_ct,
            lopKhSet: new Set(), lopTdSet: new Set(),
            kh: 0, tt: 0
          };
        }
        const entry = pairMap[key];
        if (kh > 0) entry.lopKhSet.add(r.ma_lop);
        if (tt > 0) entry.lopTdSet.add(r.ma_lop);
        entry.kh += kh;
        entry.tt += tt;

        if (!progTotals[r.ma_ct]) progTotals[r.ma_ct] = 0;
        progTotals[r.ma_ct] += (kh + tt);
      });

      const allPairs = Object.values(pairMap).map(x => {
        let status = "not_attended";
        let statusLabel = "Chưa tham dự";
        if (x.kh === 0 && x.tt > 0) {
          status = "out_of_plan";
          statusLabel = "Ngoài KH";
        } else if (x.kh > 0 && x.tt >= x.kh) {
          status = "full";
          statusLabel = "Đạt ≥ 100%";
        } else if (x.kh > 0 && x.tt > 0) {
          status = "partial";
          statusLabel = "Tham dự thiếu";
        }
        return {
          ma_dv: x.ma_dv,
          ten_dv: x.ten_dv,
          khoi: x.khoi,
          ma_ct: x.ma_ct,
          ten_ct: x.ten_ct,
          lop_kh: x.lopKhSet.size,
          lop_td: x.lopTdSet.size,
          kh: x.kh,
          tt: x.tt,
          rate: x.kh > 0 ? (x.tt / x.kh) * 100 : (x.tt > 0 ? 100 : 0),
          status,
          statusLabel
        };
      });

      // Mini-KPIs (tính trên allPairs trước khi lọc pill/search)
      const inPlan = allPairs.filter(x => x.kh > 0);
      const attendedInPlan = inPlan.filter(x => x.tt > 0);
      const notAttended = inPlan.filter(x => x.tt <= 0);
      const outOfPlan = allPairs.filter(x => x.kh <= 0 && x.tt > 0);

      document.getElementById("ps-kpi-kh").textContent = fmtNum(inPlan.length);
      document.getElementById("ps-kpi-td").textContent = fmtNum(attendedInPlan.length);
      document.getElementById("ps-kpi-td-pct").textContent = fmtPct(attendedInPlan.length, inPlan.length);
      document.getElementById("ps-kpi-miss").textContent = fmtNum(notAttended.length);
      document.getElementById("ps-kpi-miss-pct").textContent = fmtPct(notAttended.length, inPlan.length);
      document.getElementById("ps-kpi-oop").textContent = fmtNum(outOfPlan.length);

      let rows = allPairs;
      if (PROG_STATUS_FILTER === "attended") rows = rows.filter(x => x.kh > 0 && x.tt > 0);
      else if (PROG_STATUS_FILTER !== "all") rows = rows.filter(x => x.status === PROG_STATUS_FILTER);

      if (kw) {
        rows = rows.filter(x =>
          x.ma_dv.toLowerCase().includes(kw) ||
          x.ten_dv.toLowerCase().includes(kw) ||
          x.ma_ct.toLowerCase().includes(kw) ||
          x.ten_ct.toLowerCase().includes(kw)
        );
      }

      LAST_PROG_EXPORT_ROWS = rows;

      const listWrap = document.getElementById("prog-list-wrap");
      const matWrap = document.getElementById("prog-matrix-wrap");
      listWrap.classList.toggle("hidden", PROG_VIEW_MODE !== "list");
      matWrap.classList.toggle("hidden", PROG_VIEW_MODE !== "matrix");

      if (PROG_VIEW_MODE === "list") {
        const sk = PROG_SORT.key;
        const sd = PROG_SORT.dir === "asc" ? 1 : -1;
        rows.sort((a, b) => {
          const va = a[sk], vb = b[sk];
          if (typeof va === "number" && typeof vb === "number") return (va - vb) * sd;
          return String(va || "").localeCompare(String(vb || ""), "vi") * sd;
        });
        ["ma_dv","ten_dv","khoi","ma_ct","lop_td","kh","tt","rate","status"].forEach(k => {
          const el = document.getElementById("psort-" + k);
          if (el) {
            el.textContent = k === sk ? (sd === 1 ? "▲" : "▼") : "";
            const th = el.closest("th");
            if (th) th.setAttribute("aria-sort", k === sk ? (sd === 1 ? "ascending" : "descending") : "none");
          }
        });

        const totalPages = Math.max(1, Math.ceil(rows.length / PROG_PAGE.size));
        if (PROG_PAGE.page > totalPages) PROG_PAGE.page = totalPages;
        if (PROG_PAGE.page < 1) PROG_PAGE.page = 1;
        const start = (PROG_PAGE.page - 1) * PROG_PAGE.size;
        const pageRows = rows.slice(start, start + PROG_PAGE.size);

        document.getElementById("tbody-prog-status").innerHTML = pageRows.length ? pageRows.map(r => `
          <tr class="hover:bg-slate-50/90 transition-colors">
            <td class="p-3 font-mono font-semibold text-slate-700">${esc(r.ma_dv)}</td>
            <td class="p-3 font-medium text-slate-800">${esc(r.ten_dv)}</td>
            <td class="p-3 text-slate-500">${esc(r.khoi)}</td>
            <td class="p-3"><span class="font-bold text-[#AE1C3F]">${esc(r.ma_ct)}</span> <span class="text-slate-500">- ${esc(r.ten_ct)}</span></td>
            <td class="p-3 text-center font-semibold text-slate-700">${r.lop_td} / ${r.lop_kh}</td>
            <td class="p-3 text-right font-semibold text-slate-800">${fmtNum(r.kh)}</td>
            <td class="p-3 text-right font-bold ${r.tt > 0 ? "text-[#0F5132]" : "text-slate-400"}">${fmtNum(r.tt)}</td>
            <td class="p-3 text-right font-bold">${r.kh > 0 ? r.rate.toFixed(1) + "%" : "Ngoài KH"}</td>
            <td class="p-3 whitespace-nowrap">${progStatusBadge(r.status)}</td>
          </tr>
        `).join("") : `<tr><td colspan="9" class="p-8 text-center text-slate-400">Không có cặp Đơn vị × Chương trình nào phù hợp.</td></tr>`;

        document.getElementById("prog-table-footer").textContent =
          `Hiển thị ${rows.length ? start + 1 : 0}-${Math.min(start + PROG_PAGE.size, rows.length)} trên tổng ${fmtNum(rows.length)} cặp Đơn vị × Chương trình.`;
        document.getElementById("prog-page-info").textContent = `${PROG_PAGE.page} / ${totalPages}`;
        document.getElementById("btn-prog-prev").disabled = PROG_PAGE.page <= 1;
        document.getElementById("btn-prog-next").disabled = PROG_PAGE.page >= totalPages;
      } else {
        // Matrix View: Rows = Units, Columns = Active Programs sorted by volume
        const ctList = Object.entries(progTotals).sort((a, b) => b[1] - a[1]).map(x => x[0]);
        const unitCells = {};
        const unitMeta = {};
        rows.forEach(r => {
          if (!unitCells[r.ma_dv]) {
            unitCells[r.ma_dv] = {};
            unitMeta[r.ma_dv] = { ma_dv: r.ma_dv, ten_dv: r.ten_dv, khoi: r.khoi, kh: 0, tt: 0, ct_kh: 0, ct_td: 0 };
          }
          unitCells[r.ma_dv][r.ma_ct] = r;
          unitMeta[r.ma_dv].kh += r.kh;
          unitMeta[r.ma_dv].tt += r.tt;
          if (r.kh > 0) {
            unitMeta[r.ma_dv].ct_kh += 1;
            if (r.tt > 0) unitMeta[r.ma_dv].ct_td += 1;
          }
        });
        const unitList = Object.values(unitMeta).sort((a, b) => b.kh - a.kh || a.ma_dv.localeCompare(b.ma_dv));
        const totalPages = Math.max(1, Math.ceil(unitList.length / PROG_PAGE.size));
        if (PROG_PAGE.page > totalPages) PROG_PAGE.page = totalPages;
        if (PROG_PAGE.page < 1) PROG_PAGE.page = 1;
        const start = (PROG_PAGE.page - 1) * PROG_PAGE.size;
        const pageUnits = unitList.slice(start, start + PROG_PAGE.size);

        document.getElementById("thead-prog-matrix").innerHTML = `
          <tr>
            <th class="p-2.5 sticky left-0 z-30 bg-slate-100 min-w-[220px] border-r border-slate-200">Đơn vị (${unitList.length})</th>
            <th class="p-2.5 text-center bg-slate-100 min-w-[80px] border-r border-slate-200">Tỷ lệ CT</th>
            ${ctList.map(c => `<th class="p-2 text-center font-bold min-w-[82px] whitespace-nowrap" title="${esc((DB.progMap[c] && DB.progMap[c].ten_ct) || c)}">${esc(c)}</th>`).join("")}
          </tr>
        `;

        document.getElementById("tbody-prog-matrix").innerHTML = pageUnits.length ? pageUnits.map(u => {
          const ctPct = u.ct_kh > 0 ? ((u.ct_td / u.ct_kh) * 100).toFixed(0) + "%" : "-";
          const cells = ctList.map(c => {
            const cell = unitCells[u.ma_dv][c];
            if (!cell) return `<td class="p-2 text-center text-slate-300">-</td>`;
            const tip = `${u.ma_dv} • ${c}: TT ${cell.tt} / KH ${cell.kh} HV (${cell.lop_td}/${cell.lop_kh} lớp)`;
            if (cell.status === "full") {
              return `<td class="p-1.5 text-center" title="${esc(tip)}"><span class="inline-block px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 font-bold">✓ ${cell.tt}/${cell.kh}</span></td>`;
            }
            if (cell.status === "partial") {
              return `<td class="p-1.5 text-center" title="${esc(tip)}"><span class="inline-block px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 font-bold">◐ ${cell.tt}/${cell.kh}</span></td>`;
            }
            if (cell.status === "not_attended") {
              return `<td class="p-1.5 text-center" title="${esc(tip)}"><span class="inline-block px-1.5 py-0.5 rounded bg-rose-100 text-[#AE1C3F] font-bold">✕ 0/${cell.kh}</span></td>`;
            }
            return `<td class="p-1.5 text-center" title="${esc(tip)}"><span class="inline-block px-1.5 py-0.5 rounded bg-sky-100 text-sky-800 font-bold">+${cell.tt}</span></td>`;
          }).join("");

          return `
            <tr class="hover:bg-slate-50">
              <td class="p-2.5 sticky left-0 z-10 bg-white border-r border-slate-200 font-medium text-slate-800">
                <span class="font-mono font-bold text-slate-700">${esc(u.ma_dv)}</span> - ${esc(u.ten_dv)}
              </td>
              <td class="p-2.5 text-center font-bold border-r border-slate-200 text-[#0F5132]">${u.ct_td}/${u.ct_kh} <span class="text-[10px] text-slate-400">(${ctPct})</span></td>
              ${cells}
            </tr>
          `;
        }).join("") : `<tr><td colspan="3" class="p-8 text-center text-slate-400">Không có dữ liệu ma trận phù hợp.</td></tr>`;

        document.getElementById("prog-table-footer").textContent =
          `Ma trận: hiển thị ${unitList.length ? start + 1 : 0}-${Math.min(start + PROG_PAGE.size, unitList.length)} / ${unitList.length} đơn vị × ${ctList.length} chương trình.`;
        document.getElementById("prog-page-info").textContent = `${PROG_PAGE.page} / ${totalPages}`;
        document.getElementById("btn-prog-prev").disabled = PROG_PAGE.page <= 1;
        document.getElementById("btn-prog-next").disabled = PROG_PAGE.page >= totalPages;
      }

      refreshIcons();
    }

    function exportProgStatusExcel() {
      if (!LAST_PROG_EXPORT_ROWS.length) return;
      const exportData = LAST_PROG_EXPORT_ROWS.map(r => ({
        "Mã Đơn Vị": r.ma_dv,
        "Tên Đơn Vị": r.ten_dv,
        "Khối / Khu Vực": r.khoi,
        "Mã Chương Trình": r.ma_ct,
        "Tên Chương Trình": r.ten_ct,
        "Số Lớp KH": r.lop_kh,
        "Số Lớp Đã Tham Dự": r.lop_td,
        "KH (Học viên)": r.kh,
        "TT (Học viên)": r.tt,
        "Tỷ Lệ HV (%)": r.kh > 0 ? Number(r.rate.toFixed(2)) : "",
        "Trạng Thái Tham Dự CT": r.statusLabel
      }));
      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "DonVi_Theo_ChuongTrinh");
      XLSX.writeFile(wb, "ThamDu_DonVi_Theo_ChuongTrinh_2026.xlsx");
    }

    // ==================== TẦNG 3.5: TIME SCHEDULE TOÀN HỆ THỐNG (TAB 1) ====================
    function parseUTCDate(ymd) {
      const [y, m, d] = ymd.split("-").map(Number);
      return Date.UTC(y, m - 1, d);
    }

    function diffDaysUTC(startYmd, endYmd) {
      return Math.round((parseUTCDate(endYmd) - parseUTCDate(startYmd)) / 86400000);
    }

    function addDaysUTCYMD(ymd, delta) {
      const dt = new Date(parseUTCDate(ymd) + delta * 86400000);
      return `${dt.getUTCFullYear()}-${String(dt.getUTCMonth() + 1).padStart(2, "0")}-${String(dt.getUTCDate()).padStart(2, "0")}`;
    }

    function listMonthsBetween(startYmd, endYmd) {
      const [sy, sm] = startYmd.slice(0, 7).split("-").map(Number);
      const [ey, em] = endYmd.slice(0, 7).split("-").map(Number);
      const out = [];
      let y = sy, m = sm;
      while (y < ey || (y === ey && m <= em)) {
        out.push(`${y}-${String(m).padStart(2, "0")}`);
        m += 1;
        if (m > 12) { m = 1; y += 1; }
      }
      return out;
    }

    function setMgmtSchedMode(mode) {
      MGMT_SCHED_MODE = mode;
      const ids = {
        all: "m-sched-btn-all",
        gantt: "m-sched-btn-gantt",
        calendar: "m-sched-btn-calendar",
        load: "m-sched-btn-load"
      };
      Object.entries(ids).forEach(([k, id]) => {
        const el = document.getElementById(id);
        if (!el) return;
        el.className = k === mode
          ? "inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition whitespace-nowrap"
          : "inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap";
      });
      renderMgmtScheduleSection();
    }

    function selectMgmtSchedDate(ymd) {
      MGMT_SCHED_DATE = (MGMT_SCHED_DATE === ymd) ? "" : ymd;
      renderMgmtScheduleSection();
    }

    function clearMgmtSchedDate() {
      MGMT_SCHED_DATE = "";
      renderMgmtScheduleSection();
    }

    function selectMgmtCalMonth(ym) {
      MGMT_CAL_MONTH = ym;
      renderMgmtScheduleSection();
    }

    function selectMgmtGanttClass(maLop) {
      MGMT_SELECTED_CLASS = (MGMT_SELECTED_CLASS === maLop) ? "" : maLop;
      renderMgmtScheduleSection();
    }

    function focusMgmtClass(maLop) {
      const lopSel = document.getElementById("f-lop");
      if (!lopSel) return;
      lopSel.value = maLop;
      PAGE_STATE.page = 1;
      PROG_PAGE.page = 1;
      MGMT_SCHED_DATE = "";
      renderMgmtView();
    }

    function buildMgmtClassEvents(filtered) {
      const map = {};
      filtered.forEach(r => {
        if (!map[r.ma_lop]) {
          const cls = DB.classMap[r.ma_lop] || {};
          const prog = DB.progMap[r.ma_ct] || {};
          const nbd = isValidYMD(cls.ngay_bat_dau) ? cls.ngay_bat_dau : "";
          const nkt = nbd ? (isValidYMD(cls.ngay_ket_thuc) && cls.ngay_ket_thuc >= nbd ? cls.ngay_ket_thuc : nbd) : "";
          map[r.ma_lop] = {
            ma_lop: r.ma_lop,
            ma_ct: r.ma_ct,
            ten_ct: prog.ten_ct || r.ma_ct,
            hinh_thuc: cls.hinh_thuc || r.hinh_thuc,
            dia_diem: cls.dia_diem || "Chưa cập nhật",
            doi_tuong: cls.doi_tuong || prog.mo_ta || "-",
            ngay_bd: nbd,
            ngay_kt: nkt,
            kh_tt: 0, kh_on: 0, tt_tt: 0, tt_on: 0,
            units: new Set(),
            attendedUnits: new Set()
          };
        }
        const ev = map[r.ma_lop];
        ev.kh_tt += r.kh_tt;
        ev.kh_on += r.kh_on;
        ev.tt_tt += r.tt_tt;
        ev.tt_on += r.tt_on;
        ev.units.add(r.ma_dv);
        if (r.tt_tt + r.tt_on > 0) ev.attendedUnits.add(r.ma_dv);
      });

      let events = Object.values(map).map(ev => {
        const kh_all = ev.kh_tt + ev.kh_on;
        const tt_all = ev.tt_tt + ev.tt_on;
        const rate = kh_all > 0 ? (tt_all / kh_all) * 100 : 0;
        return {
          ...ev,
          kh_all,
          tt_all,
          rate,
          unitCount: ev.units.size,
          attendedUnitCount: ev.attendedUnits.size
        };
      });

      if (QUICK_FILTER === "rate100") {
        events = events.filter(e => e.kh_all > 0 && e.rate >= 100);
      } else if (QUICK_FILTER === "missing") {
        events = events.filter(e => e.kh_all > 0 && e.tt_all < e.kh_all);
      }

      events.sort((a, b) => {
        const aHas = isValidYMD(a.ngay_bd) ? 0 : 1;
        const bHas = isValidYMD(b.ngay_bd) ? 0 : 1;
        if (aHas !== bHas) return aHas - bHas;
        return a.ngay_bd.localeCompare(b.ngay_bd) || a.ngay_kt.localeCompare(b.ngay_kt) || a.ma_lop.localeCompare(b.ma_lop);
      });
      return events;
    }

    function renderMgmtScheduleSection(filteredArg, timeBoundsArg) {
      if (!DB) return;
      const filtered = filteredArg || LAST_MGMT_FILTERED || getFilteredMgmtRecords();
      const timeBounds = timeBoundsArg || LAST_MGMT_TIME_BOUNDS || getActiveMgmtTimeBounds();

      const allEvents = buildMgmtClassEvents(filtered);
      const scheduledEvents = allEvents.filter(e => isValidYMD(e.ngay_bd));
      const unschedCount = allEvents.length - scheduledEvents.length;

      const subEl = document.getElementById("m-sched-subtitle");
      const unschedBadge = document.getElementById("m-sched-unsched-badge");
      if (unschedCount > 0) {
        unschedBadge.textContent = `${unschedCount} lớp chưa chốt ngày`;
        unschedBadge.classList.remove("hidden");
      } else {
        unschedBadge.classList.add("hidden");
      }

      const ganttCard = document.getElementById("m-vis-gantt-card");
      const bottomGrid = document.getElementById("m-vis-bottom-grid");
      const calCard = document.getElementById("m-vis-cal-card");
      const loadCard = document.getElementById("m-vis-load-card");

      ganttCard.classList.toggle("hidden", MGMT_SCHED_MODE !== "all" && MGMT_SCHED_MODE !== "gantt");
      bottomGrid.classList.toggle("hidden", MGMT_SCHED_MODE === "gantt");
      calCard.classList.toggle("hidden", MGMT_SCHED_MODE !== "all" && MGMT_SCHED_MODE !== "calendar");
      loadCard.classList.toggle("hidden", MGMT_SCHED_MODE !== "all" && MGMT_SCHED_MODE !== "load");
      calCard.className = `${MGMT_SCHED_MODE === "calendar" ? "lg:col-span-12" : "lg:col-span-7"} rounded-2xl border border-slate-200 bg-white p-4 space-y-3 flex flex-col${calCard.classList.contains("hidden") ? " hidden" : ""}`;
      loadCard.className = `${MGMT_SCHED_MODE === "load" ? "lg:col-span-12" : "lg:col-span-5"} rounded-2xl border border-slate-200 bg-white p-4 space-y-3 flex flex-col${loadCard.classList.contains("hidden") ? " hidden" : ""}`;

      // Xác định khoảng thời gian trục Timeline
      let spanStartYmd = timeBounds.startYmd;
      let spanEndYmd = timeBounds.endYmd;
      if (!spanStartYmd || !spanEndYmd) {
        if (scheduledEvents.length > 0) {
          const minBd = scheduledEvents.reduce((m, e) => (e.ngay_bd < m ? e.ngay_bd : m), scheduledEvents[0].ngay_bd);
          const maxKt = scheduledEvents.reduce((m, e) => (e.ngay_kt > m ? e.ngay_kt : m), scheduledEvents[0].ngay_kt);
          if (!spanStartYmd) spanStartYmd = timeBounds.mode === "all" ? `${minBd.slice(0, 4)}-01-01` : minBd;
          if (!spanEndYmd) spanEndYmd = timeBounds.mode === "all" ? `${maxKt.slice(0, 4)}-12-31` : maxKt;
        } else {
          const yr = timeBounds.year || "2026";
          if (!spanStartYmd) spanStartYmd = `${yr}-01-01`;
          if (!spanEndYmd) spanEndYmd = `${yr}-12-31`;
        }
      }
      if (spanEndYmd < spanStartYmd) spanEndYmd = spanStartYmd;
      const spanDays = Math.max(1, diffDaysUTC(spanStartYmd, spanEndYmd) + 1);
      const isDailyTrack = spanDays <= 45;

      const totalUnitsInScope = new Set(filtered.map(r => r.ma_dv)).size;
      subEl.textContent = `${timeBounds.label} • ${fmtNum(scheduledEvents.length)} lớp có lịch tổ chức • ${fmtNum(totalUnitsInScope)} đơn vị tham dự`;

      // Lọc thêm theo ngày đang chọn trên Lịch / Biểu đồ
      const dateBanner = document.getElementById("m-date-filter-banner");
      let ganttPool = scheduledEvents;
      if (MGMT_SCHED_DATE) {
        ganttPool = scheduledEvents.filter(e => e.ngay_bd <= MGMT_SCHED_DATE && e.ngay_kt >= MGMT_SCHED_DATE);
        const dayKh = ganttPool.reduce((s, e) => s + e.kh_all, 0);
        const dayTt = ganttPool.reduce((s, e) => s + e.tt_all, 0);
        document.getElementById("m-date-filter-text").textContent =
          `Đang lọc lịch ngày ${fmtDM(MGMT_SCHED_DATE)} - Có ${ganttPool.length} lớp đang diễn ra (TT: ${fmtNum(dayTt)} / KH: ${fmtNum(dayKh)} HV)`;
        dateBanner.classList.remove("hidden");
        dateBanner.classList.add("flex");
      } else {
        dateBanner.classList.add("hidden");
        dateBanner.classList.remove("flex");
      }

      // Lọc thêm theo ô tìm kiếm trên Gantt
      const schedKw = ((document.getElementById("m-sched-search") && document.getElementById("m-sched-search").value) || "").trim().toLowerCase();
      if (schedKw) {
        ganttPool = ganttPool.filter(e =>
          e.ma_lop.toLowerCase().includes(schedKw) ||
          e.ten_ct.toLowerCase().includes(schedKw) ||
          e.dia_diem.toLowerCase().includes(schedKw)
        );
      }

      // ---------- 1. GANTT TIMELINE TOÀN HỆ THỐNG ----------
      const ganttEl = document.getElementById("m-gantt-container");
      const ganttSub = document.getElementById("m-gantt-sub");
      ganttSub.textContent = `${fmtNum(ganttPool.length)}/${fmtNum(scheduledEvents.length)} lớp có lịch (${isDailyTrack ? `${spanDays} ngày` : `trục ${listMonthsBetween(spanStartYmd, spanEndYmd).length} tháng`}) • Bấm vào lớp để xem chi tiết`;

      if (ganttPool.length === 0) {
        if (scheduledEvents.length === 0 && allEvents.length > 0) {
          ganttEl.innerHTML = `
            <div class="p-4 space-y-2">
              <div class="rounded-xl border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-900 font-medium">
                Có ${allEvents.length} lớp chưa chốt ngày bắt đầu/kết thúc nên chưa vẽ thanh thời gian:
              </div>
              <div class="grid grid-cols-1 md:grid-cols-2 gap-2.5">
                ${allEvents.map(ev => `
                  <div class="rounded-xl border border-slate-200 bg-white p-3 text-xs space-y-1">
                    <div class="flex items-center justify-between gap-2">
                      <span class="font-mono font-bold text-[#AE1C3F]">${esc(ev.ma_lop)}</span>
                      ${modeBadgeHTML(ev.hinh_thuc)}
                    </div>
                    <div class="font-semibold text-slate-800">${esc(ev.ten_ct)}</div>
                    <div class="text-slate-600">${esc(ev.dia_diem)} • TT: <strong>${fmtNum(ev.tt_all)}</strong> / KH: <strong>${fmtNum(ev.kh_all)} HV</strong> • ${ev.unitCount} ĐV</div>
                  </div>
                `).join("")}
              </div>
            </div>
          `;
        } else {
          ganttEl.innerHTML = `<div class="p-8 text-center text-xs text-slate-500">Không có lớp học nào có lịch tổ chức phù hợp trong khoảng thời gian đã chọn.</div>`;
        }
      } else {
        let trackHeadersHtml = "";
        let trackMinWidth = isDailyTrack ? "min-w-[820px]" : "min-w-[780px]";
        if (isDailyTrack) {
          const sameMonth = spanStartYmd.slice(0, 7) === spanEndYmd.slice(0, 7);
          trackHeadersHtml = Array.from({ length: spanDays }, (_, i) => {
            const ymd = addDaysUTCYMD(spanStartYmd, i);
            const dt = new Date(parseUTCDate(ymd));
            const dow = dt.getUTCDay();
            const isWknd = dow === 0 || dow === 6;
            const lbl = sameMonth ? ymd.slice(8, 10) : (i === 0 || ymd.slice(8, 10) === "01" ? fmtDM(ymd) : ymd.slice(8, 10));
            return `<div class="flex-1 text-center py-1 text-[10px] font-bold border-l border-slate-100 ${isWknd ? "bg-rose-50/70 text-rose-800" : "text-slate-600"}">${lbl}</div>`;
          }).join("");
        } else {
          const months = listMonthsBetween(spanStartYmd, spanEndYmd);
          trackHeadersHtml = months.map(ym => {
            const [yy, mm] = ym.split("-").map(Number);
            const mFirst = `${ym}-01`;
            const mLast = `${ym}-${String(new Date(yy, mm, 0).getDate()).padStart(2, "0")}`;
            const effS = mFirst < spanStartYmd ? spanStartYmd : mFirst;
            const effE = mLast > spanEndYmd ? spanEndYmd : mLast;
            const mDays = Math.max(1, diffDaysUTC(effS, effE) + 1);
            return `<div style="flex:${mDays} 0 0%" class="text-center py-1.5 text-[11px] font-bold border-l border-slate-200 text-slate-700 bg-slate-50/80">T${String(mm).padStart(2, "0")}</div>`;
          }).join("");
        }

        const ganttRowsHtml = ganttPool.map(ev => {
          const startOff = Math.max(0, Math.min(spanDays - 1, diffDaysUTC(spanStartYmd, ev.ngay_bd)));
          const endOff = Math.max(startOff, Math.min(spanDays - 1, diffDaysUTC(spanStartYmd, ev.ngay_kt)));
          const leftPct = (startOff / spanDays) * 100;
          const widthPct = ((endOff - startOff + 1) / spanDays) * 100;
          const barBg = ev.hinh_thuc === "Trực tuyến" ? "#0F5132" : (ev.hinh_thuc === "Kết hợp" ? "#4F46E5" : "#AE1C3F");
          const modeShortCls = ev.hinh_thuc === "Trực tuyến"
            ? "bg-emerald-50 text-[#0F5132] border-emerald-200"
            : (ev.hinh_thuc === "Kết hợp" ? "bg-indigo-50 text-indigo-700 border-indigo-200" : "bg-rose-50 text-[#AE1C3F] border-rose-200");
          const rateClr = ev.kh_all > 0
            ? (ev.rate >= 100 ? "text-emerald-700 bg-emerald-50 border-emerald-200" : (ev.rate >= 80 ? "text-amber-800 bg-amber-50 border-amber-200" : "text-[#AE1C3F] bg-rose-50 border-rose-200"))
            : "text-slate-600 bg-slate-100 border-slate-200";
          const rateTxt = ev.kh_all > 0 ? `${ev.rate.toFixed(0)}%` : "-";
          const shortLoc = ev.dia_diem.split(" (")[0].split(" | ")[0];
          const dateRangeLabel = fmtStudyTimeRange(ev.ngay_bd, ev.ngay_kt);
          const isSel = MGMT_SELECTED_CLASS === ev.ma_lop;
          const isSingleDay = ev.ngay_bd === ev.ngay_kt;
          const barText = isDailyTrack
            ? (isSingleDay ? fmtDM(ev.ngay_bd) : ((endOff - startOff + 1) >= 3 ? `${dateRangeLabel} (${ev.tt_all}/${ev.kh_all})` : dateRangeLabel))
            : dateRangeLabel;
          const minW = isDailyTrack ? (isSingleDay ? "36px" : "24px") : "10px";
          const posStyle = (isDailyTrack && isSingleDay && endOff === spanDays - 1) ? "right:0;" : `left:${leftPct.toFixed(2)}%;`;
          const barTitle = `${ev.ma_lop} • ${ev.ten_ct} | ${ev.hinh_thuc} | ${dateRangeLabel} | ${ev.dia_diem} | TT: ${fmtNum(ev.tt_all)} / KH: ${fmtNum(ev.kh_all)} HV (${rateTxt}) | ${ev.unitCount} đơn vị`;

          return `
            <div role="button" tabindex="0" onclick="selectMgmtGanttClass('${esc(ev.ma_lop)}')" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();selectMgmtGanttClass('${esc(ev.ma_lop)}');}" class="group flex items-center border-b border-slate-100 ${isSel ? "bg-rose-50/70" : "hover:bg-slate-50/90"} cursor-pointer transition-colors py-1.5" title="${esc(barTitle)}">
              <div class="w-64 sm:w-80 shrink-0 sticky left-0 z-10 ${isSel ? "bg-rose-50" : "bg-white group-hover:bg-slate-50"} transition-colors pr-3 min-w-0 border-r border-slate-100">
                <div class="flex items-center justify-between gap-1.5 min-w-0 text-[11px] leading-tight">
                  <div class="flex items-center gap-1.5 min-w-0">
                    <span class="font-mono font-bold text-slate-800 truncate">${esc(ev.ma_lop)}</span>
                    <span class="px-1.5 py-0.2 rounded border text-[9.5px] font-semibold shrink-0 ${modeShortCls}">${esc(ev.hinh_thuc)}</span>
                  </div>
                  <span class="px-1.5 py-0.2 rounded border text-[10px] font-bold shrink-0 whitespace-nowrap tabular-nums ${rateClr}">${fmtNum(ev.tt_all)}/${fmtNum(ev.kh_all)} HV (${rateTxt})</span>
                </div>
                <div class="flex items-center gap-1 text-[10.5px] text-slate-500 leading-tight mt-0.5 min-w-0">
                  <span class="font-mono font-semibold text-slate-700 shrink-0">${esc(dateRangeLabel)}</span>
                  <span class="shrink-0">•</span>
                  <span class="truncate min-w-0">${esc(shortLoc || "-")}</span>
                  <span class="shrink-0">•</span>
                  <span class="font-semibold text-slate-700 shrink-0 whitespace-nowrap">${ev.unitCount} ĐV</span>
                </div>
              </div>
              <div class="flex-1 relative h-6 bg-slate-50/70 rounded border border-slate-200/70 overflow-hidden ml-1.5">
                <div class="absolute inset-y-0 rounded-md flex items-center ${isDailyTrack && isSingleDay ? "justify-center px-1" : "px-1.5"} text-[10px] font-bold text-white shadow-sm whitespace-nowrap overflow-hidden tabular-nums" style="${posStyle} width:${widthPct.toFixed(2)}%; background:${barBg}; min-width: ${minW};">
                  <span class="truncate">${isDailyTrack || widthPct >= 4.5 ? esc(barText) : ""}</span>
                </div>
              </div>
            </div>
          `;
        }).join("");

        ganttEl.innerHTML = `
          <div class="${trackMinWidth}">
            <div class="flex items-center border-b border-slate-200 bg-slate-50 sticky top-0 z-20">
              <div class="w-64 sm:w-80 shrink-0 sticky left-0 z-30 bg-slate-50 pr-3 py-1.5 text-[10px] font-bold uppercase text-slate-600 border-r border-slate-200">Lớp • Hình thức • TT/KH HV | Thời gian • Địa điểm • ĐV</div>
              <div class="flex-1 flex ml-1.5">${trackHeadersHtml}</div>
            </div>
            <div>${ganttRowsHtml}</div>
          </div>
        `;
      }

      // Panel chi tiết nhanh lớp đang chọn trên Gantt
      const inspEl = document.getElementById("m-gantt-inspector");
      const selEv = MGMT_SELECTED_CLASS ? scheduledEvents.find(e => e.ma_lop === MGMT_SELECTED_CLASS) : null;
      if (selEv) {
        const rateStr = selEv.kh_all > 0 ? `${selEv.rate.toFixed(1)}%` : "-";
        inspEl.innerHTML = `
          <div class="flex flex-wrap items-start justify-between gap-3">
            <div class="space-y-1 min-w-0 flex-1">
              <div class="flex flex-wrap items-center gap-2">
                <span class="font-mono font-bold text-[#AE1C3F] text-sm">${esc(selEv.ma_lop)}</span>
                ${modeBadgeHTML(selEv.hinh_thuc)}
                <span class="px-2 py-0.5 rounded-full bg-white border border-slate-200 font-semibold text-slate-700">${esc(fmtStudyTimeRange(selEv.ngay_bd, selEv.ngay_kt))}</span>
                <span class="px-2 py-0.5 rounded-full bg-emerald-50 border border-emerald-200 font-bold text-[#0F5132] tabular-nums">TT: ${fmtNum(selEv.tt_all)} / KH: ${fmtNum(selEv.kh_all)} HV (${rateStr})</span>
                <span class="px-2 py-0.5 rounded-full bg-slate-100 font-semibold text-slate-700">${selEv.attendedUnitCount}/${selEv.unitCount} đơn vị có học viên</span>
              </div>
              <div class="font-semibold text-slate-800">${esc(selEv.ma_ct)} - ${esc(selEv.ten_ct)}</div>
              <div class="text-slate-600">Địa điểm: <strong>${esc(selEv.dia_diem)}</strong> • Đối tượng: ${esc(selEv.doi_tuong)}</div>
            </div>
            <div class="flex items-center gap-2 shrink-0">
              <button type="button" onclick="focusMgmtClass('${esc(selEv.ma_lop)}')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#AE1C3F] hover:bg-[#881337] text-white font-semibold transition whitespace-nowrap">
                <i data-lucide="filter" class="w-3.5 h-3.5"></i> Lọc toàn Dashboard theo lớp này
              </button>
              <button type="button" onclick="selectMgmtGanttClass('${esc(selEv.ma_lop)}')" class="px-2.5 py-1.5 rounded-lg bg-white hover:bg-slate-100 border border-slate-200 text-slate-600 font-semibold">Đóng</button>
            </div>
          </div>
        `;
        inspEl.classList.remove("hidden");
      } else {
        inspEl.classList.add("hidden");
      }

      // ---------- 2. LỊCH THÁNG TƯƠNG TÁC ----------
      const periodMonths = listMonthsBetween(spanStartYmd, spanEndYmd);
      const monthEventCounts = {};
      periodMonths.forEach(ym => {
        const [yy, mm] = ym.split("-").map(Number);
        const mS = `${ym}-01`;
        const mE = `${ym}-${String(new Date(yy, mm, 0).getDate()).padStart(2, "0")}`;
        monthEventCounts[ym] = scheduledEvents.filter(e => e.ngay_bd <= mE && e.ngay_kt >= mS).length;
      });
      if (!MGMT_CAL_MONTH || !periodMonths.includes(MGMT_CAL_MONTH)) {
        MGMT_CAL_MONTH = periodMonths.find(ym => monthEventCounts[ym] > 0) || periodMonths[0] || "2026-01";
      }

      const calPillsEl = document.getElementById("m-cal-month-pills");
      if (periodMonths.length > 1) {
        calPillsEl.innerHTML = periodMonths.map(ym => {
          const active = ym === MGMT_CAL_MONTH;
          const cnt = monthEventCounts[ym] || 0;
          const mm = ym.slice(5, 7);
          return `
            <button type="button" onclick="selectMgmtCalMonth('${ym}')" class="inline-flex items-center gap-1 px-2.5 py-1 rounded-full text-[11px] font-semibold border transition whitespace-nowrap ${active ? "bg-[#AE1C3F] text-white border-[#AE1C3F] shadow-sm" : (cnt > 0 ? "bg-white border-slate-200 text-slate-700 hover:bg-slate-50" : "bg-slate-50 border-slate-100 text-slate-400")}">
              <span>T${mm}</span>
              <span class="px-1.5 py-0.2 rounded-full text-[10px] font-bold ${active ? "bg-white/20 text-white" : (cnt > 0 ? "bg-rose-50 text-[#AE1C3F]" : "bg-slate-100 text-slate-400")}">${cnt}</span>
            </button>
          `;
        }).join("");
        calPillsEl.classList.remove("hidden");
        calPillsEl.classList.add("flex");
      } else {
        calPillsEl.classList.add("hidden");
        calPillsEl.classList.remove("flex");
      }

      const [calY, calM] = MGMT_CAL_MONTH.split("-").map(Number);
      const calPadM = String(calM).padStart(2, "0");
      const calDays = new Date(calY, calM, 0).getDate();
      const calStart = `${MGMT_CAL_MONTH}-01`;
      const calEnd = `${MGMT_CAL_MONTH}-${String(calDays).padStart(2, "0")}`;
      const calEvents = scheduledEvents.filter(e => e.ngay_bd <= calEnd && e.ngay_kt >= calStart);
      const calDaily = Array.from({ length: calDays + 1 }, () => []);
      calEvents.forEach(ev => {
        const sD = ev.ngay_bd < calStart ? 1 : parseInt(ev.ngay_bd.slice(8, 10), 10);
        const eD = ev.ngay_kt > calEnd ? calDays : parseInt(ev.ngay_kt.slice(8, 10), 10);
        for (let d = sD; d <= eD; d++) calDaily[d].push(ev);
      });

      document.getElementById("m-cal-title").textContent = `Lịch Tháng ${calPadM}/${calY} (${calEvents.length} lớp tổ chức)`;
      const calFirstDow = new Date(Date.UTC(calY, calM - 1, 1)).getUTCDay();
      const calLeading = (calFirstDow + 6) % 7;
      const calCells = [];
      for (let i = 0; i < calLeading; i++) {
        calCells.push(`<div class="min-h-[92px] rounded-xl bg-slate-100/60 border border-dashed border-slate-200/80"></div>`);
      }
      for (let d = 1; d <= calDays; d++) {
        const ymd = `${MGMT_CAL_MONTH}-${String(d).padStart(2, "0")}`;
        const list = calDaily[d];
        const cnt = list.length;
        const hvKh = list.reduce((s, e) => s + e.kh_all, 0);
        const hvTt = list.reduce((s, e) => s + e.tt_all, 0);
        const isSel = MGMT_SCHED_DATE === ymd;

        let heatCls = "bg-white border-slate-200 hover:border-slate-300";
        if (cnt >= 1 && cnt <= 2) heatCls = "bg-emerald-50/80 border-emerald-200 hover:border-emerald-400";
        else if (cnt >= 3 && cnt <= 4) heatCls = "bg-amber-50/90 border-amber-300 hover:border-amber-400";
        else if (cnt >= 5) heatCls = "bg-rose-50/90 border-[#AE1C3F] ring-1 ring-[#AE1C3F]/20 hover:bg-rose-100/70";
        if (isSel) heatCls += " ring-2 ring-[#AE1C3F] shadow-md";

        const badgeCls = cnt >= 5 ? "bg-[#AE1C3F] text-white" : (cnt >= 3 ? "bg-[#B45309] text-white" : "bg-[#0F5132] text-white");
        const chips = list.slice(0, 3).map(ev => {
          const chipClr = ev.hinh_thuc === "Trực tuyến"
            ? "bg-emerald-100 text-[#0F5132] border-emerald-200"
            : (ev.hinh_thuc === "Kết hợp" ? "bg-indigo-100 text-indigo-800 border-indigo-200" : "bg-rose-100 text-[#AE1C3F] border-rose-200");
          const tip = `${ev.ma_lop} (${fmtStudyTimeRange(ev.ngay_bd, ev.ngay_kt)}) • ${ev.ten_ct} • TT ${ev.tt_all}/${ev.kh_all} HV • ${ev.unitCount} ĐV`;
          return `<span onclick="event.stopPropagation(); selectMgmtSchedDate('${ymd}')" title="${esc(tip)}" class="block min-w-0 truncate px-1.5 py-0.5 rounded border text-[10px] font-semibold cursor-pointer ${chipClr}">${esc(ev.ma_lop)} • ${ev.tt_all}/${ev.kh_all}</span>`;
        }).join("");
        const moreChip = cnt > 3 ? `<span class="block text-[10px] font-bold text-[#AE1C3F] px-1">+${cnt - 3} lớp khác</span>` : "";
        const interAttrs = cnt > 0
          ? `role="button" tabindex="0" aria-pressed="${isSel ? "true" : "false"}" onclick="selectMgmtSchedDate('${ymd}')" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();selectMgmtSchedDate('${ymd}');}"`
          : "";

        calCells.push(`
          <div ${interAttrs} class="min-h-[92px] rounded-xl border p-1.5 flex flex-col justify-between gap-1 transition ${heatCls} ${cnt > 0 ? "cursor-pointer" : ""}">
            <div class="flex items-center justify-between gap-1">
              <span class="text-xs font-extrabold tabular-nums ${isSel ? "text-[#AE1C3F]" : "text-slate-700"}">${String(d).padStart(2, "0")}</span>
              ${cnt > 0 ? `<span class="px-1.5 py-0.5 rounded-md text-[10px] font-bold tabular-nums whitespace-nowrap ${badgeCls}" title="Số lớp · Thực tế/Kế hoạch HV">${cnt}L · ${fmtNum(hvTt)}/${fmtNum(hvKh)}</span>` : ""}
            </div>
            <div class="space-y-0.5 overflow-hidden min-w-0">${chips}${moreChip}</div>
          </div>
        `);
      }
      document.getElementById("m-calendar-grid").innerHTML = calCells.join("");

      // ---------- 3. BIỂU ĐỒ MẬT ĐỘ LỚP & HỌC VIÊN ----------
      const loadTitleEl = document.getElementById("m-load-title");
      const loadSubEl = document.getElementById("m-load-sub");
      const peakBadgeEl = document.getElementById("m-peak-badge");

      let labels = [], dataKh = [], dataTt = [], dataLop = [], clickTargets = [];
      let peakIdx = -1, peakScore = 0;

      if (isDailyTrack) {
        loadTitleEl.textContent = "Mật độ Lớp & Học viên Theo Ngày";
        loadSubEl.textContent = "Tổng HV Kế hoạch, Thực tế & Số lớp đang diễn ra từng ngày";
        const sameMonth = spanStartYmd.slice(0, 7) === spanEndYmd.slice(0, 7);
        for (let i = 0; i < spanDays; i++) {
          const ymd = addDaysUTCYMD(spanStartYmd, i);
          const dayEvs = scheduledEvents.filter(e => e.ngay_bd <= ymd && e.ngay_kt >= ymd);
          const kh = dayEvs.reduce((s, e) => s + e.kh_all, 0);
          const tt = dayEvs.reduce((s, e) => s + e.tt_all, 0);
          labels.push(sameMonth ? ymd.slice(8, 10) : fmtDM(ymd));
          dataKh.push(kh);
          dataTt.push(tt);
          dataLop.push(dayEvs.length);
          clickTargets.push(ymd);
          if (kh > peakScore) { peakScore = kh; peakIdx = i; }
        }
        peakBadgeEl.textContent = peakIdx >= 0 && peakScore > 0
          ? `Cao điểm: ${fmtDM(clickTargets[peakIdx])} (${dataLop[peakIdx]} lớp • ${fmtNum(peakScore)} HV)`
          : "Chưa có lịch";
      } else {
        loadTitleEl.textContent = "Mật độ Lớp & Học viên Theo Tháng";
        loadSubEl.textContent = "Số lớp khai giảng, HV Kế hoạch & Thực tế từng tháng (bấm cột để mở Lịch tháng)";
        periodMonths.forEach((ym, idx) => {
          const [yy, mm] = ym.split("-").map(Number);
          const mS = `${ym}-01`;
          const mE = `${ym}-${String(new Date(yy, mm, 0).getDate()).padStart(2, "0")}`;
          const mEvs = scheduledEvents.filter(e => e.ngay_bd >= mS && e.ngay_bd <= mE);
          const kh = mEvs.reduce((s, e) => s + e.kh_all, 0);
          const tt = mEvs.reduce((s, e) => s + e.tt_all, 0);
          labels.push(`T${String(mm).padStart(2, "0")}`);
          dataKh.push(kh);
          dataTt.push(tt);
          dataLop.push(mEvs.length);
          clickTargets.push(ym);
          if (kh > peakScore) { peakScore = kh; peakIdx = idx; }
        });
        peakBadgeEl.textContent = peakIdx >= 0 && peakScore > 0
          ? `Cao điểm: ${labels[peakIdx]} (${dataLop[peakIdx]} lớp • ${fmtNum(peakScore)} HV)`
          : "Chưa có lịch";
      }

      if (CHART_MGMT_LOAD) CHART_MGMT_LOAD.destroy();
      CHART_MGMT_LOAD = new Chart(document.getElementById("chart-mgmt-load"), {
        type: "bar",
        data: {
          labels,
          datasets: [
            { label: "HV Kế hoạch", data: dataKh, backgroundColor: "rgba(148, 163, 184, 0.55)", borderRadius: 4, order: 2 },
            { label: "HV Thực tế", data: dataTt, backgroundColor: "#0F5132", borderRadius: 4, order: 2 },
            { type: "line", label: "Số lớp", data: dataLop, yAxisID: "y1", borderColor: "#AE1C3F", backgroundColor: "#AE1C3F", borderWidth: 2, pointRadius: 3, tension: 0.25, order: 1 }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          onClick: (_, els) => {
            if (!els || !els.length) return;
            const idx = els[0].index;
            const target = clickTargets[idx];
            if (!target) return;
            if (isDailyTrack) {
              if (dataLop[idx] > 0) selectMgmtSchedDate(target);
            } else {
              selectMgmtCalMonth(target);
            }
          },
          plugins: {
            legend: { position: "top", labels: { boxWidth: 12, font: { size: 11 } } },
            tooltip: {
              callbacks: {
                title: (items) => {
                  const idx = items[0].dataIndex;
                  return isDailyTrack
                    ? `Ngày ${fmtDM(clickTargets[idx])} (${dataLop[idx]} lớp)`
                    : `Tháng ${labels[idx]} (${dataLop[idx]} lớp khai giảng)`;
                }
              }
            }
          },
          scales: {
            x: { grid: { display: false }, ticks: { font: { size: 10 }, maxRotation: 0 } },
            y: { beginAtZero: true, grid: { color: "#F1F5F9" }, ticks: { font: { size: 10 } }, title: { display: true, text: "Học viên", font: { size: 10 } } },
            y1: { beginAtZero: true, position: "right", grid: { drawOnChartArea: false }, ticks: { stepSize: 1, font: { size: 10 } }, title: { display: true, text: "Số lớp", font: { size: 10 } } }
          }
        }
      });

      refreshIcons();
    }

    // ==================== TAB 2: TRAINING PORTAL ====================
    function setUnitMonth(m) {
      UNIT_MONTH = String(m);
      UNIT_SELECTED_DATE = "";
      renderUnitView();
    }

    function setUnitVisualMode(mode) {
      UNIT_VISUAL_MODE = mode;
      const ids = {
        all: "u-vis-btn-all",
        calendar: "u-vis-btn-calendar",
        gantt: "u-vis-btn-gantt",
        load: "u-vis-btn-load"
      };
      Object.entries(ids).forEach(([k, id]) => {
        const btn = document.getElementById(id);
        if (!btn) return;
        btn.className = k === mode
          ? "inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition whitespace-nowrap"
          : "inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition whitespace-nowrap";
      });
      renderUnitView();
    }

    function selectUnitDate(ymd) {
      UNIT_SELECTED_DATE = (UNIT_SELECTED_DATE === ymd) ? "" : ymd;
      renderUnitView();
    }

    function clearSelectedUnitDate() {
      UNIT_SELECTED_DATE = "";
      renderUnitView();
    }

    function isValidYMD(s) {
      return typeof s === "string" && /^\d{4}-\d{2}-\d{2}$/.test(s);
    }

    function fmtDM(s) {
      if (!isValidYMD(s)) return s || "";
      return `${s.slice(8, 10)}/${s.slice(5, 7)}`;
    }

    function fmtStudyTimeRange(ngayBd, ngayKt) {
      if (!isValidYMD(ngayBd)) return ngayBd || "Chưa chốt ngày";
      const bdStr = fmtDM(ngayBd);
      if (isValidYMD(ngayKt) && ngayKt > ngayBd) {
        return `${bdStr} - ${fmtDM(ngayKt)}`;
      }
      return bdStr;
    }

    function handleKeySelectDate(e, ymd) {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        selectUnitDate(ymd);
      }
    }

    function renderUnitVisuals(allScheduleRows) {
      const switcher = document.getElementById("u-vis-switcher");
      const unschedNote = document.getElementById("u-vis-unscheduled-note");
      const yearWrap = document.getElementById("u-vis-year-wrap");
      const monthGrid = document.getElementById("u-vis-month-grid");
      const subEl = document.getElementById("u-vis-subtitle");

      unschedNote.classList.add("hidden");
      yearWrap.classList.add("hidden");
      monthGrid.classList.add("hidden");

      if (UNIT_MONTH === "0") {
        switcher.classList.add("hidden");
        unschedNote.classList.remove("hidden");
        return;
      }

      if (UNIT_MONTH === "ALL") {
        switcher.classList.add("hidden");
        yearWrap.classList.remove("hidden");
        subEl.textContent = "Xu hướng 12 tháng năm 2026 - Chọn 1 tháng (T1-T12) để xem Lịch ngày, Gantt & Mật độ quân số";

        const mClasses = Array(12).fill(0);
        const mHv = Array(12).fill(0);
        allScheduleRows.forEach(r => {
          if (r.thang >= 1 && r.thang <= 12) {
            mClasses[r.thang - 1] += 1;
            mHv[r.thang - 1] += r.kh_all;
          }
        });

        if (CHART_UNIT_YEAR) CHART_UNIT_YEAR.destroy();
        CHART_UNIT_YEAR = new Chart(document.getElementById("chart-unit-year"), {
          type: "bar",
          data: {
            labels: Array.from({ length: 12 }, (_, i) => `T${i + 1}`),
            datasets: [
              {
                label: "Số lớp kế hoạch",
                data: mClasses,
                backgroundColor: "#AE1C3F",
                borderRadius: 6,
                yAxisID: "y",
                order: 2
              },
              {
                type: "line",
                label: "Tổng chỉ tiêu HV",
                data: mHv,
                borderColor: "#0F5132",
                backgroundColor: "#0F5132",
                borderWidth: 2.5,
                pointRadius: 4,
                tension: 0.25,
                yAxisID: "y1",
                order: 1
              }
            ]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            onClick: (_, els) => {
              if (els && els.length) setUnitMonth(String(els[0].index + 1));
            },
            plugins: { legend: { position: "top", labels: { boxWidth: 12, font: { size: 11 } } } },
            scales: {
              y: { position: "left", beginAtZero: true, title: { display: true, text: "Số lớp", font: { size: 11 } }, grid: { color: "#F1F5F9" } },
              y1: { position: "right", beginAtZero: true, title: { display: true, text: "Học viên KH", font: { size: 11 } }, grid: { display: false } },
              x: { grid: { display: false } }
            }
          }
        });
        return;
      }

      // Specific Month 1..12
      switcher.classList.remove("hidden");
      monthGrid.classList.remove("hidden");
      const mInt = parseInt(UNIT_MONTH, 10);
      const padM = String(mInt).padStart(2, "0");
      const daysInMonth = new Date(2026, mInt, 0).getDate();
      const mStart = `2026-${padM}-01`;
      const mEnd = `2026-${padM}-${String(daysInMonth).padStart(2, "0")}`;
      subEl.textContent = `Tháng ${padM}/2026 (${daysInMonth} ngày) • Hiển thị cả lớp bắt đầu trong tháng và lớp vắt từ tháng trước sang`;

      const calCard = document.getElementById("u-vis-cal-card");
      const ganttCard = document.getElementById("u-vis-gantt-card");
      const loadCard = document.getElementById("u-vis-load-card");
      calCard.classList.toggle("hidden", UNIT_VISUAL_MODE !== "all" && UNIT_VISUAL_MODE !== "calendar");
      ganttCard.classList.toggle("hidden", UNIT_VISUAL_MODE !== "all" && UNIT_VISUAL_MODE !== "gantt");
      loadCard.classList.toggle("hidden", UNIT_VISUAL_MODE !== "all" && UNIT_VISUAL_MODE !== "load");
      ganttCard.className = `${UNIT_VISUAL_MODE === "gantt" ? "lg:col-span-12" : "lg:col-span-7"} rounded-2xl border border-slate-200 bg-white p-4 space-y-3 flex flex-col${ganttCard.classList.contains("hidden") ? " hidden" : ""}`;
      loadCard.className = `${UNIT_VISUAL_MODE === "load" ? "lg:col-span-12" : "lg:col-span-5"} rounded-2xl border border-slate-200 bg-white p-4 space-y-3 flex flex-col${loadCard.classList.contains("hidden") ? " hidden" : ""}`;

      const monthEvents = [];
      allScheduleRows.forEach(r => {
        if (!isValidYMD(r.ngay_bd)) return;
        const nkt = isValidYMD(r.ngay_kt) && r.ngay_kt >= r.ngay_bd ? r.ngay_kt : r.ngay_bd;
        if (r.ngay_bd <= mEnd && nkt >= mStart) {
          const fromPrev = r.ngay_bd < mStart;
          const toNext = nkt > mEnd;
          const sDay = fromPrev ? 1 : parseInt(r.ngay_bd.slice(8, 10), 10);
          const eDay = toNext ? daysInMonth : parseInt(nkt.slice(8, 10), 10);
          monthEvents.push({
            ...r,
            nkt_eff: nkt,
            sDay,
            eDay,
            fromPrev,
            toNext
          });
        }
      });
      monthEvents.sort((a, b) => a.sDay - b.sDay || a.eDay - b.eDay || a.ma_lop.localeCompare(b.ma_lop));

      const dailyClasses = Array.from({ length: daysInMonth + 1 }, () => []);
      const dailyKhTt = Array(daysInMonth + 1).fill(0);
      const dailyKhOn = Array(daysInMonth + 1).fill(0);
      monthEvents.forEach(ev => {
        for (let d = ev.sDay; d <= ev.eDay; d++) {
          dailyClasses[d].push(ev);
          dailyKhTt[d] += ev.kh_tt;
          dailyKhOn[d] += ev.kh_on;
        }
      });

      // Visual A: Calendar Grid
      document.getElementById("u-cal-title").textContent = `Lịch Tháng ${padM}/2026 (${monthEvents.length} lớp học có lịch trong tháng)`;
      document.getElementById("u-clear-date-btn").classList.toggle("hidden", !UNIT_SELECTED_DATE);

      const firstDow = new Date(2026, mInt - 1, 1).getDay();
      const leadingEmpty = (firstDow + 6) % 7;
      const cellsHtml = [];
      for (let i = 0; i < leadingEmpty; i++) {
        cellsHtml.push(`<div class="min-h-[96px] rounded-xl bg-slate-100/60 border border-dashed border-slate-200/80"></div>`);
      }

      for (let d = 1; d <= daysInMonth; d++) {
        const ymd = `2026-${padM}-${String(d).padStart(2, "0")}`;
        const list = dailyClasses[d];
        const cnt = list.length;
        const hv = dailyKhTt[d] + dailyKhOn[d];
        const isSel = UNIT_SELECTED_DATE === ymd;

        let heatCls = "bg-white border-slate-200 hover:border-slate-300";
        if (cnt === 1) heatCls = "bg-emerald-50/80 border-emerald-200 hover:border-emerald-400";
        else if (cnt === 2) heatCls = "bg-amber-50/90 border-amber-300 hover:border-amber-400";
        else if (cnt >= 3) heatCls = "bg-rose-50/90 border-[#AE1C3F] ring-1 ring-[#AE1C3F]/20 hover:bg-rose-100/70";
        if (isSel) heatCls += " ring-2 ring-[#AE1C3F] shadow-md";

        const badgeCls = cnt >= 3 ? "bg-[#AE1C3F] text-white" : (cnt === 2 ? "bg-[#B45309] text-white" : "bg-[#0F5132] text-white");
        const chips = list.slice(0, 3).map(ev => {
          const chipClr = ev.hinh_thuc === "Trực tuyến"
            ? "bg-emerald-100 text-[#0F5132] border-emerald-200"
            : (ev.hinh_thuc === "Kết hợp" ? "bg-indigo-100 text-indigo-800 border-indigo-200" : "bg-rose-100 text-[#AE1C3F] border-rose-200");
          const crossTag = ev.fromPrev ? "← " : (ev.toNext ? " →" : "");
          return `<span onclick="event.stopPropagation(); selectUnitDate('${ymd}')" title="${esc(ev.ma_lop)} (${esc(fmtStudyTimeRange(ev.ngay_bd, ev.nkt_eff))}) • ${esc(ev.ten_ct)} (${ev.kh_all} HV)" class="block min-w-0 truncate px-1.5 py-0.5 rounded border text-[10px] font-semibold cursor-pointer ${chipClr}">${esc(ev.ma_lop)}${crossTag ? " " + crossTag.trim() : ""}</span>`;
        }).join("");
        const moreChip = cnt > 3 ? `<span class="block text-[10px] font-bold text-[#AE1C3F] px-1">+${cnt - 3} lớp khác</span>` : "";
        const interactiveAttrs = cnt > 0
          ? `role="button" tabindex="0" aria-pressed="${isSel ? "true" : "false"}" aria-label="Ngày ${String(d).padStart(2, "0")}/${padM}/2026: ${cnt} lớp, ${hv} học viên" onclick="selectUnitDate('${ymd}')" onkeydown="handleKeySelectDate(event, '${ymd}')"`
          : "";

        cellsHtml.push(`
          <div ${interactiveAttrs} class="min-h-[96px] rounded-xl border p-1.5 flex flex-col justify-between gap-1 transition ${heatCls} ${cnt > 0 ? "cursor-pointer" : ""}">
            <div class="flex items-center justify-between gap-1">
              <span class="text-xs font-extrabold tabular-nums ${isSel ? "text-[#AE1C3F]" : "text-slate-700"}">${String(d).padStart(2, "0")}</span>
              ${cnt > 0 ? `<span class="px-1.5 py-0.5 rounded-md text-[10px] font-bold tabular-nums whitespace-nowrap ${badgeCls}">${cnt}L · ${hv}HV</span>` : ""}
            </div>
            <div class="space-y-0.5 overflow-hidden min-w-0">${chips}${moreChip}</div>
          </div>
        `);
      }
      document.getElementById("u-calendar-grid").innerHTML = cellsHtml.join("");

      // Visual B: Custom HTML Gantt Timeline Chart (days 01..daysInMonth)
      const ganttSub = document.getElementById("u-gantt-sub");
      const crossCnt = monthEvents.filter(e => e.fromPrev || e.toNext).length;
      ganttSub.textContent = `${monthEvents.length} lớp trong T${padM}/2026` + (crossCnt ? ` (gồm ${crossCnt} lớp vắt tháng)` : "");

      const ganttEl = document.getElementById("u-gantt-container");
      if (monthEvents.length === 0) {
        ganttEl.innerHTML = `<div class="p-8 text-center text-xs text-slate-600">Không có lớp học nào có ngày tổ chức trong Tháng ${padM}/2026.</div>`;
      } else {
        const dayHeaders = Array.from({ length: daysInMonth }, (_, i) => {
          const d = i + 1;
          const dow = new Date(2026, mInt - 1, d).getDay();
          const isWknd = dow === 0 || dow === 6;
          return `<div class="flex-1 text-center py-1 text-[10px] font-bold border-l border-slate-100 ${isWknd ? "bg-rose-50/70 text-rose-800" : "text-slate-600"}">${String(d).padStart(2, "0")}</div>`;
        }).join("");

        const ganttRows = monthEvents.map(ev => {
          const leftPct = ((ev.sDay - 1) / daysInMonth) * 100;
          const spanDays = ev.eDay - ev.sDay + 1;
          const widthPct = (spanDays / daysInMonth) * 100;
          const barBg = ev.hinh_thuc === "Trực tuyến" ? "#0F5132" : (ev.hinh_thuc === "Kết hợp" ? "#4F46E5" : "#AE1C3F");
          const shortLoc = ev.dia_diem.split(" (")[0].split(" | ")[0];
          const dateRangeLabel = fmtStudyTimeRange(ev.ngay_bd, ev.nkt_eff);
          const isSingleDay = !ev.fromPrev && !ev.toNext && ev.sDay === ev.eDay;
          const barLabel = isSingleDay
            ? fmtDM(ev.ngay_bd)
            : (spanDays >= 3 ? `${dateRangeLabel} (${ev.kh_all})` : dateRangeLabel);
          const posStyle = (isSingleDay && ev.sDay === daysInMonth) ? "right:0;" : `left:${leftPct.toFixed(2)}%;`;
          const clickYmd = `2026-${padM}-${String(ev.sDay).padStart(2, "0")}`;
          const barTitle = `${ev.ma_lop} (${dateRangeLabel}) • ${ev.dia_diem} • ${ev.kh_all} HV`;

          return `
            <div role="button" tabindex="0" onclick="selectUnitDate('${clickYmd}')" onkeydown="handleKeySelectDate(event, '${clickYmd}')" class="group flex items-center border-b border-slate-100 hover:bg-slate-50/90 cursor-pointer transition-colors py-1.5" title="${esc(barTitle)}">
              <div class="w-44 sm:w-56 shrink-0 sticky left-0 z-10 bg-white group-hover:bg-slate-50 transition-colors pr-2.5 min-w-0 border-r border-slate-100">
                <div class="flex items-center gap-1 min-w-0 text-[11px] leading-tight">
                  <span class="font-mono font-bold text-slate-800 truncate">${esc(ev.ma_lop)}</span>
                  <span class="text-slate-400 shrink-0">•</span>
                  <span class="font-bold text-[#AE1C3F] shrink-0 whitespace-nowrap tabular-nums">${ev.kh_all} HV</span>
                </div>
                <div class="text-[10.5px] text-slate-500 truncate leading-tight mt-0.5">${esc(shortLoc || "-")}</div>
              </div>
              <div class="flex-1 relative h-6 bg-slate-50/70 rounded border border-slate-200/70 overflow-hidden ml-1">
                <div class="absolute inset-y-0 rounded-md flex items-center ${isSingleDay ? "justify-center px-1" : "px-1.5"} text-[10px] font-bold text-white shadow-sm whitespace-nowrap overflow-hidden tabular-nums" style="${posStyle} width:${widthPct.toFixed(2)}%; background:${barBg}; min-width: ${isSingleDay ? "36px" : "22px"};">
                  <span class="truncate">${esc(barLabel)}</span>
                </div>
              </div>
            </div>
          `;
        }).join("");

        ganttEl.innerHTML = `
          <div class="min-w-[640px]">
            <div class="flex items-center border-b border-slate-200 bg-slate-50 sticky top-0 z-20">
              <div class="w-44 sm:w-56 shrink-0 sticky left-0 z-30 bg-slate-50 pr-2.5 py-1 text-[10px] font-bold uppercase text-slate-600 border-r border-slate-200">Lớp • Chỉ tiêu / Địa điểm</div>
              <div class="flex-1 flex ml-1">${dayHeaders}</div>
            </div>
            <div>${ganttRows}</div>
          </div>
        `;
      }

      // Visual C: Daily Headcount Stacked Bar Chart
      const labelsDays = Array.from({ length: daysInMonth }, (_, i) => String(i + 1).padStart(2, "0"));
      const dataTt = labelsDays.map((_, i) => dailyKhTt[i + 1]);
      const dataOn = labelsDays.map((_, i) => dailyKhOn[i + 1]);
      let peakDay = 0, peakVal = 0;
      for (let d = 1; d <= daysInMonth; d++) {
        const tot = dailyKhTt[d] + dailyKhOn[d];
        if (tot > peakVal) { peakVal = tot; peakDay = d; }
      }
      document.getElementById("u-peak-day-badge").textContent =
        peakDay > 0 ? `Cao điểm: ${String(peakDay).padStart(2, "0")}/${padM} (${fmtNum(peakVal)} HV)` : "Không có HV";

      if (CHART_UNIT_LOAD) CHART_UNIT_LOAD.destroy();
      CHART_UNIT_LOAD = new Chart(document.getElementById("chart-unit-load"), {
        type: "bar",
        data: {
          labels: labelsDays,
          datasets: [
            { label: "KH Trực tiếp", data: dataTt, backgroundColor: "#AE1C3F", borderRadius: 3 },
            { label: "KH Trực tuyến", data: dataOn, backgroundColor: "#0F5132", borderRadius: 3 }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          onClick: (_, els) => {
            if (els && els.length) {
              const d = els[0].index + 1;
              if (dailyClasses[d].length > 0) selectUnitDate(`2026-${padM}-${String(d).padStart(2, "0")}`);
            }
          },
          plugins: {
            legend: { position: "top", labels: { boxWidth: 12, font: { size: 11 } } },
            tooltip: {
              callbacks: {
                title: (items) => {
                  const d = parseInt(items[0].label, 10);
                  return `Ngày ${items[0].label}/${padM} (${dailyClasses[d].length} lớp)`;
                },
                afterBody: (items) => {
                  const d = parseInt(items[0].label, 10);
                  const clsList = dailyClasses[d].slice(0, 5).map(c => `• ${c.ma_lop}: ${c.kh_all} HV`);
                  if (dailyClasses[d].length > 5) clsList.push(`... +${dailyClasses[d].length - 5} lớp khác`);
                  return clsList;
                }
              }
            }
          },
          scales: {
            x: { stacked: true, grid: { display: false }, ticks: { font: { size: 9 } } },
            y: { stacked: true, beginAtZero: true, grid: { color: "#F1F5F9" }, ticks: { precision: 0, font: { size: 10 } } }
          }
        }
      });
    }

    function setUnitViewMode(mode) {
      UNIT_VIEW_MODE = mode;
      const tblBtn = document.getElementById("u-view-table-btn");
      const crdBtn = document.getElementById("u-view-card-btn");
      if (mode === "table") {
        tblBtn.className = "flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition";
        crdBtn.className = "flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition";
      } else {
        crdBtn.className = "flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-semibold bg-[#AE1C3F] text-white shadow-sm transition";
        tblBtn.className = "flex-1 inline-flex items-center justify-center gap-1.5 px-3 py-2 rounded-lg text-xs font-semibold text-slate-600 hover:text-slate-900 transition";
      }
      renderUnitView();
    }

    function renderUnitView() {
      if (!DB) return;
      const maDv = document.getElementById("u-select-dv").value;
      const unitObj = (DB.unitMap && DB.unitMap[maDv]) ||
        ((CURRENT_SESSION && CURRENT_SESSION.ma_dv === maDv)
          ? { ten_dv: CURRENT_SESSION.ten_hien_thi || maDv, khoi: "" }
          : { ten_dv: maDv, khoi: "" });
      document.getElementById("u-kpi-name").textContent = `${maDv} - ${unitObj.ten_dv}`;
      document.getElementById("u-kpi-khoi").textContent = unitObj.khoi || "-";
      document.getElementById("u-unit-banner-badge").textContent = maDv ? `${unitObj.ten_dv} (${unitObj.khoi})` : "";

      // Chỉ lấy các dòng có Chỉ tiêu Kế hoạch > 0
      const unitRecs = DB.records.filter(r => r.ma_dv === maDv && (r.kh_tt + r.kh_on > 0));

      // Cập nhật dropdown Chương trình của đơn vị
      const unitCtSet = [...new Set(unitRecs.map(r => r.ma_ct))];
      const uCtSelect = document.getElementById("u-select-ct");
      const prevCt = uCtSelect.value;
      uCtSelect.innerHTML = `<option value="">Tất cả Chương trình của đơn vị (${unitCtSet.length})</option>` +
        unitCtSet.map(c => {
          const p = DB.progMap[c] || { ten_ct: c };
          return `<option value="${esc(c)}">${esc(c)} - ${esc(p.ten_ct)}</option>`;
        }).join("");
      if (unitCtSet.includes(prevCt)) uCtSelect.value = prevCt;
      const activeCt = uCtSelect.value;

      const allScheduleRows = unitRecs.map(r => {
        const cls = DB.classMap[r.ma_lop] || {};
        const prog = DB.progMap[r.ma_ct] || {};
        return {
          thang: cls.thang || 0,
          ngay_bd: cls.ngay_bat_dau || "Chưa chốt ngày",
          ngay_kt: cls.ngay_ket_thuc || "",
          ma_ct: r.ma_ct,
          ten_ct: prog.ten_ct || r.ma_ct,
          ma_lop: r.ma_lop,
          hinh_thuc: cls.hinh_thuc || r.hinh_thuc,
          dia_diem: cls.dia_diem || "Chưa cập nhật",
          doi_tuong: prog.doi_tuong || "Chưa cập nhật",
          kh_tt: r.kh_tt,
          kh_on: r.kh_on,
          kh_all: r.kh_tt + r.kh_on
        };
      }).filter(x => !activeCt || x.ma_ct === activeCt);

      // Đếm số lớp theo từng tháng để hiển thị trên Month Pills
      const monthCounts = { ALL: allScheduleRows.length, 0: 0 };
      for (let m = 1; m <= 12; m++) monthCounts[m] = 0;
      allScheduleRows.forEach(x => { monthCounts[x.thang || 0] = (monthCounts[x.thang || 0] || 0) + 1; });

      const pillDefs = [
        { val: "ALL", label: "Tất cả" },
        ...Array.from({ length: 12 }, (_, i) => ({ val: String(i + 1), label: `T${i + 1}` })),
        { val: "0", label: "Chờ lịch" }
      ];
      document.getElementById("u-month-pills").innerHTML = pillDefs.map(p => {
        const cnt = monthCounts[p.val] || 0;
        const active = UNIT_MONTH === p.val;
        const dot = cnt > 0 && p.val !== "ALL"
          ? `<span class="w-1.5 h-1.5 rounded-full shrink-0 ${active ? "bg-white" : "bg-emerald-500"}"></span>` : "";
        const cntBadge = `<span class="px-1.5 py-0.2 rounded-full text-[10px] font-bold shrink-0 ${active ? "bg-white/20 text-white" : (cnt > 0 ? "bg-slate-200/80 text-slate-700" : "text-slate-500")}">${cnt}</span>`;
        const baseCls = active
          ? "pill-active"
          : (cnt > 0 ? "bg-white text-slate-700 border-slate-300 hover:border-[#AE1C3F]" : "bg-slate-50 text-slate-500 border-slate-200");
        return `<button onclick="setUnitMonth('${p.val}')" class="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-full text-xs font-semibold border transition whitespace-nowrap ${baseCls}">${dot}<span>${p.label}</span>${cntBadge}</button>`;
      }).join("");

      let scheduleRows = allScheduleRows;
      if (UNIT_MONTH !== "ALL") {
        const mInt = parseInt(UNIT_MONTH, 10);
        scheduleRows = scheduleRows.filter(x => x.thang === mInt);
      }
      scheduleRows.sort((a, b) => (a.thang || 99) - (b.thang || 99) || a.ngay_bd.localeCompare(b.ngay_bd));

      // KPIs Đơn vị (Chỉ tiêu Kế hoạch)
      const ctCount = new Set(scheduleRows.map(x => x.ma_ct)).size;
      const sumKhTt = scheduleRows.reduce((s, x) => s + x.kh_tt, 0);
      const sumKhOn = scheduleRows.reduce((s, x) => s + x.kh_on, 0);
      const sumKhAll = sumKhTt + sumKhOn;

      document.getElementById("u-kpi-ct").textContent = `${ctCount} chương trình`;
      document.getElementById("u-kpi-period").textContent = UNIT_MONTH === "ALL" ? "Cả năm 2026" : (UNIT_MONTH === "0" ? "Chưa chốt lịch" : `Tháng ${UNIT_MONTH}/2026`);
      document.getElementById("u-kpi-lop").textContent = `${scheduleRows.length} lớp`;
      document.getElementById("u-kpi-kh").textContent = `${fmtNum(sumKhAll)} học viên`;
      document.getElementById("u-kpi-kh-split").textContent = `TT: ${fmtNum(sumKhTt)} | Online: ${fmtNum(sumKhOn)}`;
      const uPctTt = sumKhAll > 0 ? (sumKhTt / sumKhAll) * 100 : 0;
      document.getElementById("u-kh-bar-tt").style.width = `${uPctTt.toFixed(1)}%`;
      document.getElementById("u-kh-bar-on").style.width = `${(100 - uPctTt).toFixed(1)}%`;

      // Render Khối 2.5: Schedule & Date Visuals
      renderUnitVisuals(allScheduleRows);

      // Lọc thêm bảng chi tiết nếu người dùng đang chọn 1 ngày cụ thể trên Lịch / Gantt / Mật độ
      const dateBanner = document.getElementById("u-date-filter-banner");
      let displayRows = scheduleRows;
      if (UNIT_SELECTED_DATE) {
        displayRows = allScheduleRows.filter(x => {
          if (!isValidYMD(x.ngay_bd)) return false;
          const nkt = isValidYMD(x.ngay_kt) && x.ngay_kt >= x.ngay_bd ? x.ngay_kt : x.ngay_bd;
          return x.ngay_bd <= UNIT_SELECTED_DATE && nkt >= UNIT_SELECTED_DATE;
        }).sort((a, b) => a.ngay_bd.localeCompare(b.ngay_bd));
        const [yy, mm, dd] = UNIT_SELECTED_DATE.split("-");
        document.getElementById("u-date-filter-text").textContent =
          `Đang lọc lịch ngày ${dd}/${mm} - Có ${displayRows.length} lớp đang diễn ra (tổng ${fmtNum(displayRows.reduce((s, x) => s + x.kh_all, 0))} HV)`;
        dateBanner.classList.remove("hidden");
      } else {
        dateBanner.classList.add("hidden");
      }

      const tblWrap = document.getElementById("u-table-container");
      const crdWrap = document.getElementById("u-cards-container");
      tblWrap.classList.toggle("hidden", UNIT_VIEW_MODE !== "table");
      crdWrap.classList.toggle("hidden", UNIT_VIEW_MODE !== "cards");
      LAST_UNIT_EXPORT_ROWS = displayRows;

      if (displayRows.length === 0) {
        document.getElementById("tbody-unit").innerHTML =
          `<tr><td colspan="10" class="p-8 text-center text-slate-600">Không có lớp học nào được phân bổ chỉ tiêu kế hoạch cho đơn vị trong kỳ đã chọn.</td></tr>`;
        crdWrap.innerHTML = `<div class="exec-card p-10 text-center text-slate-600 text-sm">Không có lớp học nào được phân bổ chỉ tiêu kế hoạch trong kỳ đã chọn.</div>`;
        refreshIcons();
        return;
      }

      // Render Table View
      document.getElementById("tbody-unit").innerHTML = displayRows.map(r => {
        const timeStr = fmtStudyTimeRange(r.ngay_bd, r.ngay_kt);
        const monthBadge = r.thang > 0
          ? `<span class="px-2 py-0.5 rounded-md bg-slate-100 font-bold text-slate-700">T${String(r.thang).padStart(2, "0")}</span>`
          : `<span class="px-2 py-0.5 rounded-md bg-amber-50 text-amber-700 font-semibold">Chờ lịch</span>`;
        const locIcon = r.hinh_thuc === "Trực tuyến" ? "laptop" : "map-pin";
        return `
          <tr class="hover:bg-rose-50/30 transition-colors">
            <td class="p-3">${monthBadge}</td>
            <td class="p-3 font-mono text-slate-700 whitespace-nowrap">${esc(timeStr)}</td>
            <td class="p-3 font-medium text-slate-800"><span class="font-bold text-[#AE1C3F]">${esc(r.ma_ct)}</span> - ${esc(r.ten_ct)}</td>
            <td class="p-3 font-mono font-semibold text-slate-700 whitespace-nowrap">${esc(r.ma_lop)}</td>
            <td class="p-3 whitespace-nowrap">${modeBadgeHTML(r.hinh_thuc)}</td>
            <td class="p-3 text-slate-600"><span class="inline-flex items-start gap-1.5"><i data-lucide="${locIcon}" class="w-3.5 h-3.5 text-slate-400 mt-0.5 shrink-0"></i><span>${esc(r.dia_diem)}</span></span></td>
            <td class="p-3 text-slate-600">${esc(r.doi_tuong)}</td>
            <td class="p-3 text-right">${fmtNum(r.kh_tt)}</td>
            <td class="p-3 text-right">${fmtNum(r.kh_on)}</td>
            <td class="p-3 text-right font-extrabold text-[#AE1C3F] bg-rose-50/50">${fmtNum(r.kh_all)}</td>
          </tr>
        `;
      }).join("");

      // Render Agenda Timeline Cards View
      const byMonth = {};
      displayRows.forEach(r => {
        const key = r.thang > 0 ? `Tháng ${String(r.thang).padStart(2, "0")} / 2026` : "Chưa chốt ngày tổ chức";
        if (!byMonth[key]) byMonth[key] = [];
        byMonth[key].push(r);
      });

      crdWrap.innerHTML = Object.entries(byMonth).map(([mLabel, items]) => `
        <div class="space-y-3">
          <div class="flex items-center gap-2">
            <span class="px-3 py-1 rounded-full bg-agri-gradient text-white text-xs font-bold shadow-sm">${esc(mLabel)}</span>
            <span class="text-xs font-semibold text-slate-500">${items.length} lớp học</span>
          </div>
          <div class="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
            ${items.map(r => {
              const timeStr = fmtStudyTimeRange(r.ngay_bd, r.ngay_kt);
              const locIcon = r.hinh_thuc === "Trực tuyến" ? "laptop" : "map-pin";
              return `
                <div class="exec-card p-4 flex flex-col justify-between gap-3">
                  <div class="space-y-2">
                    <div class="flex items-center justify-between gap-2">
                      <span class="font-mono text-xs font-bold px-2 py-0.5 rounded-md bg-slate-100 text-slate-700">${esc(r.ma_lop)}</span>
                      ${modeBadgeHTML(r.hinh_thuc)}
                    </div>
                    <h4 class="text-sm font-bold text-slate-800 leading-snug"><span class="text-[#AE1C3F]">${esc(r.ma_ct)}</span> - ${esc(r.ten_ct)}</h4>
                    <div class="space-y-1 text-xs text-slate-600">
                      <div class="flex items-center gap-1.5"><i data-lucide="calendar" class="w-3.5 h-3.5 text-[#AE1C3F] shrink-0"></i><span class="font-mono font-medium">${esc(timeStr)}</span></div>
                      <div class="flex items-start gap-1.5"><i data-lucide="${locIcon}" class="w-3.5 h-3.5 text-slate-400 mt-0.5 shrink-0"></i><span>${esc(r.dia_diem)}</span></div>
                      <div class="flex items-start gap-1.5"><i data-lucide="users" class="w-3.5 h-3.5 text-slate-400 mt-0.5 shrink-0"></i><span>${esc(r.doi_tuong)}</span></div>
                    </div>
                  </div>
                  <div class="pt-3 border-t border-slate-100 flex items-center justify-between text-xs tabular-nums">
                    <div class="flex gap-3 text-slate-600">
                      <span>TT: <strong class="text-slate-800">${fmtNum(r.kh_tt)}</strong></span>
                      <span>Online: <strong class="text-slate-800">${fmtNum(r.kh_on)}</strong></span>
                    </div>
                    <span class="px-2.5 py-1 rounded-lg bg-rose-50 text-[#AE1C3F] font-extrabold">Tổng KH: ${fmtNum(r.kh_all)}</span>
                  </div>
                </div>
              `;
            }).join("")}
          </div>
        </div>
      `).join("");

      refreshIcons();
    }

    // Export Excel
    document.getElementById("btn-export-excel").onclick = () => {
      if (CURRENT_TAB === "unit" || (CURRENT_SESSION && CURRENT_SESSION.role === "UNIT")) {
        if (!LAST_UNIT_EXPORT_ROWS.length) return;
        const maDv = document.getElementById("u-select-dv").value || "DonVi";
        const exportUnit = LAST_UNIT_EXPORT_ROWS.map(r => ({
          "Tháng": r.thang > 0 ? `T${String(r.thang).padStart(2, "0")}` : "Chờ lịch",
          "Thời Gian Học": fmtStudyTimeRange(r.ngay_bd, r.ngay_kt),
          "Mã Chương Trình": r.ma_ct,
          "Chương Trình Đào Tạo": r.ten_ct,
          "Mã Lớp": r.ma_lop,
          "Hình Thức": r.hinh_thuc,
          "Địa Điểm / Nền Tảng": r.dia_diem,
          "Đối Tượng Học Viên": r.doi_tuong,
          "KH Trực Tiếp": r.kh_tt,
          "KH Trực Tuyến": r.kh_on,
          "Tổng KH Lớp": r.kh_all
        }));
        const ws = XLSX.utils.json_to_sheet(exportUnit);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "KeHoach_DonVi_2026");
        XLSX.writeFile(wb, `KeHoach_DaoTao_${maDv}_2026.xlsx`);
        return;
      }

      if (!LAST_EXPORT_ROWS.length) return;
      const isUnitMode = GROUP_MODE === "unit";
      const exportData = LAST_EXPORT_ROWS.map(r => {
        const base = {
          "Mã Đơn Vị": r.ma_dv,
          "Tên Đơn Vị": r.ten_dv,
          "Khối / Khu Vực": r.khoi,
          "Chương Trình / Lớp": r.dimLabel,
          "KH Trực Tiếp": r.kh_tt,
          "KH Trực Tuyến": r.kh_on,
          "Tổng Kế Hoạch": r.kh_all,
          "TT Trực Tiếp": r.tt_tt,
          "TT Trực Tuyến": r.tt_on,
          "Tổng Thực Tế": r.tt_all,
          "Vắng (KH - TT)": r.vang,
          "Tỷ Lệ Tham Gia HV (%)": r.kh_all > 0 ? Number(r.rate.toFixed(2)) : 0
        };
        if (isUnitMode) {
          base["Số CT Kế Hoạch"] = r.ct_kh;
          base["Số CT Đã Tham Dự"] = r.ct_td;
          base["Số CT Ngoài KH"] = r.ct_oop;
          base["Tỷ Lệ Tham Dự Theo CT (%)"] = r.ct_kh > 0 ? Number(r.ct_rate.toFixed(2)) : 0;
        }
        return base;
      });
      const ws = XLSX.utils.json_to_sheet(exportData);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "BaoCao_DaoTao_2026");
      XLSX.writeFile(wb, "BaoCao_DaoTao_Agribank_2026.xlsx");
    };

    initApp();
  </script>
</body>
</html>
"""


def main():
    parser = argparse.ArgumentParser(description="Build Dashboard Đào tạo Agribank 2026 (index.html + data.json)")
    parser.add_argument("--source", default="Data 2026.xlsx", help="Đường dẫn file Data 2026.xlsx")
    parser.add_argument("--out-dir", default="KHDT", help="Thư mục xuất index.html và data.json")
    parser.add_argument("--auth-url", default="", help="Web App URL của Google Apps Script để bật chế độ đăng nhập phân quyền")
    parser.add_argument("--no-json", action="store_true", help="Không xuất data.json (và xóa data.json cũ) để bảo mật khi dùng Auth Backend")
    parser.add_argument("--logo", default="input/Logo.jpg", help="Đường dẫn file logo thương hiệu để nhúng vào Dashboard")
    args = parser.parse_args()
    process_excel_to_json(args.source, args.out_dir, auth_url=args.auth_url.strip(), write_json=not args.no_json, logo_path=args.logo)


if __name__ == "__main__":
    main()
