#!/usr/bin/env python3
"""
doi_chieu.py — Đối chiếu kế hoạch (plan) đã tạo với dữ liệu thực tế (actual)
từ Google Sheet "HGC Kết quả nhập liệu" (tab KetQua), áp dụng logic
actual+1 cho ngày kế tiếp — đúng theo BƯỚC 0 bắt buộc trong CLAUDE.md.

Chuẩn hoá lại phần trước đây làm bằng Python viết tay mỗi phiên
(xem _Giao Bang.md 2026-07-10, 2026-07-11) thành hàm dùng lại được,
để không phải suy nghĩ lại logic parse mỗi lần gọi kế hoạch mới.

⚠️ Cột trong sheet KetQua dựa theo mô tả đã xác nhận ở phiên 2026-07-10:
   "Người thực hiện1", "Ngày thực hiện", "Lệnh sản xuất", "Diễn giải"
   Nếu Google Sheet đổi tên cột, sửa CỘT_* bên dưới trước khi chạy.

Dùng làm module (import) hoặc CLI:
    python3 scripts/doi_chieu.py <ketqua.xlsx> <worker> <ngay_actual YYYY-MM-DD> \
        [--apply plans/mien-DDMMYYYY.json]

    Không có --apply → chỉ IN ra chỗ lệch, không sửa file (an toàn để xem trước).
    Có --apply       → tự vá file JSON kế hoạch ngày kế tiếp.
"""
import sys, re, json, argparse, datetime
from pathlib import Path

try:
    import pandas as pd
except ImportError:
    print("pip install pandas openpyxl"); sys.exit(1)

COT_NGUOI = "Người thực hiện1"
COT_NGAY = "Ngày thực hiện"
COT_LSX = "Lệnh sản xuất"
COT_BE = "Bể / xe"
COT_TRANG_THAI = "Trạng thái báo cáo"
COT_GHI_CHU = "Ghi chú"

# Bể ĐẶC BIỆT: Tim chốt 2026-09-17 (xem Nhật Ký Dự Đoán & Rút Kinh Nghiệm,
# mục "Quy tắc đã học" — "L219 sẽ tiếp tục cho đến khi Miên báo trong ghi
# chú là kết thúc") — KHÔNG áp CYCLE_MAX cho các bể này, chỉ dừng khi actual
# mới nhất có Ghi chú chứa "Kết thúc". Case khác (vd L203/L209 cũ) vẫn cần
# hỏi Tim riêng lẻ mỗi lần — KHÔNG tự thêm bể mới vào set này.
BE_KHONG_AP_CYCLE_MAX = {219}

# ⚠️ Sửa 2026-07-23: TRƯỚC ĐÂY suy bể từ regex trên "Diễn giải" (chỉ khớp
# mẫu cũ "Đảo trộn bể NNN (CKx)") — mẫu Diễn giải đã đổi thành "S-Đảo trộn
# {ck} ngày {ngày}" (không còn chữ "bể NNN"), khiến regex ÂM THẦM bỏ qua
# phần lớn bể (phát hiện thật: 16/22 bể hôm 23/07 không parse được, khiến
# WO 24/07 của Miên bị "đứng yên" ở nhiều bể thay vì +1 ngày — xem
# _Giao Bang.md 2026-07-23). Đọc thẳng cột "Bể / xe" (COT_BE, đã có sẵn
# trong sheet, đáng tin hơn text mô tả tự do) thay vì suy từ Diễn giải.
RE_BE_COT = re.compile(r"^[LT](\d+)$")
RE_LSX_DAO_TRON = re.compile(r"^S([1-7])(\d\d)$")

# Số ngày tối đa mỗi chu kỳ đảo trộn (giống tao_ke_hoach.py). Bể vượt quá
# max chu kỳ nếu +1 nghĩa là ĐÃ XONG chu kỳ — không tự đề xuất tiếp, Miên tự
# thêm mẻ mới qua nút ➕ trên app. Bug phát hiện 2026-07-11: bản đầu của hàm
# này thiếu check này, đề xuất nhầm 2 bể đã hết chu kỳ khi chạy thật lần đầu
# (bể 31 CK3 ngày 5→6, bể 191 CK5 ngày 5→6, cả hai vượt max=5) — xử lý tay
# lúc đó, vá thẳng vào đây để lần sau không lặp lại.
# Sửa 2026-07-21: vòng 1 đúng ra là 15→17 (S100-S117, 18 ngày con 0-17), không
# phải 15 — theo quy_trình vòng quay chượp chuẩn (xem
# 00 Context/Quy Trình Vòng Quay Chượp — Đảo Trộn Miên.md), Tim xác nhận trực
# tiếp. Vòng 2-7 vẫn đúng max=5 (S_00-S_05, 6 ngày con 0-5) như cũ.
CYCLE_MAX = {1: 17, 2: 5, 3: 5, 4: 5, 5: 5, 6: 5, 7: 5}


def doc_actual(ketqua_path, sheet_name="KetQua"):
    """Đọc sheet KetQua, chuẩn hoá kiểu ngày."""
    df = pd.read_excel(ketqua_path, sheet_name=sheet_name)
    df[COT_NGAY] = pd.to_datetime(df[COT_NGAY], errors="coerce")
    return df


def doi_chieu_dao_tron(df, worker, ngay_actual):
    """
    Đối chiếu nhóm 'đảo trộn' (Miên, mã LSX dạng S{ck}{ngày}).
    Trả về dict {bể: {"actual_lsx":..., "actual_ck":..., "actual_day":...,
                        "de_xuat_lsx_ngay_ke":...}}
    """
    ngay_actual = pd.Timestamp(ngay_actual)
    mask = (
        (df[COT_NGUOI] == worker)
        & (df[COT_NGAY].dt.date == ngay_actual.date())
        & (df[COT_LSX].astype(str).str.match(RE_LSX_DAO_TRON))
    )
    rows = df[mask]
    if rows.empty:
        print(f"  ⚠️  Không có dữ liệu actual cho {worker} ngày {ngay_actual.date()}")
        return {}

    ket_qua = {}
    for _, row in rows.iterrows():
        be_col = row.get(COT_BE)
        if pd.isna(be_col):
            continue
        m_be = RE_BE_COT.match(str(be_col).strip())
        if not m_be:
            continue  # dòng không parse được bể — bỏ qua, không đoán
        be = int(m_be.group(1))

        lsx = str(row[COT_LSX]).strip()
        m_lsx = RE_LSX_DAO_TRON.match(lsx)
        if not m_lsx:
            continue
        ck, ngay = int(m_lsx.group(1)), int(m_lsx.group(2))
        # ⚠️ Thêm 2026-07-23: Miên có thể chọn "skip" (bỏ qua, không thật sự
        # đảo trộn hôm đó) thay vì "done" — cột "Trạng thái báo cáo". Phát
        # hiện thật: 6 bể (L015,019,029,035,036,037) Miên chọn skip liên
        # tiếp 22-23/07, nhưng code cũ vẫn coi như "done" và tự +1 đều đặn
        # → kế hoạch 24/07 sai (Miên KHÔNG hề đảo trộn 2 ngày liền). Nếu
        # trạng thái mới nhất trong ngày là "skip" → KHÔNG đề xuất +1, đánh
        # dấu để xoá khỏi plan (giống hệt "hết chu kỳ" — Miên tự thêm lại
        # qua nút ➕ khi tiếp tục thật).
        trang_thai = str(row.get(COT_TRANG_THAI, "")).strip().lower()
        bi_skip = trang_thai == "skip"

        # 1 bể có thể có nhiều dòng actual trong ngày — giữ lệnh có ngày lớn nhất
        prev = ket_qua.get(be)
        if prev is None or ngay > prev["actual_day"]:
            ngay_ke = ngay + 1
            ghi_chu = str(row.get(COT_GHI_CHU, "") or "").strip().lower()
            ket_thuc_ghi_chu = "kết thúc" in ghi_chu
            if be in BE_KHONG_AP_CYCLE_MAX:
                # Bể đặc biệt: BỎ QUA CYCLE_MAX hoàn toàn, chỉ dừng khi có Ghi chú.
                het_chu_ky = ket_thuc_ghi_chu
            else:
                # ⚠️ Sửa 2026-12-03 (Tim chốt "Kết thúc thì dừng" sau 2 lần hỏi
                # riêng lẻ bể79 02/12 và bể82 03/12 — cùng 1 mẫu: done ở ngày11,
                # còn xa CYCLE_MAX=17 của ck1, nhưng Miên tự ghi "Kết thúc" để
                # báo dừng sớm hơn max. Trước đây chỉ bể trong BE_KHONG_AP_CYCLE_MAX
                # mới được tôn trọng Ghi chú "Kết thúc"; nay áp dụng CHO MỌI bể —
                # Ghi chú "Kết thúc" luôn thắng, dù chưa chạm CYCLE_MAX):
                het_chu_ky = ket_thuc_ghi_chu or (ngay_ke > CYCLE_MAX.get(ck, 5))
            ket_qua[be] = {
                "actual_lsx": lsx,
                "actual_ck": ck,
                "actual_day": ngay,
                "het_chu_ky": het_chu_ky or bi_skip,
                "bi_skip": bi_skip,
                # None nếu hết chu kỳ HOẶC bị skip — KHÔNG đề xuất, Miên tự
                # thêm/tiếp tục qua nút ➕ khi thật sự làm lại
                "de_xuat_lsx_ngay_ke": None if (het_chu_ky or bi_skip) else f"S{ck}{ngay_ke:02d}",
            }
    n_skip = sum(1 for v in ket_qua.values() if v.get("bi_skip"))
    if n_skip:
        print(f"  ⏭️  {n_skip} bể Miên chọn SKIP hôm nay — không đề xuất +1, đánh dấu xoá khỏi plan: "
              f"{[be for be, v in ket_qua.items() if v.get('bi_skip')]}")
    n_het = sum(1 for v in ket_qua.values() if v["het_chu_ky"])
    if n_het:
        print(f"  ℹ️  {n_het} bể đã hết chu kỳ (ngày kế > max cho phép) — không đề xuất, Miên tự thêm qua nút ➕: "
              f"{[be for be, v in ket_qua.items() if v['het_chu_ky']]}")
    return ket_qua


def so_voi_plan(ket_qua, plan_path):
    """So đề xuất actual+1 với plan JSON đang có sẵn cho ngày kế tiếp.
    Trả về list các bể lệch: [{"be":..., "plan_lsx":..., "de_xuat":...}]
    Bể hết chu kỳ (de_xuat=None): nếu vẫn còn task trong plan cũ → báo "cần xoá"
    (task["_xoa"]=True); nếu không có task thì bỏ qua, không có gì để làm."""
    plan_path = Path(plan_path)
    if not plan_path.exists():
        print(f"  ⚠️  Chưa có file plan {plan_path} — không so được, chỉ in đề xuất")
        return [{"be": be, "plan_lsx": None, "de_xuat": v["de_xuat_lsx_ngay_ke"]}
                for be, v in ket_qua.items() if not v["het_chu_ky"]]

    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    # map bể (từ be_nhan dạng "L148") -> task
    task_by_be = {}
    for t in plan.get("tasks", []):
        m = re.match(r"^[LT](\d+)$", str(t.get("be_nhan", "")))
        if m:
            task_by_be[int(m.group(1))] = t

    lech = []
    for be, v in ket_qua.items():
        task = task_by_be.get(be)
        if v["het_chu_ky"]:
            if task is not None:
                lech.append({"be": be, "plan_lsx": task["lsx"], "de_xuat": None,
                             "task": task, "xoa": True})
            continue  # không có task và hết chu kỳ -> không có gì để làm
        plan_lsx = task["lsx"] if task else None
        if plan_lsx != v["de_xuat_lsx_ngay_ke"]:
            lech.append({"be": be, "plan_lsx": plan_lsx, "de_xuat": v["de_xuat_lsx_ngay_ke"], "task": task, "xoa": False})
    return lech


def ap_dung(lech, plan_path):
    """Vá trực tiếp các bể lệch vào file plan JSON (sửa field 'lsx' + mô tả,
    hoặc XOÁ hẳn task nếu bể đã hết chu kỳ — item có 'xoa': True)."""
    plan_path = Path(plan_path)
    plan = json.loads(plan_path.read_text(encoding="utf-8"))
    task_by_be = {}
    for t in plan.get("tasks", []):
        m = re.match(r"^[LT](\d+)$", str(t.get("be_nhan", "")))
        if m:
            task_by_be[int(m.group(1))] = t

    def _be_cua_task(t):
        m = re.match(r"^[LT](\d+)$", str(t.get("be_nhan", "")))
        return int(m.group(1)) if m else None

    be_can_xoa = {item["be"] for item in lech if item.get("xoa")}
    if be_can_xoa:
        plan["tasks"] = [t for t in plan["tasks"] if _be_cua_task(t) not in be_can_xoa]
        print(f"  🗑️  Đã xoá {len(be_can_xoa)} bể hết chu kỳ khỏi plan: {sorted(be_can_xoa)} (Miên tự thêm mẻ mới qua ➕ nếu có)")
        lech = [item for item in lech if not item.get("xoa")]

    # ⚠️ Sửa 2026-12-03 (Tim: "Sao việc hôm nay chỉ có2 việc. Các việc Miên
    # đã thêm thì tạo tiếp" — sau khi 20 bể Miên tự thêm (➕, tự thêm="x")
    # báo actual "done" 02/12 nhưng KHÔNG được đưa vào WO03/12 vì code cũ bỏ
    # qua mọi bể chưa có task sẵn trong plan, bắt Miên phải tự bấm➕ lại MỖI
    # NGÀY cho cùng1 bể — sai nguyên tắc "giảm thao tác công nhân" của dự án.
    # Từ nay: bể tự thêm, một khi đã có actual "done" (không skip, chưa hết
    # chu kỳ), được TẠO TIẾP thành task mới trong plan ngày kế — chỉ cần Miên
    # bấm➕ MỘT LẦN khi bắt đầu mẻ mới, các ngày sau tự động +1 như bể thường.
    id_so_max = 0
    for t in plan.get("tasks", []):
        m_id = re.match(r"^t(\d+)$", str(t.get("id", "")))
        if m_id:
            id_so_max = max(id_so_max, int(m_id.group(1)))

    n_sua = 0
    n_them = 0
    for item in lech:
        be, de_xuat = item["be"], item["de_xuat"]
        task = task_by_be.get(be)
        m = re.match(r"^S(\d)(\d\d)$", de_xuat)
        if not m:
            continue
        ck, ngay = int(m.group(1)), int(m.group(2))
        if task is None:
            # Bể tự thêm (chưa có task sẵn) — tạo mới, tiếp tục theo dõi từ nay
            id_so_max += 1
            plan["tasks"].append({
                "id": f"t{id_so_max}",
                "nguoi": "Mien",
                "lsx": de_xuat,
                "mo_ta": f"S-Đảo trộn {ck} ngày {ngay}",
                "be_cap": f"T{be:03d}",
                "be_nhan": f"L{be:03d}",
                "luong_dk": 0,
                "dvt": "lít",
                "cong": 5.0,
                "group": "S_gai_nen",
            })
            n_them += 1
            continue
        task["lsx"] = de_xuat
        if "(CK" in task.get("mo_ta", ""):
            task["mo_ta"] = re.sub(r"\(CK\d\)", f"(CK{ck})", task["mo_ta"])
        else:
            # Regenerate đúng công thức tao_ke_hoach.py — tránh mô tả "ngày X"
            # bị lệch khỏi mã LSX thật sau nhiều lần vá (phát hiện 2026-07-30:
            # S109 nhưng mô tả cũ ghi "ngày 5" thay vì "ngày 9").
            task["mo_ta"] = f"S-Đảo trộn {ck} ngày {ngay}"
        n_sua += 1
    if n_them:
        print(f"  ➕ Đã tạo tiếp {n_them} bể tự thêm (lần đầu vào WO, từ nay tự+1 như bể thường)")

    plan_path.write_text(json.dumps(plan, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"  ✅ Đã vá {n_sua} + tạo mới {n_them} = {n_sua + n_them}/{len(lech)} bể vào {plan_path.name}")
    return n_sua + n_them


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("ketqua_xlsx")
    ap.add_argument("worker")
    ap.add_argument("ngay_actual")
    ap.add_argument("--apply", metavar="PLAN_JSON", default=None)
    ap.add_argument("--sheet", default="KetQua")
    args = ap.parse_args()

    print(f"📊 Đọc {args.ketqua_xlsx} (sheet {args.sheet})...")
    df = doc_actual(args.ketqua_xlsx, args.sheet)

    ket_qua = doi_chieu_dao_tron(df, args.worker, args.ngay_actual)
    print(f"  → {len(ket_qua)} bể có actual ngày {args.ngay_actual}")

    if args.apply:
        lech = so_voi_plan(ket_qua, args.apply)
        if not lech:
            print(f"  ✅ {args.apply}: KHỚP HOÀN TOÀN — không cần sửa")
        else:
            print(f"  ⚠️  {len(lech)} bể lệch:")
            for item in lech:
                if item.get("xoa"):
                    print(f"     bể {item['be']:>3}: plan={item['plan_lsx']} → HẾT CHU KỲ, cần xoá khỏi plan")
                else:
                    print(f"     bể {item['be']:>3}: plan={item['plan_lsx']} → đề xuất={item['de_xuat']}")
            ap_dung(lech, args.apply)
    else:
        for be, v in sorted(ket_qua.items()):
            if v["het_chu_ky"]:
                print(f"  bể {be:>3}: actual={v['actual_lsx']} → HẾT CHU KỲ, không đề xuất (Miên tự thêm mẻ mới)")
            else:
                print(f"  bể {be:>3}: actual={v['actual_lsx']} → đề xuất ngày kế={v['de_xuat_lsx_ngay_ke']}")


if __name__ == "__main__":
    main()
