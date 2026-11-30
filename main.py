import os
import re
import shutil
import tempfile
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation
import pandas as pd
from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.templating import Jinja2Templates

# Safely detect optional server-side PDF engines at module load time
PDF_ENGINE = "none"
try:
    import weasyprint
    PDF_ENGINE = "weasyprint"
except Exception:
    try:
        from xhtml2pdf import pisa
        PDF_ENGINE = "xhtml2pdf"
    except Exception:
        PDF_ENGINE = "none"

app = FastAPI(title="SGTB Khalsa College - Seating Plan & Memo Generator")

BASE_DIR = Path(__file__).resolve().parent
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))


# ==============================================================================
# CORE HELPER & ALLOCATION LOGIC (Preserved & Hardened from v3.0)
# ==============================================================================

def format_present_rolls_chunks(roll_list):
    if not roll_list:
        return [], 0

    cleaned_rolls = []
    for r in roll_list:
        if r is not None and str(r).strip() != "" and str(r).strip().lower() != "nan":
            try:
                cleaned_rolls.append(int(float(r)))
            except ValueError:
                cleaned_rolls.append(str(r).strip())

    if not cleaned_rolls:
        return [], 0

    sorted_rolls = sorted([int(r) for r in cleaned_rolls if isinstance(r, int)])
    str_rolls = sorted([str(r) for r in cleaned_rolls if not isinstance(r, int)])

    chunks = []
    if sorted_rolls:
        current_chunk = [sorted_rolls[0]]
        for r in sorted_rolls[1:]:
            if r == current_chunk[-1] + 1:
                current_chunk.append(r)
            else:
                chunks.append(current_chunk)
                current_chunk = [r]
        chunks.append(current_chunk)

    formatted_chunks = []
    total_count = len(sorted_rolls) + len(str_rolls)

    for chunk in chunks:
        if len(chunk) == 1:
            range_str = f"{chunk[0]}"
        else:
            start_str = str(chunk[0])
            end_str = str(chunk[-1])
            if start_str[:-2] == end_str[:-2] and len(start_str) > 2:
                short_end = end_str[-2:]
                range_str = f"{start_str}-{short_end}"
            else:
                range_str = f"{start_str}-{end_str}"
        formatted_chunks.append({
            "range": range_str,
            "count": f"{len(chunk):02d}",
            "num_count": len(chunk),
        })

    for s in str_rolls:
        formatted_chunks.append({
            "range": str(s),
            "count": "01",
            "num_count": 1,
        })

    return formatted_chunks, total_count


def get_sorted_rolls(roll_list):
    if not roll_list:
        return []
    cleaned = [
        str(r).strip()
        for r in roll_list
        if r is not None and str(r).strip() != "" and str(r).strip().lower() != "nan"
    ]
    if not cleaned:
        return []
    try:
        sorted_rolls = sorted([int(float(r)) for r in cleaned if r.replace(".", "", 1).isdigit()])
        str_rolls = sorted([r for r in cleaned if not r.replace(".", "", 1).isdigit()])
        return [str(r) for r in sorted_rolls] + str_rolls
    except Exception:
        return sorted(cleaned)


def format_absent_rolls(roll_list):
    sorted_list = get_sorted_rolls(roll_list)
    return ", ".join(sorted_list) if sorted_list else "None"


def is_student_roll(val):
    if val is None:
        return False
    val_str = str(val).strip()
    if val_str == "" or val_str == "Vacant Buffer":
        return False
    if "\n" in val_str:
        parts = val_str.split("\n", 1)
        return len(parts) == 2 and parts[1].strip() != ""
    if val_str.endswith(")") and " (" in val_str:
        return False
    return True


def is_split_class_change_seat(val):
    if val is None:
        return False
    val_str = str(val).strip()
    if val_str == "Vacant Buffer" or "\n" not in val_str:
        return False
    parts = val_str.split("\n", 1)
    return len(parts) == 2 and parts[0].strip() != "" and parts[1].strip() != ""


def split_class_change_parts(val):
    if not is_split_class_change_seat(val):
        return ("", str(val).strip() if val is not None else "")
    upper, lower = str(val).strip().split("\n", 1)
    return (upper.strip(), lower.strip())


def normalize_class_for_conflict(cls_val):
    if not cls_val:
        return ""
    s = str(cls_val).strip().lower()
    s = re.sub(r"\(\s*(major|minor)\s*\)", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\b(major|minor)\b", "", s, flags=re.IGNORECASE)
    s = re.sub(r"\(\s*\)", "", s)
    s = re.sub(r"\s+", " ", s).strip(" -–—/(),")
    return s


def parse_class_and_subject_from_cell(val):
    if val is None:
        return (None, None)
    s = str(val).strip()
    if not s or s == "Vacant Buffer":
        return (None, None)

    if is_split_class_change_seat(s):
        s, _ = split_class_change_parts(s)

    if s.endswith(")") and " (" in s:
        depth = 0
        open_idx = -1
        for idx in range(len(s) - 1, -1, -1):
            ch = s[idx]
            if ch == ")":
                depth += 1
            elif ch == "(":
                depth -= 1
                if depth == 0:
                    open_idx = idx
                    break
        if open_idx > 0 and s[open_idx - 1] == " ":
            cls_clean = s[: open_idx - 1].replace("\n", " ").strip()
            subj_clean = s[open_idx + 1 : -1].strip()
            return (cls_clean or None, subj_clean or None)
        cls_part, subj_part = s.rsplit(" (", 1)
        return (cls_part.replace("\n", " ").strip() or None, subj_part[:-1].strip() or None)

    if "\n" in s:
        parts = s.split("\n", 1)
        return (parts[0].strip() or None, parts[1].strip().strip("()") or None)

    return (s, None)


def prepare_sorted_streams(df_students: pd.DataFrame):
    df = df_students.copy()
    df["_norm_class"] = df["Class"].apply(normalize_class_for_conflict)
    df["_class_total_count"] = df.groupby("_norm_class")["ROLL_NUMBER"].transform("count")

    def _mm_rank(subj_val):
        s = str(subj_val or "").lower()
        if "major" in s:
            return 0
        if "minor" in s:
            return 1
        return 2

    def _roll_sort_key(r_val):
        s = str(r_val).strip()
        try:
            return (0, int(float(s)), s)
        except ValueError:
            return (1, 0, s)

    df["_mm_rank"] = df["Subject"].apply(_mm_rank)
    df["_roll_key"] = df["ROLL_NUMBER"].apply(_roll_sort_key)

    df = df.sort_values(
        by=["_class_total_count", "_norm_class", "Class", "_mm_rank", "Subject", "_roll_key"],
        ascending=[False, True, True, True, True, True],
    ).reset_index(drop=True)

    streams = []
    for (norm_cls, cls, subj), group in df.groupby(["_norm_class", "Class", "Subject"], sort=False):
        class_tot = int(group["_class_total_count"].iloc[0])
        streams.append({
            "class": cls,
            "norm_class": norm_cls,
            "subject": subj,
            "class_total_strength": class_tot,
            "rolls": group["ROLL_NUMBER"].tolist(),
            "pointer": 0,
        })

    streams.sort(
        key=lambda s: (s["class_total_strength"], len(s["rolls"]), s["norm_class"], s["subject"]),
        reverse=True,
    )
    return streams


def _stream_display_label(stream, header_sep=" "):
    return f"{stream['class']}{header_sep}({stream['subject']})"


def _next_unplaced_stream_for_rank(streams, target_rank):
    for s in streams:
        if s.get("class_rank") == target_rank and s["pointer"] < len(s["rolls"]):
            return s
    return None


def _fill_row_slots_with_stream(
    col_cells, max_bench, stream, header_sep=" ", room_class_counts=None, last_row_cls_norm=None
):
    stream_cls_norm = normalize_class_for_conflict(stream["class"])
    prev_cls_norm = last_row_cls_norm or ""

    while len(col_cells) <= max_bench and stream["pointer"] < len(stream["rolls"]):
        roll_val = stream["rolls"][stream["pointer"]]
        stream["pointer"] += 1

        if len(col_cells) == 1:
            col_cells[0] = _stream_display_label(stream, header_sep=header_sep)
            col_cells.append(roll_val)
            prev_cls_norm = stream_cls_norm
        else:
            prev_val = col_cells[-1]
            prev_is_vacant = prev_val is None or str(prev_val).strip() in ("", "Vacant Buffer")
            if prev_is_vacant or (prev_cls_norm != stream_cls_norm):
                lbl_upper = _stream_display_label(stream, header_sep=header_sep)
                col_cells.append(f"{lbl_upper}\n{str(roll_val).strip()}")
            else:
                col_cells.append(roll_val)
            prev_cls_norm = stream_cls_norm

        if room_class_counts is not None:
            key = (stream["class"], stream["subject"])
            room_class_counts[key] = room_class_counts.get(key, 0) + 1

    return prev_cls_norm


def _stream_from_cell_value(cell_val, streams):
    if cell_val is None:
        return None
    s_txt = str(cell_val).strip()
    if not s_txt or s_txt == "Vacant Buffer":
        return None
    c_name, subj_name = parse_class_and_subject_from_cell(s_txt)
    c_norm = normalize_class_for_conflict(c_name) if c_name else ""
    subj_low = (subj_name or "").strip().lower()
    if c_norm:
        for s in streams:
            if s["norm_class"] == c_norm and (
                not subj_low or subj_low in str(s["subject"] or "").lower()
            ):
                return s
        for s in streams:
            if s["norm_class"] == c_norm:
                return s
    _, lower_roll = split_class_change_parts(s_txt)
    roll_cand = lower_roll.replace("────────", "").strip()
    for s in streams:
        for r in s["rolls"]:
            if str(r).strip() == roll_cand:
                return s
    return None


def compute_room_class_counts_from_layout(room_layout, streams=None, fallback_counts=None):
    computed_counts = {}
    if not room_layout:
        return dict(fallback_counts) if fallback_counts else {}

    for _, col_vals in room_layout.items():
        if not col_vals:
            continue
        hdr_val = col_vals[0]
        active_cls, active_subj = parse_class_and_subject_from_cell(hdr_val)
        active_stream = _stream_from_cell_value(hdr_val, streams) if streams else None
        if active_stream:
            active_cls = active_stream["class"]
            active_subj = active_stream["subject"]

        for cell_val in col_vals[1:]:
            if not is_student_roll(cell_val):
                continue

            seat_stream = (
                _stream_from_cell_value(cell_val, streams)
                if streams and is_split_class_change_seat(cell_val)
                else None
            )
            if seat_stream:
                active_cls = seat_stream["class"]
                active_subj = seat_stream["subject"]
            elif is_split_class_change_seat(cell_val):
                det_cls, det_subj = parse_class_and_subject_from_cell(cell_val)
                if det_cls:
                    active_cls = det_cls
                if det_subj:
                    active_subj = det_subj

            if not active_cls and streams:
                _, lower_roll = split_class_change_parts(cell_val)
                roll_str = str(lower_roll).replace("────────", "").strip()
                for s in streams:
                    if any(str(r).strip() == roll_str for r in s["rolls"]):
                        active_cls = s["class"]
                        active_subj = s["subject"]
                        break

            final_cls = active_cls or "Unknown Class"
            final_subj = active_subj if active_subj is not None else ""
            key = (final_cls, final_subj)
            computed_counts[key] = computed_counts.get(key, 0) + 1

    if not computed_counts and fallback_counts:
        return dict(fallback_counts)

    return computed_counts


def allocate_all_rooms_strict_parity(streams, df_rooms, header_sep=" "):
    total_students = sum(len(s["rolls"]) - s["pointer"] for s in streams)

    unique_norm_classes = []
    for s in sorted(
        streams, key=lambda x: (-x["class_total_strength"], x["norm_class"], x["subject"])
    ):
        if s["norm_class"] not in unique_norm_classes:
            unique_norm_classes.append(s["norm_class"])

    rank_map = {norm_cls: idx for idx, norm_cls in enumerate(unique_norm_classes)}
    for s in streams:
        s["class_rank"] = rank_map.get(s["norm_class"], 999)

    df_rooms_sorted = df_rooms.copy()
    df_rooms_sorted["_rows_int"] = df_rooms_sorted["Rows"].astype(int)
    df_rooms_sorted["_cols_int"] = df_rooms_sorted["Columns"].astype(int)
    df_rooms_sorted["_cap_int"] = df_rooms_sorted["_rows_int"] * df_rooms_sorted["_cols_int"]
    df_rooms_sorted["_room_orig_order"] = range(len(df_rooms_sorted))
    df_rooms_sorted = df_rooms_sorted.sort_values(
        by=["_cap_int", "_rows_int", "_cols_int", "_room_orig_order"],
        ascending=[False, False, False, True],
    ).reset_index(drop=True)

    selected_room_rows = []
    running_cap = 0
    for _, room_info in df_rooms_sorted.iterrows():
        selected_room_rows.append(room_info)
        running_cap += int(room_info["_cap_int"])
        if running_cap >= total_students:
            break

    rooms_state = []
    for room_info in selected_room_rows:
        room_no = room_info["Room"]
        num_rows = int(room_info["Rows"])
        max_bench = int(room_info["Columns"])
        row_dict = {
            f"Row {r_idx}": ["Vacant Buffer"] + ["Vacant Buffer"] * max_bench
            for r_idx in range(1, num_rows + 1)
        }
        rooms_state.append({
            "room_no": room_no,
            "num_rows": num_rows,
            "max_bench": max_bench,
            "layout": row_dict,
            "class_counts": {},
        })

    current_rank = 0
    max_rank = max((s.get("class_rank", 0) for s in streams), default=0)

    # Odd rows first across selected rooms
    for rm in rooms_state:
        max_bench = rm["max_bench"]
        for r_idx in range(1, rm["num_rows"] + 1):
            if r_idx % 2 == 1:
                col_cells = [None]
                last_cls_norm = None
                while len(col_cells) <= max_bench:
                    st = None
                    while current_rank <= max_rank:
                        st = _next_unplaced_stream_for_rank(streams, current_rank)
                        if st is not None:
                            break
                        current_rank += 1
                    if st is None:
                        break
                    last_cls_norm = _fill_row_slots_with_stream(
                        col_cells,
                        max_bench,
                        st,
                        header_sep=header_sep,
                        room_class_counts=rm["class_counts"],
                        last_row_cls_norm=last_cls_norm,
                    )
                if len(col_cells) > 1:
                    while len(col_cells) <= max_bench:
                        col_cells.append("Vacant Buffer")
                    rm["layout"][f"Row {r_idx}"] = col_cells

    # Even rows second
    for rm in rooms_state:
        if not any(s["pointer"] < len(s["rolls"]) for s in streams):
            break
        max_bench = rm["max_bench"]
        for r_idx in range(1, rm["num_rows"] + 1):
            if r_idx % 2 == 0:
                if not any(s["pointer"] < len(s["rolls"]) for s in streams):
                    break
                col_cells = [None]
                last_cls_norm = None
                while len(col_cells) <= max_bench:
                    st = None
                    while current_rank <= max_rank:
                        st = _next_unplaced_stream_for_rank(streams, current_rank)
                        if st is not None:
                            break
                        current_rank += 1
                    if st is None:
                        rem = [s for s in streams if s["pointer"] < len(s["rolls"])]
                        if not rem:
                            break
                        rem.sort(
                            key=lambda s: (
                                -s["class_total_strength"],
                                s["class_rank"],
                                s["subject"],
                            )
                        )
                        st = rem[0]
                    last_cls_norm = _fill_row_slots_with_stream(
                        col_cells,
                        max_bench,
                        st,
                        header_sep=header_sep,
                        room_class_counts=rm["class_counts"],
                        last_row_cls_norm=last_cls_norm,
                    )
                if len(col_cells) > 1:
                    while len(col_cells) <= max_bench:
                        col_cells.append("Vacant Buffer")
                    rm["layout"][f"Row {r_idx}"] = col_cells

    # Fill any remaining Vacant Buffer seats
    for rm in rooms_state:
        if not any(s["pointer"] < len(s["rolls"]) for s in streams):
            break
        max_bench = rm["max_bench"]
        for r_idx in range(1, rm["num_rows"] + 1):
            if not any(s["pointer"] < len(s["rolls"]) for s in streams):
                break
            row_cells = rm["layout"][f"Row {r_idx}"]
            for b_pos in range(1, max_bench + 1):
                if not any(s["pointer"] < len(s["rolls"]) for s in streams):
                    break
                cur_val = row_cells[b_pos] if b_pos < len(row_cells) else "Vacant Buffer"
                if cur_val is None or str(cur_val).strip() in ("", "Vacant Buffer"):
                    rem = [s for s in streams if s["pointer"] < len(s["rolls"])]
                    rem.sort(
                        key=lambda s: (-s["class_total_strength"], s["class_rank"], s["subject"])
                    )
                    st = rem[0]
                    roll_val = st["rolls"][st["pointer"]]
                    st["pointer"] += 1
                    key = (st["class"], st["subject"])
                    rm["class_counts"][key] = rm["class_counts"].get(key, 0) + 1

                    if row_cells[0] in (None, "Vacant Buffer"):
                        row_cells[0] = _stream_display_label(st, header_sep=header_sep)
                        row_cells[b_pos] = roll_val
                    else:
                        lbl_upper = _stream_display_label(st, header_sep=header_sep)
                        row_cells[b_pos] = f"{lbl_upper}\n{str(roll_val).strip()}"

    allocated_rooms = []
    for rm in rooms_state:
        reconciled_counts = compute_room_class_counts_from_layout(
            rm["layout"], streams=streams, fallback_counts=rm["class_counts"]
        )
        rm["class_counts"] = reconciled_counts
        if sum(rm["class_counts"].values()) > 0:
            allocated_rooms.append((rm["room_no"], rm["layout"], rm["class_counts"]))

    return allocated_rooms


def is_student_absent(absent_val):
    if absent_val is None or pd.isna(absent_val):
        return False
    return str(absent_val).strip().lower() in ("yes", "y")


def load_and_validate_inputs(input_path: str, rooms_path: Optional[str] = None):
    df_students = pd.read_excel(input_path)
    df_students.columns = [str(c).strip() for c in df_students.columns]
    for req_col in ("Class", "Subject", "ROLL_NUMBER"):
        if req_col not in df_students.columns:
            raise ValueError(
                f"Students Excel is missing required column '{req_col}'. Found: {list(df_students.columns)}"
            )

    df_students["Class"] = df_students["Class"].astype(str).str.strip()
    df_students["Subject"] = df_students["Subject"].astype(str).str.strip()
    if "Absent" not in df_students.columns:
        df_students["Absent"] = None

    df_rooms = None
    if rooms_path:
        df_rooms = pd.read_excel(rooms_path)
        df_rooms.columns = [str(c).strip() for c in df_rooms.columns]
        for req_col in ("Room", "Rows", "Columns"):
            if req_col not in df_rooms.columns:
                raise ValueError(
                    f"Rooms Excel is missing required column '{req_col}'. Found: {list(df_rooms.columns)}"
                )
        df_rooms["Room_Capacity"] = df_rooms["Rows"].astype(int) * df_rooms["Columns"].astype(int)
        df_rooms["_orig_idx"] = range(len(df_rooms))
        df_rooms = (
            df_rooms.sort_values(
                by=["Room_Capacity", "Rows", "Columns", "_orig_idx"],
                ascending=[False, False, False, True],
            )
            .drop(columns=["_orig_idx"])
            .reset_index(drop=True)
        )
        total_students = len(df_students)
        total_capacity = int(df_rooms["Room_Capacity"].sum())
        if total_students > total_capacity:
            raise ValueError(
                f"INSUFFICIENT CAPACITY: Total students ({total_students}) exceeds combined room capacity ({total_capacity})."
            )

    return df_students, df_rooms


# ==============================================================================
# HTML BUILDERS (Used for Instant Web Print-to-PDF & Server PDF Generation)
# ==============================================================================

def build_seating_plan_html(
    input_path: str,
    rooms_path: str,
    exam_name: str,
    exam_center: str,
    exam_date: str,
    exam_time: str,
    auto_print: bool = True,
) -> str:
    college_name = "ਸ੍ਰੀ ਗੁਰੂ ਤੇਗ ਬਹਾਦਰ ਖਾਲਸਾ ਕਾਲਜ, ਸ੍ਰੀ ਅਨੰਦਪੁਰ ਸਾਹਿਬ (ਰੋਪੜ)"
    df_students, df_rooms = load_and_validate_inputs(input_path, rooms_path)
    streams = prepare_sorted_streams(df_students)
    allocated_rooms = allocate_all_rooms_strict_parity(streams, df_rooms, header_sep=" ")

    pages_html = []
    cumulative_students = 0
    total_allocated_rooms = len(allocated_rooms)

    for room_idx, (room_no, room_layout, room_class_counts) in enumerate(allocated_rooms):
        is_last_room = room_idx == total_allocated_rooms - 1
        prev_cumulative = cumulative_students
        room_student_total = sum(room_class_counts.values())
        cumulative_students += room_student_total

        max_len = max(len(v) for v in room_layout.values()) if room_layout else 0
        col_keys = list(room_layout.keys())

        th_r2 = "<th>S.No.</th>"
        for ck in col_keys:
            c_vals = room_layout[ck]
            hdr_text = c_vals[0] if len(c_vals) > 0 and c_vals[0] is not None else ""
            if str(hdr_text).strip() == "Vacant Buffer":
                th_r2 += "<th class='buffer-cell'>Vacant Buffer</th>"
            else:
                th_r2 += f"<th>{str(hdr_text).replace(chr(10), '<br>')}</th>"

        table_rows = ""
        for r_idx in range(1, max_len):
            row_cells = f"<td>{r_idx}</td>"
            for ck in col_keys:
                col_vals = room_layout[ck]
                val = col_vals[r_idx] if r_idx < len(col_vals) and col_vals[r_idx] is not None else ""
                if str(val).strip() == "Vacant Buffer":
                    row_cells += "<td class='buffer-cell'>Vacant Buffer</td>"
                elif is_split_class_change_seat(val):
                    upper_lbl, lower_roll = split_class_change_parts(val)
                    row_cells += (
                        f"<td class='split-seat-cell'>"
                        f"<div class='split-upper'>{upper_lbl}</div>"
                        f"<div class='split-lower'>{lower_roll}</div>"
                        f"</td>"
                    )
                else:
                    row_cells += f"<td>{val}</td>"
            table_rows += f"<tr>{row_cells}</tr>"

        total_cells = "<td>Total</td>"
        total_room_students = 0
        for ck in col_keys:
            col_data = room_layout[ck]
            student_count = sum(1 for x in col_data[1:] if is_student_roll(x))
            total_room_students += student_count
            total_cells += f"<td><b>{student_count}</b></td>"
        table_rows += f"<tr class='total-tr'>{total_cells}</tr>"

        summary_rows = ""
        for (cls, subj), count in room_class_counts.items():
            if count > 0:
                summary_rows += f"<tr><td>{cls}</td><td>{subj}</td><td>{count}</td><td></td><td></td></tr>"

        carry_forward_html = ""
        if room_idx > 0:
            carry_forward_html += (
                f"<tr class='cf-tr'><td><b>Carried Forward (Prev. Rooms)</b></td><td></td>"
                f"<td><b>{prev_cumulative}</b></td><td></td><td></td></tr>"
            )
        if is_last_room:
            carry_forward_html += (
                f"<tr class='grand-total-tr'><td><b>GRAND TOTAL (All Rooms)</b></td><td></td>"
                f"<td><b>{cumulative_students}</b></td><td></td><td></td></tr>"
            )
        else:
            carry_forward_html += (
                f"<tr class='cf-tr'><td><b>Cumulative Total (Carried Forward)</b></td><td></td>"
                f"<td><b>{cumulative_students}</b></td><td></td><td></td></tr>"
            )

        page_html = f"""
        <div class="seating-page">
            <div>
                <div class="college-header">
                    <div class="college-title">{college_name}</div>
                    <div class="exam-title">Examination: {exam_name}</div>
                    <div class="center-title">Center: {exam_center}</div>
                    <table class="meta-bar">
                        <tr>
                            <td style="text-align:left; width:33%;"><b>Room No:</b> {room_no}</td>
                            <td style="text-align:center; width:34%;"><b>Date of Exam:</b> {exam_date}</td>
                            <td style="text-align:right; width:33%;"><b>Timing:</b> {exam_time}</td>
                        </tr>
                    </table>
                </div>

                <div class="table-container">
                    <table class="seating-table">
                        <thead><tr>{th_r2}</tr></thead>
                        <tbody>{table_rows}</tbody>
                    </table>
                </div>

                <div class="summary-section">
                    <div class="summary-title">--- Class-wise Attendance Summary ---</div>
                    <table class="summary-table">
                        <thead>
                            <tr><th>Class</th><th>Subject</th><th>Total Students</th><th>Absent</th><th>Present</th></tr>
                        </thead>
                        <tbody>
                            {summary_rows}
                            <tr class="total-tr"><td><b>Room Total</b></td><td></td><td><b>{total_room_students}</b></td><td></td><td></td></tr>
                            {carry_forward_html}
                        </tbody>
                    </table>
                </div>
            </div>

            <table style="width: 100%; margin-top: 8px; border-collapse: collapse; font-size: 12px; font-weight: 700;">
                <tr>
                    <td style="width: 40%; text-align: left;"><b>Date:</b> {exam_date} | <b>Time:</b> {exam_time}</td>
                    <td style="width: 60%; text-align: center;">
                        <div style="height: 22px;"></div>
                        <div>Signature of Center Superintendent</div>
                    </td>
                </tr>
            </table>
        </div>
        """
        pages_html.append(page_html)

    toolbar_html = """
    <div class="no-print" style="background:#1a365d; color:white; padding:10px 20px; display:flex; justify-content:space-between; align-items:center; font-family:sans-serif; position:sticky; top:0; z-index:999;">
        <span><b>Seating Plan PDF Preview</b> — Choose "Save as PDF" in the print dialog for crisp Punjabi & landscape rendering.</span>
        <button onclick="window.print()" style="background:#38a169; color:white; border:none; padding:8px 18px; border-radius:6px; font-weight:bold; cursor:pointer;">🖨️ Print / Save as PDF</button>
    </div>
    """ if auto_print else ""

    print_script = "<script>window.onload = () => setTimeout(() => window.print(), 400);</script>" if auto_print else ""

    return f"""<!DOCTYPE html>
<html lang="pa">
<head>
<meta charset="UTF-8">
<title>Seating Plan - {exam_name}</title>
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Gurmukhi:wght@600;700;800&display=swap" rel="stylesheet">
<style>
    @page {{ size: A4 landscape; margin: 8mm; }}
    @media print {{
        .no-print {{ display: none !important; }}
        body {{ -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
    }}
    body {{ margin: 0; padding: 0; font-family: "Noto Sans Gurmukhi", "Calibri", "Arial", sans-serif; color: #111; background: #fff; }}
    .seating-page {{ page-break-after: always; page-break-inside: avoid; min-height: 185mm; box-sizing: border-box; padding: 4mm; }}
    .seating-page:last-child {{ page-break-after: auto; }}
    .college-header {{ text-align: center; margin-bottom: 6px; }}
    .college-title {{ font-size: 16px; font-weight: 800; }}
    .exam-title {{ font-size: 13px; font-weight: 700; margin-top: 1px; }}
    .center-title {{ font-size: 11px; font-weight: 600; margin-top: 1px; }}
    .meta-bar {{ width: 100%; font-size: 12px; font-weight: 700; margin-top: 4px; border-collapse: collapse; }}
    .table-container {{ margin-bottom: 6px; }}
    .seating-table {{ width: 100%; border-collapse: collapse; font-size: 13px; text-align: center; }}
    .summary-table {{ width: 100%; border-collapse: collapse; font-size: 12px; text-align: center; }}
    .seating-table th, .seating-table td, .summary-table th, .summary-table td {{ border: 1px solid #333; padding: 3px; }}
    .seating-table th {{ background-color: #1a365d; color: white; font-weight: 700; font-size: 12px; }}
    .buffer-cell {{ background-color: #edf2f7 !important; color: #718096 !important; font-style: italic; font-size: 10px !important; }}
    .split-seat-cell {{ padding: 0 !important; vertical-align: middle; background-color: #ffffff; }}
    .split-upper {{ background-color: #2c5282; color: #ffffff; font-size: 8.5px; font-weight: 700; line-height: 1.1; padding: 2px; border-bottom: 1.5px solid #1a365d; }}
    .split-lower {{ background-color: #ffffff; color: #111111; font-size: 13px; font-weight: 800; line-height: 1.15; padding: 2px; }}
    .summary-table th {{ background-color: #2f855a; color: white; font-weight: 700; font-size: 12px; }}
    .total-tr {{ background-color: #edf2f7; font-weight: 700; }}
    .cf-tr {{ background-color: #fefcbf; font-weight: 700; }}
    .grand-total-tr {{ background-color: #c6f6d5; font-weight: 800; font-size: 13px; }}
    .summary-section {{ margin-top: 5px; width: 68%; margin-left: auto; margin-right: auto; }}
    .summary-title {{ font-size: 12px; font-weight: 700; text-align: center; margin-bottom: 2px; }}
</style>
</head>
<body>
    {toolbar_html}
    {"".join(pages_html)}
    {print_script}
</body>
</html>"""


def build_class_memo_html(
    input_path: str,
    exam_name: str,
    exam_center: str,
    exam_date: str,
    auto_print: bool = True,
) -> str:
    center_start_memo_map = {
        "New Building": 101,
        "Hostel Building": 201,
        "Center A": 301,
        "Center B": 401,
        "Center C": 501,
    }
    memo_counter = center_start_memo_map.get(exam_center, 101)
    df_students, _ = load_and_validate_inputs(input_path)
    grouped = df_students.groupby(["Class", "Subject"])
    pages_html = []

    for (cls, subj), group in grouped:
        memo_no = f"{memo_counter:03d}/{exam_date}"
        memo_counter += 1

        present_rolls, absent_rolls = [], []
        for _, row in group.iterrows():
            if is_student_absent(row["Absent"]):
                absent_rolls.append(row["ROLL_NUMBER"])
            else:
                present_rolls.append(row["ROLL_NUMBER"])

        chunks, total_present = format_present_rolls_chunks(present_rolls)
        absent_text = format_absent_rolls(absent_rolls)
        total_absent = len(absent_rolls)

        chunks_per_row = 7
        rows_of_chunks = [chunks[i : i + chunks_per_row] for i in range(0, len(chunks), chunks_per_row)]
        if not rows_of_chunks:
            rows_of_chunks = [[]]

        rows_html = ""
        for row_chunks in rows_of_chunks:
            row_sum = sum(c["num_count"] for c in row_chunks)
            fractions_html = ""
            for c_idx, c in enumerate(row_chunks):
                comma = "," if c_idx < len(row_chunks) - 1 else ""
                fractions_html += f"""
                <div class="fraction-item">
                    <div class="frac-num">{c['range']}{comma}</div>
                    <div class="frac-den">{c['count']}</div>
                </div>
                """
            if not fractions_html:
                fractions_html = '<div class="fraction-item"><div class="frac-num">-</div><div class="frac-den">00</div></div>'

            rows_html += f"""
            <div class="roll-row">
                <table style="width: 100%; border-collapse: collapse;">
                    <tr>
                        <td style="text-align: left;"><div>{fractions_html}</div></td>
                        <td style="text-align: right; font-family: Calibri, sans-serif; font-size: 16px; font-weight: 800; color: #0f172a; width: 60px;">= {row_sum}</td>
                    </tr>
                </table>
            </div>
            """

        page_html = f"""
        <div class="memo-page">
            <div class="top-code-row"><span class="serial-left">ਨੰ: <b>{memo_no}</b></span></div>
            <div class="header-section">
                <div class="college-name">ਸ੍ਰੀ ਗੁਰੂ ਤੇਗ ਬਹਾਦਰ ਖਾਲਸਾ ਕਾਲਜ</div>
                <div class="college-sub">ਸ੍ਰੀ ਅਨੰਦਪੁਰ ਸਾਹਿਬ (ਰੋਪੜ)</div>
                <div class="memo-badge-wrap"><div class="memo-badge">ਮੀਮੋ</div></div>
            </div>

            <table style="width: 100%; border-collapse: collapse; margin-top: 15px; font-size: 14px; font-weight: 600;">
                <tr>
                    <td style="width: 42%; text-align: left; padding: 6px 0; font-weight: 700;">ਘਰੇਲੂ / ਸਾਲਾਨਾ ਸਮੈਸਟਰ ਪ੍ਰੀਖਿਆ:</td>
                    <td style="width: 58%; text-align: center; padding: 6px 0; border-bottom: 1.5px dotted #222; font-family: 'Calibri', sans-serif; font-size: 15px; font-weight: 700;">{exam_name}</td>
                </tr>
                <tr>
                    <td style="text-align: left; padding: 6px 0; font-weight: 700;">ਕਲਾਸ (Class):</td>
                    <td style="text-align: center; padding: 6px 0; border-bottom: 1.5px dotted #222; font-family: 'Calibri', sans-serif; font-size: 15px; font-weight: 700;">{cls}</td>
                </tr>
                <tr>
                    <td style="text-align: left; padding: 6px 0; font-weight: 700;">ਵਿਸ਼ਾ / ਪੇਪਰ (Subject):</td>
                    <td style="text-align: center; padding: 6px 0; border-bottom: 1.5px dotted #222; font-family: 'Calibri', sans-serif; font-size: 15px; font-weight: 700;">{subj}</td>
                </tr>
            </table>

            <div class="present-section">
                <div class="section-prompt">ਪ੍ਰੀਖਿਆਰਥੀਆਂ ਦੇ ਰੋਲ ਨੰ: ਜਿਨ੍ਹਾਂ ਦੀਆਂ ਉੱਤਰ ਕਾਪੀਆਂ ਭੇਜੀਆਂ ਜਾ ਰਹੀਆਂ ਹਨ:</div>
                <div class="rolls-grid">{rows_html}</div>
                <div class="grand-total-box"><span class="total-circle">{total_present}</span></div>
            </div>

            <div class="absent-section">
                <table style="width: 100%; border-collapse: collapse; font-size: 14px; font-weight: 700;">
                    <tr>
                        <td style="width: 42%; text-align: left; padding: 4px 0;">ਗੈਰ ਹਾਜ਼ਰ ਪ੍ਰੀਖਿਆਰਥੀਆਂ ਦੇ ਰੋਲ ਨੰ:</td>
                        <td style="width: 58%; text-align: center; padding: 4px 0; border-bottom: 1.5px dotted #222; font-family: 'Calibri', sans-serif; font-size: 15px; font-weight: 700;">{absent_text}</td>
                    </tr>
                </table>
                <div class="absent-total-row"><span class="absent-circle">{total_absent}</span></div>
            </div>

            <div class="footer-section">
                <table style="width: 100%; border-collapse: collapse; margin-bottom: 15px;">
                    <tr>
                        <td style="width: 42%; text-align: left; font-weight: 700;">ਪ੍ਰੋਫੈਸਰ ਦਾ ਨਾਂ ਜਿਸ ਨੂੰ ਉੱਤਰ ਕਾਪੀਆਂ ਭੇਜੀਆਂ ਹਨ:</td>
                        <td style="width: 58%; border-bottom: 1.5px dotted #222;"></td>
                    </tr>
                </table>
                <table style="width: 100%; border-collapse: collapse;">
                    <tr>
                        <td style="width: 40%; text-align: left; font-weight: 700;">
                            ਮਿਤੀ: <span style="border-bottom: 1.5px dotted #222; padding: 0 15px; font-family: 'Calibri', sans-serif;">{exam_date}</span>
                        </td>
                        <td style="width: 60%; text-align: center;">
                            <div class="sig-space"></div>
                            <div class="sig-label">ਦਸਤਖ਼ਤ ਸੈਂਟਰ ਸੁਪ੍ਰਿੰਟੈਂਡੈਂਟ</div>
                        </td>
                    </tr>
                </table>
            </div>
        </div>
        """
        pages_html.append(page_html)

    toolbar_html = """
    <div class="no-print" style="background:#9b2c2c; color:white; padding:10px 20px; display:flex; justify-content:space-between; align-items:center; font-family:sans-serif; position:sticky; top:0; z-index:999;">
        <span><b>Class-Wise Memos PDF Preview</b> — Enable "Background graphics" in print settings for pink memo styling.</span>
        <button onclick="window.print()" style="background:#ffffff; color:#9b2c2c; border:none; padding:8px 18px; border-radius:6px; font-weight:bold; cursor:pointer;">🖨️ Print / Save as PDF</button>
    </div>
    """ if auto_print else ""

    print_script = "<script>window.onload = () => setTimeout(() => window.print(), 400);</script>" if auto_print else ""

    return f"""<!DOCTYPE html>
<html lang="pa">
<head>
<meta charset="UTF-8">
<title>Class Memos - {exam_name}</title>
<link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Gurmukhi:wght@600;700;800&display=swap" rel="stylesheet">
<style>
    @page {{ size: A4 portrait; margin: 12mm; }}
    @media print {{
        .no-print {{ display: none !important; }}
        body {{ -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
    }}
    body {{ margin: 0; padding: 0; font-family: "Noto Sans Gurmukhi", "Raavi", "Calibri", sans-serif; color: #1a1a1a; background: #ffffff; }}
    .memo-page {{ background-color: #f9d5e2; border: 1.5px solid #c994a8; padding: 18px 26px 22px 26px; box-sizing: border-box; page-break-after: always; min-height: 268mm; position: relative; }}
    .memo-page:last-child {{ page-break-after: auto; }}
    .top-code-row {{ font-size: 12px; font-weight: 700; color: #333; margin-bottom: 4px; text-align: left; }}
    .serial-left {{ font-size: 15px; font-weight: 700; }}
    .header-section {{ text-align: center; margin-top: 2px; }}
    .college-name {{ font-size: 26px; font-weight: 800; color: #111; text-align: center; }}
    .college-sub {{ font-size: 18px; font-weight: 700; margin-top: 2px; text-align: center; }}
    .memo-badge-wrap {{ text-align: center; margin-top: 6px; }}
    .memo-badge {{ display: inline-block; border: 1.8px solid #111; border-radius: 6px; padding: 2px 22px; font-size: 16px; font-weight: 800; background: rgba(255,255,255,0.3); text-align: center; }}
    .present-section {{ margin-top: 15px; }}
    .section-prompt {{ font-size: 14px; font-weight: 700; margin-bottom: 12px; text-align: left; }}
    .rolls-grid {{ margin-bottom: 10px; }}
    .roll-row {{ border-bottom: 1px dashed rgba(0,0,0,0.18); padding-bottom: 6px; margin-bottom: 10px; }}
    .fraction-item {{ display: inline-block; text-align: center; font-family: "Calibri", sans-serif; min-width: 44px; margin-right: 14px; }}
    .frac-num {{ font-size: 15px; font-weight: 700; border-bottom: 1.5px solid #1e293b; padding: 0 4px 1px 4px; color: #0f172a; }}
    .frac-den {{ font-size: 13px; font-weight: 700; padding-top: 1px; color: #334155; }}
    .grand-total-box {{ text-align: right; margin-top: 10px; padding-right: 4px; }}
    .total-circle {{ display: inline-block; border: 2px solid #1e293b; border-radius: 50%; min-width: 44px; height: 36px; line-height: 36px; text-align: center; font-family: "Calibri", sans-serif; font-size: 17px; font-weight: 800; color: #0f172a; }}
    .absent-section {{ margin-top: 15px; }}
    .absent-total-row {{ text-align: center; margin-top: 8px; }}
    .absent-circle {{ display: inline-block; border: 1.8px solid #1e293b; border-radius: 50%; min-width: 34px; height: 28px; line-height: 28px; text-align: center; font-family: "Calibri", sans-serif; font-size: 15px; font-weight: 800; }}
    .footer-section {{ margin-top: 20px; font-size: 14px; font-weight: 700; }}
    .sig-space {{ height: 30px; }}
    .sig-label {{ font-size: 14px; font-weight: 700; text-align: center; }}
</style>
</head>
<body>
    {toolbar_html}
    {"".join(pages_html)}
    {print_script}
</body>
</html>"""


# ==============================================================================
# EXCEL GENERATORS
# ==============================================================================

def create_seating_excel(input_path, rooms_path, output_path, exam_name, exam_center, exam_date, exam_time):
    college_name = "ਸ੍ਰੀ ਗੁਰੂ ਤੇਗ ਬਹਾਦਰ ਖਾਲਸਾ ਕਾਲਜ, ਸ੍ਰੀ ਅਨੰਦਪੁਰ ਸਾਹਿਬ (ਰੋਪੜ)"
    df_students, df_rooms = load_and_validate_inputs(input_path, rooms_path)
    streams = prepare_sorted_streams(df_students)
    allocated_rooms = allocate_all_rooms_strict_parity(streams, df_rooms, header_sep=" ")

    writer = pd.ExcelWriter(output_path, engine="openpyxl")
    cumulative_students = 0
    total_allocated_rooms = len(allocated_rooms)

    thin_side = Side(style="thin", color="333333")
    split_divider_side = Side(style="medium", color="1A365D")
    std_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    split_cell_border = Border(
        left=thin_side, right=thin_side, top=split_divider_side, bottom=split_divider_side
    )

    for room_idx, (room_no, room_layout, room_class_counts) in enumerate(allocated_rooms):
        room_class_counts = compute_room_class_counts_from_layout(
            room_layout, streams=streams, fallback_counts=room_class_counts
        )
        is_last_room = room_idx == total_allocated_rooms - 1
        prev_cumulative = cumulative_students
        room_student_total = sum(room_class_counts.values())
        cumulative_students += room_student_total

        max_len = max(len(v) for v in room_layout.values()) if room_layout else 0
        s_no_list = ["S.No."] + list(range(1, max_len))
        upper_data = {"S.No.": s_no_list}

        for col_name, col_vals in room_layout.items():
            upper_data[col_name] = col_vals + [None] * (max_len - len(col_vals))

        df_upper = pd.DataFrame(upper_data)
        total_row = ["Total"] + [
            sum(1 for x in upper_data[col_name][1:] if is_student_roll(x))
            for col_name in room_layout.keys()
        ]
        df_upper = df_upper.astype(object)
        df_upper.loc[len(df_upper)] = total_row
        total_cols = len(df_upper.columns)

        df_upper.to_excel(writer, sheet_name=f"Room {room_no}", index=False, header=False, startrow=5)
        worksheet = writer.sheets[f"Room {room_no}"]

        worksheet.cell(row=1, column=1, value=college_name)
        worksheet.cell(row=2, column=1, value=f"Examination: {exam_name}")
        worksheet.cell(row=3, column=1, value=f"Examination Center: {exam_center}")
        worksheet.cell(
            row=4,
            column=1,
            value=f"Room No: {room_no}    |    Date of Exam: {exam_date}    |    Timing: {exam_time}",
        )

        for r in range(1, 5):
            worksheet.merge_cells(start_row=r, start_column=1, end_row=r, end_column=total_cols)

        center_align = Alignment(horizontal="center", vertical="center")
        wrap_center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        sub_header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        buffer_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

        worksheet.cell(row=1, column=1).font = Font(name="Calibri", size=14, bold=True)
        worksheet.cell(row=1, column=1).alignment = center_align
        worksheet.cell(row=2, column=1).font = Font(name="Calibri", size=12, bold=True)
        worksheet.cell(row=2, column=1).alignment = center_align
        worksheet.cell(row=3, column=1).font = Font(name="Calibri", size=11, bold=True)
        worksheet.cell(row=3, column=1).alignment = center_align
        worksheet.cell(row=4, column=1).font = Font(name="Calibri", size=11, bold=True)
        for r4_c in range(1, total_cols + 1):
            worksheet.cell(row=4, column=r4_c).alignment = center_align

        worksheet.row_dimensions[6].height = 72
        for col_idx in range(1, total_cols + 1):
            cell_r6 = worksheet.cell(row=6, column=col_idx)
            cell_r6.font = Font(name="Calibri", size=10, bold=True)
            cell_r6.alignment = wrap_center_align
            cell_r6.border = std_border
            if str(cell_r6.value).strip() == "Vacant Buffer":
                cell_r6.fill = buffer_fill
                cell_r6.font = Font(name="Calibri", size=9, italic=True, color="666666")

        for r_idx in range(7, 7 + max_len - 1):
            has_split_seat = False
            worksheet.cell(row=r_idx, column=1).alignment = center_align
            worksheet.cell(row=r_idx, column=1).border = std_border
            for c_idx in range(2, total_cols + 1):
                cell = worksheet.cell(row=r_idx, column=c_idx)
                cell.border = std_border
                if str(cell.value).strip() == "Vacant Buffer":
                    cell.font = Font(name="Calibri", size=9, italic=True, color="666666")
                    cell.alignment = center_align
                    cell.fill = buffer_fill
                elif is_split_class_change_seat(cell.value):
                    upper_lbl, lower_roll = split_class_change_parts(cell.value)
                    cell.value = f"{upper_lbl}\n────────\n{lower_roll}"
                    cell.font = Font(name="Calibri", size=9, bold=True)
                    cell.alignment = wrap_center_align
                    cell.fill = sub_header_fill
                    cell.border = split_cell_border
                    has_split_seat = True
                else:
                    cell.alignment = center_align
            if has_split_seat:
                worksheet.row_dimensions[r_idx].height = 50

        total_excel_row = 5 + len(df_upper)
        for c_idx in range(1, total_cols + 1):
            tc = worksheet.cell(row=total_excel_row, column=c_idx)
            tc.font = Font(name="Calibri", size=11, bold=True)
            tc.alignment = center_align
            tc.border = std_border
            tc.fill = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")

        summary_start_row = 5 + len(df_upper) + 2
        worksheet.merge_cells(
            start_row=summary_start_row, start_column=1, end_row=summary_start_row, end_column=5
        )
        sum_title_cell = worksheet.cell(
            row=summary_start_row, column=1, value="--- Class-wise Attendance Summary ---"
        )
        sum_title_cell.font = Font(name="Calibri", size=11, bold=True)
        sum_title_cell.alignment = center_align

        summary_headers = ["Class", "Subject", "Total Students", "Absent", "Present"]
        for col_idx, header_text in enumerate(summary_headers, start=1):
            cell = worksheet.cell(row=summary_start_row + 1, column=col_idx, value=header_text)
            cell.font = Font(name="Calibri", size=11, bold=True)
            cell.alignment = center_align
            cell.border = std_border

        curr_row = summary_start_row + 2
        total_room_students = 0
        for (cls, subj), count in room_class_counts.items():
            if count > 0:
                vals = [cls, subj, count, None, None]
                for c_i, v in enumerate(vals, start=1):
                    c_obj = worksheet.cell(row=curr_row, column=c_i, value=v)
                    c_obj.alignment = Alignment(horizontal="center")
                    c_obj.border = std_border
                total_room_students += count
                curr_row += 1

        for c_i, v in enumerate(["Room Total", "", total_room_students, "", ""], start=1):
            c_obj = worksheet.cell(row=curr_row, column=c_i, value=v)
            c_obj.font = Font(name="Calibri", size=11, bold=True)
            c_obj.alignment = Alignment(horizontal="center")
            c_obj.border = std_border
        curr_row += 1

        if room_idx > 0:
            for c_i, v in enumerate(
                ["Carried Forward (Prev. Rooms)", "", prev_cumulative, "", ""], start=1
            ):
                c_obj = worksheet.cell(row=curr_row, column=c_i, value=v)
                c_obj.font = Font(name="Calibri", size=10, bold=True)
                c_obj.alignment = Alignment(horizontal="center")
                c_obj.border = std_border
            curr_row += 1

        cum_label = (
            "GRAND TOTAL (All Rooms)" if is_last_room else "Cumulative Total (Carried Forward)"
        )
        cum_fill = PatternFill(
            start_color="E2EFDA" if is_last_room else "FFF2CC",
            end_color="E2EFDA" if is_last_room else "FFF2CC",
            fill_type="solid",
        )
        for c_i, v in enumerate([cum_label, "", cumulative_students, "", ""], start=1):
            c_obj = worksheet.cell(row=curr_row, column=c_i, value=v)
            c_obj.font = Font(name="Calibri", size=11, bold=True)
            c_obj.alignment = Alignment(horizontal="center")
            c_obj.fill = cum_fill
            c_obj.border = std_border

        for col in worksheet.columns:
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            if col[0].column == 1:
                worksheet.column_dimensions[col_letter].width = 28
            elif col[0].column <= total_cols:
                worksheet.column_dimensions[col_letter].width = 22
            else:
                max_len_col = max((len(str(cell.value)) for cell in col if cell.value is not None), default=0)
                worksheet.column_dimensions[col_letter].width = max(max_len_col + 4, 14)

    writer.close()


def create_class_memo_excel(input_path, output_path, exam_name, exam_center, exam_date):
    center_start_memo_map = {
        "New Building": 101,
        "Hostel Building": 201,
        "Center A": 301,
        "Center B": 401,
        "Center C": 501,
    }
    memo_counter = center_start_memo_map.get(exam_center, 101)
    df_students, _ = load_and_validate_inputs(input_path)

    wb = openpyxl.Workbook()
    default_sheet = wb.active
    grouped = df_students.groupby(["Class", "Subject"])

    font_title = Font(name="Calibri", size=13, bold=True)
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_normal = Font(name="Calibri", size=11)
    center_alignment = Alignment(horizontal="center", vertical="center")
    left_alignment = Alignment(horizontal="left", vertical="center")

    for (cls, subj), group in grouped:
        memo_no = f"{memo_counter:03d}/{exam_date}"
        memo_counter += 1

        sheet_name = f"{cls[:12]}_{subj[:10]}".replace("/", "-")
        present_rolls, absent_rolls = [], []
        for _, row in group.iterrows():
            if is_student_absent(row["Absent"]):
                absent_rolls.append(row["ROLL_NUMBER"])
            else:
                present_rolls.append(row["ROLL_NUMBER"])

        worksheet = wb.create_sheet(title=sheet_name)
        college_title = "ਸ੍ਰੀ ਗੁਰੂ ਤੇਗ ਬਹਾਦਰ ਖਾਲਸਾ ਕਾਲਜ, ਸ੍ਰੀ ਅਨੰਦਪੁਰ ਸਾਹਿਬ (ਰੋਪੜ)"

        c = worksheet.cell(row=1, column=1, value=college_title)
        c.font = font_title
        c.alignment = center_alignment

        left_part = f"ਮੀਮੋ ਨੰ: {memo_no}"
        right_part = f"ਮਿਤੀ / Date: {exam_date}"
        gap_spaces = max(165 - len(left_part) - len(right_part), 10)
        c = worksheet.cell(row=2, column=1, value=f"{left_part}{' ' * gap_spaces}{right_part}")
        c.font = font_bold
        c.alignment = left_alignment

        for r_i, txt in [
            (3, f"ਪ੍ਰੀਖਿਆ / Examination: {exam_name}"),
            (4, f"ਕਲਾਸ (Class): {cls}"),
            (5, f"ਵਿਸ਼ਾ (Subject): {subj}"),
        ]:
            cell = worksheet.cell(row=r_i, column=1, value=txt)
            cell.font = font_bold
            cell.alignment = center_alignment

        c = worksheet.cell(
            row=7,
            column=1,
            value="ਪ੍ਰੀਖਿਆਰਥੀਆਂ ਦੇ ਰੋਲ ਨੰ: ਜਿੰਨ੍ਹਾਂ ਦੀਆਂ ਉੱਤਰ ਕਾਪੀਆਂ ਭੇਜੀਆਂ ਜਾ ਰਹੀਆਂ ਹਨ:",
        )
        c.font = font_bold
        c.alignment = left_alignment

        curr_r = 8
        sorted_present = get_sorted_rolls(present_rolls)
        if not sorted_present:
            c = worksheet.cell(row=curr_r, column=1, value="-")
            c.font = font_normal
            curr_r += 1
        else:
            for i in range(0, len(sorted_present), 10):
                c = worksheet.cell(row=curr_r, column=1, value=", ".join(sorted_present[i : i + 10]))
                c.font = font_normal
                curr_r += 1

        c = worksheet.cell(row=curr_r, column=1, value=f"ਕੁੱਲ ਹਾਜ਼ਰ (Total Present) = {len(sorted_present)}")
        c.font = font_bold
        curr_r += 2

        c = worksheet.cell(row=curr_r, column=1, value="ਗੈਰ ਹਾਜ਼ਰ ਪ੍ਰੀਖਿਆਰਥੀਆਂ ਦੇ ਰੋਲ ਨੰ:")
        c.font = font_bold
        curr_r += 1

        sorted_absent = get_sorted_rolls(absent_rolls)
        if not sorted_absent:
            c = worksheet.cell(row=curr_r, column=1, value="None")
            c.font = font_normal
            curr_r += 1
        else:
            for i in range(0, len(sorted_absent), 10):
                c = worksheet.cell(row=curr_r, column=1, value=", ".join(sorted_absent[i : i + 10]))
                c.font = font_normal
                curr_r += 1

        c = worksheet.cell(row=curr_r, column=1, value=f"ਕੁੱਲ ਗੈਰ ਹਾਜ਼ਰ (Total Absent) = {len(sorted_absent)}")
        c.font = font_bold
        curr_r += 3

        worksheet.cell(
            row=curr_r,
            column=1,
            value="ਪ੍ਰੋਫੈਸਰ ਦਾ ਨਾਂ ਜਿਸ ਨੂੰ ਉੱਤਰ ਕਾਪੀਆਂ ਭੇਜੀਆਂ ਹਨ: ________________________________________",
        ).font = font_normal
        curr_r += 3
        worksheet.cell(
            row=curr_r,
            column=1,
            value="ਦਸਤਖ਼ਤ ਸੈਂਟਰ ਸੁਪ੍ਰਿੰਟੈਂਡੈਂਟ (Signature of Center Superintendent) ______________________",
        ).font = font_normal

        worksheet.column_dimensions["A"].width = 95

    if default_sheet in wb.worksheets and len(wb.worksheets) > 1:
        wb.remove(default_sheet)
    wb.save(output_path)


def format_google_sheet_ready_excel(input_path, output_path):
    wb = openpyxl.load_workbook(input_path)
    ws = wb.active
    max_row = ws.max_row
    max_col = max(ws.max_column, 4)

    class_col_idx = 1
    for c_i in range(1, max_col + 1):
        if str(ws.cell(row=1, column=c_i).value or "").strip().lower() == "class":
            class_col_idx = c_i
            break

    header_cell = ws.cell(row=1, column=4)
    if not header_cell.value or str(header_cell.value).strip().lower() != "absent":
        header_cell.value = "Absent"

    header_fill = PatternFill(start_color="1A365D", end_color="1A365D", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    for c_i in range(1, max_col + 1):
        hc = ws.cell(row=1, column=c_i)
        hc.fill = header_fill
        hc.font = header_font
        hc.alignment = Alignment(horizontal="center", vertical="center")

    class_palette = [
        ("D9E1F2", "1F3864"), ("E2EFDA", "274E13"), ("FFF2CC", "7F6000"),
        ("FCE4D6", "833C0C"), ("EDEDED", "333333"), ("E9D8FD", "44337A"),
        ("D0F0FD", "0B5394"), ("FDE2E4", "741B47"), ("E6F4EA", "134F5C"),
    ]

    unique_classes = []
    for row in range(2, max_row + 1):
        cls_val = str(ws.cell(row=row, column=class_col_idx).value or "").strip()
        if cls_val and cls_val not in unique_classes:
            unique_classes.append(cls_val)

    class_style_map = {
        cls_name: (
            PatternFill(start_color=bg, end_color=bg, fill_type="solid"),
            Font(name="Calibri", size=11, bold=True, color=fg),
        )
        for idx, cls_name in enumerate(unique_classes)
        for bg, fg in [class_palette[idx % len(class_palette)]]
    }

    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    red_font = Font(name="Calibri", size=11, color="9C0006", bold=True)

    for row in range(2, max_row + 1):
        cls_val = str(ws.cell(row=row, column=class_col_idx).value or "").strip()
        cls_fill, cls_font = class_style_map.get(
            cls_val, (PatternFill(fill_type=None), Font(name="Calibri", size=11))
        )
        for c_i in range(1, max_col + 1):
            dc = ws.cell(row=row, column=c_i)
            if cls_fill.fill_type:
                dc.fill = cls_fill
            dc.font = cls_font
            dc.alignment = Alignment(horizontal="center", vertical="center")

        cell = ws.cell(row=row, column=4)
        val = str(cell.value).strip().lower() if cell.value is not None else ""
        if val in ("y", "yes"):
            cell.value = "Yes"
            for c_i in range(1, max_col + 1):
                rc = ws.cell(row=row, column=c_i)
                rc.fill = red_fill
                rc.font = red_font
        else:
            cell.value = "No"

    if max_row >= 2:
        ws.data_validations.dataValidation.clear()
        ws.conditional_formatting._cf_rules.clear()

        dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(f"D2:D{max_row}")

        class_col_letter = openpyxl.utils.get_column_letter(class_col_idx)
        last_col_letter = openpyxl.utils.get_column_letter(max_col)
        ws.conditional_formatting.add(
            f"A2:{last_col_letter}{max_row}",
            FormulaRule(
                formula=['OR($D2="Yes",$D2="yes",$D2="YES",$D2="Y",$D2="y")'],
                stopIfTrue=True,
                fill=red_fill,
                font=red_font,
            ),
        )
        for idx, cls_name in enumerate(unique_classes):
            bg, fg = class_palette[idx % len(class_palette)]
            safe_cls = cls_name.replace('"', '""')
            ws.conditional_formatting.add(
                f"A2:{last_col_letter}{max_row}",
                FormulaRule(
                    formula=[f'${class_col_letter}2="{safe_cls}"'],
                    stopIfTrue=False,
                    fill=PatternFill(start_color=bg, end_color=bg, fill_type="solid"),
                    font=Font(name="Calibri", size=11, bold=True, color=fg),
                ),
            )

    for col in ws.columns:
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        max_len = max((len(str(c.value)) for c in col if c.value is not None), default=10)
        ws.column_dimensions[col_letter].width = max(max_len + 5, 14)

    wb.save(output_path)


# ==============================================================================
# FASTAPI ENDPOINTS
# ==============================================================================

def _save_upload(upload: UploadFile, dest_dir: str, fallback_name: str) -> str:
    filename = os.path.basename(upload.filename or fallback_name)
    file_path = os.path.join(dest_dir, filename)
    with open(file_path, "wb") as f:
        shutil.copyfileobj(upload.file, f)
    return file_path


def _cleanup_dir(path: str):
    shutil.rmtree(path, ignore_errors=True)
@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    return templates.TemplateResponse(request, "index.html", {"pdf_engine": PDF_ENGINE})


@app.post("/api/seating-excel")
async def api_seating_excel(
    background_tasks: BackgroundTasks,
    students_file: UploadFile = File(...),
    rooms_file: UploadFile = File(...),
    exam_name: str = Form("MST-II"),
    exam_center: str = Form("New Building"),
    exam_date: str = Form("20-Nov-2026"),
    exam_time: str = Form("10AM"),
):
    tmp_dir = tempfile.mkdtemp()
    try:
        in_path = _save_upload(students_file, tmp_dir, "input_data.xlsx")
        rm_path = _save_upload(rooms_file, tmp_dir, "Rooms.xlsx")
        out_path = os.path.join(tmp_dir, "Seating_Plan_Output.xlsx")
        create_seating_excel(in_path, rm_path, out_path, exam_name, exam_center, exam_date, exam_time)
        background_tasks.add_task(_cleanup_dir, tmp_dir)
        return FileResponse(
            out_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=f"Seating_Plan_{exam_name}_{exam_center}.xlsx".replace(" ", "_"),
        )
    except Exception as e:
        _cleanup_dir(tmp_dir)
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/api/seating-pdf", response_class=HTMLResponse)
async def api_seating_pdf(
    students_file: UploadFile = File(...),
    rooms_file: UploadFile = File(...),
    exam_name: str = Form("MST-II"),
    exam_center: str = Form("New Building"),
    exam_date: str = Form("20-Nov-2026"),
    exam_time: str = Form("10AM"),
):
    tmp_dir = tempfile.mkdtemp()
    try:
        in_path = _save_upload(students_file, tmp_dir, "input_data.xlsx")
        rm_path = _save_upload(rooms_file, tmp_dir, "Rooms.xlsx")
        html_out = build_seating_plan_html(
            in_path, rm_path, exam_name, exam_center, exam_date, exam_time, auto_print=True
        )
        return HTMLResponse(content=html_out)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))
    finally:
        _cleanup_dir(tmp_dir)


@app.post("/api/memo-excel")
async def api_memo_excel(
    background_tasks: BackgroundTasks,
    students_file: UploadFile = File(...),
    exam_name: str = Form("MST-II"),
    exam_center: str = Form("New Building"),
    exam_date: str = Form("20-Nov-2026"),
):
    tmp_dir = tempfile.mkdtemp()
    try:
        in_path = _save_upload(students_file, tmp_dir, "input_data.xlsx")
        out_path = os.path.join(tmp_dir, "Class_Wise_Memos.xlsx")
        create_class_memo_excel(in_path, out_path, exam_name, exam_center, exam_date)
        background_tasks.add_task(_cleanup_dir, tmp_dir)
        return FileResponse(
            out_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=f"Class_Wise_Memos_{exam_name}.xlsx".replace(" ", "_"),
        )
    except Exception as e:
        _cleanup_dir(tmp_dir)
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/api/memo-pdf", response_class=HTMLResponse)
async def api_memo_pdf(
    students_file: UploadFile = File(...),
    exam_name: str = Form("MST-II"),
    exam_center: str = Form("New Building"),
    exam_date: str = Form("20-Nov-2026"),
):
    tmp_dir = tempfile.mkdtemp()
    try:
        in_path = _save_upload(students_file, tmp_dir, "input_data.xlsx")
        html_out = build_class_memo_html(
            in_path, exam_name, exam_center, exam_date, auto_print=True
        )
        return HTMLResponse(content=html_out)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))
    finally:
        _cleanup_dir(tmp_dir)


@app.post("/api/google-sheet-ready")
async def api_google_sheet_ready(
    background_tasks: BackgroundTasks,
    students_file: UploadFile = File(...),
):
    tmp_dir = tempfile.mkdtemp()
    try:
        in_path = _save_upload(students_file, tmp_dir, "input_data.xlsx")
        out_path = os.path.join(tmp_dir, "Google_Sheet_Ready_Attendance.xlsx")
        format_google_sheet_ready_excel(in_path, out_path)
        background_tasks.add_task(_cleanup_dir, tmp_dir)
        return FileResponse(
            out_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename="Google_Sheet_Ready_Attendance.xlsx",
        )
    except Exception as e:
        _cleanup_dir(tmp_dir)
        raise HTTPException(status_code=400, detail=str(e))
