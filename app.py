import datetime
from pathlib import Path
import re
import pandas as pd
import streamlit as st
from fpdf import FPDF
from PIL import Image

st.set_page_config(page_title="Fabtech 10-Company MoM Hub", layout="wide")

BASE_DIR = Path("Fabtech_MoM_Workspace")
BASE_DIR.mkdir(parents=True, exist_ok=True)
LOGO_CACHE_PATH = BASE_DIR / "fabtech_logo_cached.png"

MEETING_COLS = [
    "MoM Ref No",
    "Date",
    "Time",
    "Subject",
    "Client / Party",
    "Venue",
    "Prepared By",
    "Fabtech Attendees",
    "Client Attendees",
    "Remarks",
    "Updated At",
]

ACTION_COLS = [
    "MoM Ref No",
    "Date",
    "Subject",
    "Client / Party",
    "Sl. No.",
    "Discussion / Action Point",
    "Action By",
    "Target Date",
    "Status",
]


def slugify_company(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", name.strip()).strip("_")
    return cleaned if cleaned else "General_Company"


def get_company_paths(company_name: str) -> dict[str, Path]:
    folder = BASE_DIR / slugify_company(company_name)
    pdf_dir = folder / "PDFs"
    folder.mkdir(parents=True, exist_ok=True)
    pdf_dir.mkdir(parents=True, exist_ok=True)
    log_path = folder / f"{folder.name}_MoM_Log.xlsx"
    return {"folder": folder, "pdf_dir": pdf_dir, "log_path": log_path}


def list_existing_companies() -> list[str]:
    companies = []
    for p in sorted(BASE_DIR.iterdir()):
        if p.is_dir():
            log_file = p / f"{p.name}_MoM_Log.xlsx"
            if log_file.exists():
                try:
                    xl = pd.ExcelFile(log_file)
                    if "Meetings" in xl.sheet_names:
                        mdf = xl.parse("Meetings")
                        if not mdf.empty and "Client / Party" in mdf.columns:
                            val = str(mdf["Client / Party"].iloc[-1]).strip()
                            if val:
                                companies.append(val)
                                continue
                except Exception:
                    pass
            companies.append(p.name.replace("_", " "))
    return companies


def load_company_log(log_path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    if not log_path.exists():
        return pd.DataFrame(columns=MEETING_COLS), pd.DataFrame(columns=ACTION_COLS)
    try:
        xl = pd.ExcelFile(log_path)
        mdf = xl.parse("Meetings") if "Meetings" in xl.sheet_names else pd.DataFrame(columns=MEETING_COLS)
        adf = xl.parse("Action_Items") if "Action_Items" in xl.sheet_names else pd.DataFrame(columns=ACTION_COLS)
        return mdf.fillna(""), adf.fillna("")
    except Exception:
        return pd.DataFrame(columns=MEETING_COLS), pd.DataFrame(columns=ACTION_COLS)


def save_company_mom(
    company_name: str,
    meta: dict,
    fabtech_attendees: pd.DataFrame,
    other_attendees: pd.DataFrame,
    points_df: pd.DataFrame,
    remarks: str,
) -> Path:
    paths = get_company_paths(company_name)
    mdf, adf = load_company_log(paths["log_path"])

    fab_str = "; ".join(
        f"{r['Name']} ({r['Designation']})" if str(r.get("Designation", "")).strip() else str(r["Name"])
        for _, r in fabtech_attendees.iterrows()
        if str(r.get("Name", "")).strip()
    )
    oth_str = "; ".join(
        f"{r['Name']} ({r['Designation']})" if str(r.get("Designation", "")).strip() else str(r["Name"])
        for _, r in other_attendees.iterrows()
        if str(r.get("Name", "")).strip()
    )

    mom_ref = meta["mom_no"].strip()
    new_meeting = pd.DataFrame(
        [
            {
                "MoM Ref No": mom_ref,
                "Date": meta["date"],
                "Time": meta["time"],
                "Subject": meta["subject"],
                "Client / Party": company_name,
                "Venue": meta["venue"],
                "Prepared By": meta["prepared_by"],
                "Fabtech Attendees": fab_str,
                "Client Attendees": oth_str,
                "Remarks": remarks,
                "Updated At": datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
            }
        ]
    )
    mdf = mdf[mdf["MoM Ref No"].astype(str) != mom_ref]
    mdf = pd.concat([mdf, new_meeting], ignore_index=True)

    valid_points = points_df[points_df["Discussion / Action Point"].astype(str).str.strip() != ""].reset_index(drop=True)
    new_actions = []
    for idx, row in valid_points.iterrows():
        new_actions.append(
            {
                "MoM Ref No": mom_ref,
                "Date": meta["date"],
                "Subject": meta["subject"],
                "Client / Party": company_name,
                "Sl. No.": idx + 1,
                "Discussion / Action Point": str(row.get("Discussion / Action Point", "")).strip(),
                "Action By": str(row.get("Action By", "")).strip(),
                "Target Date": str(row.get("Target Date", "")).strip(),
                "Status": str(row.get("Status", "Open")).strip(),
            }
        )

    adf = adf[adf["MoM Ref No"].astype(str) != mom_ref]
    if new_actions:
        adf = pd.concat([adf, pd.DataFrame(new_actions)], ignore_index=True)

    open_snapshot = adf[~adf["Status"].isin(["Completed", "Closed", "Info Only"])].copy()

    with pd.ExcelWriter(paths["log_path"], engine="openpyxl") as writer:
        open_snapshot.to_excel(writer, sheet_name="Open_Items_Snapshot", index=False)
        mdf.to_excel(writer, sheet_name="Meetings", index=False)
        adf.to_excel(writer, sheet_name="Action_Items", index=False)

    return paths["log_path"]


def clean_text(text: str) -> str:
    if text is None:
        return ""
    replacements = {
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2013": "-",
        "\u2014": "-",
        "\u2022": "*",
        "\u00a0": " ",
    }
    out = str(text)
    for k, v in replacements.items():
        out = out.replace(k, v)
    return out.encode("latin-1", errors="replace").decode("latin-1")


class MoMPDF(FPDF):
    def __init__(self, logo_path: str | None = None, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.logo_path = logo_path

    def header(self):
        top_y = self.get_y()
        if self.logo_path and Path(self.logo_path).exists():
            try:
                self.image(self.logo_path, x=12, y=top_y, h=14)
            except Exception:
                pass
        self.set_font("Helvetica", "B", 14)
        self.set_text_color(20, 45, 85)
        self.cell(0, 8, "FABTECH SUPPLIES AND SERVICES", ln=True, align="C")
        self.set_font("Helvetica", "B", 11)
        self.set_text_color(60, 60, 60)
        self.cell(0, 6, "MINUTES OF MEETING (MoM)", ln=True, align="C")
        self.ln(3)
        self.set_draw_color(20, 45, 85)
        self.set_line_width(0.5)
        self.line(10, self.get_y(), 200, self.get_y())
        self.ln(4)

    def footer(self):
        self.set_y(-15)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(120, 120, 120)
        self.cell(0, 10, f"Fabtech Supplies and Services | Page {self.page_no()}/{{nb}}", align="C")


def generate_mom_pdf(
    meta: dict,
    fabtech_attendees: pd.DataFrame,
    other_attendees: pd.DataFrame,
    points_df: pd.DataFrame,
    remarks: str,
    logo_path: str | None = None,
) -> bytes:
    pdf = MoMPDF(logo_path=logo_path, orientation="P", unit="mm", format="A4")
    pdf.alias_nb_pages()
    pdf.set_auto_page_break(auto=True, margin=18)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_fill_color(235, 240, 248)
    pdf.set_text_color(20, 45, 85)
    pdf.cell(0, 7, "  1. MEETING DETAILS", border=1, ln=True, fill=True)

    pdf.set_text_color(0, 0, 0)
    rows = [
        ("MoM Ref No.:", meta["mom_no"], "Date:", meta["date"]),
        ("Project / Subject:", meta["subject"], "Time:", meta["time"]),
        ("Client / Party:", meta["client_name"], "Venue / Mode:", meta["venue"]),
    ]
    col_widths = [35, 65, 32, 58]
    for lbl1, val1, lbl2, val2 in rows:
        pdf.set_font("Helvetica", "B", 9)
        pdf.cell(col_widths[0], 7, clean_text(lbl1), border=1)
        pdf.set_font("Helvetica", "", 9)
        pdf.cell(col_widths[1], 7, clean_text(val1), border=1)
        pdf.set_font("Helvetica", "B", 9)
        pdf.cell(col_widths[2], 7, clean_text(lbl2), border=1)
        pdf.set_font("Helvetica", "", 9)
        pdf.cell(col_widths[3], 7, clean_text(val2), border=1, ln=True)

    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_fill_color(235, 240, 248)
    pdf.set_text_color(20, 45, 85)
    pdf.cell(0, 7, "  2. PERSONS PRESENT", border=1, ln=True, fill=True)

    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Helvetica", "B", 9)
    pdf.set_fill_color(245, 245, 245)
    pdf.cell(95, 7, "From Fabtech Supplies and Services", border=1, fill=True, align="C")
    other_header = f"From {meta['client_name']}" if meta["client_name"].strip() else "From Client / Other Party"
    pdf.cell(95, 7, clean_text(other_header), border=1, fill=True, align="C", ln=True)

    fab_list = [
        f"{r['Name']} ({r['Designation']})" if str(r.get("Designation", "")).strip() else str(r["Name"])
        for _, r in fabtech_attendees.iterrows()
        if str(r.get("Name", "")).strip()
    ]
    oth_list = [
        f"{r['Name']} ({r['Designation']})" if str(r.get("Designation", "")).strip() else str(r["Name"])
        for _, r in other_attendees.iterrows()
        if str(r.get("Name", "")).strip()
    ]

    max_att = max(len(fab_list), len(oth_list), 1)
    pdf.set_font("Helvetica", "", 9)
    for i in range(max_att):
        left_txt = f"{i + 1}. {fab_list[i]}" if i < len(fab_list) else ""
        right_txt = f"{i + 1}. {oth_list[i]}" if i < len(oth_list) else ""
        pdf.cell(95, 6.5, clean_text(left_txt), border=1)
        pdf.cell(95, 6.5, clean_text(right_txt), border=1, ln=True)

    pdf.ln(4)

    pdf.set_font("Helvetica", "B", 9.5)
    pdf.set_fill_color(235, 240, 248)
    pdf.set_text_color(20, 45, 85)
    pdf.cell(0, 7, "  3. DISCUSSION POINTS & ACTION PLAN", border=1, ln=True, fill=True)

    headers = ["Sl.", "Points Discussed / Action Required", "Action By", "Target Date", "Status"]
    widths = [10, 96, 34, 25, 25]

    pdf.set_font("Helvetica", "B", 9)
    pdf.set_fill_color(245, 245, 245)
    pdf.set_text_color(0, 0, 0)
    for h, w in zip(headers, widths):
        pdf.cell(w, 7, h, border=1, fill=True, align="C")
    pdf.ln()

    pdf.set_font("Helvetica", "", 8.5)
    valid_points = points_df[points_df["Discussion / Action Point"].astype(str).str.strip() != ""].reset_index(drop=True)

    if valid_points.empty:
        pdf.cell(sum(widths), 8, "No discussion points recorded.", border=1, ln=True, align="C")
    else:
        for idx, row in valid_points.iterrows():
            sl_no = str(idx + 1)
            point_txt = clean_text(row.get("Discussion / Action Point", ""))
            action_by = clean_text(row.get("Action By", ""))
            target_dt = clean_text(row.get("Target Date", ""))
            status = clean_text(row.get("Status", ""))

            line_height = 5.2
            est_lines = max(
                len(pdf.multi_cell(widths[1] - 2, line_height, point_txt, dry_run=True, output="LINES")),
                len(pdf.multi_cell(widths[2] - 2, line_height, action_by, dry_run=True, output="LINES")),
                1,
            )
            row_h = max(est_lines * line_height + 2, 7.5)

            if pdf.get_y() + row_h > pdf.page_break_trigger:
                pdf.add_page()
                pdf.set_font("Helvetica", "B", 9)
                pdf.set_fill_color(245, 245, 245)
                for h, w in zip(headers, widths):
                    pdf.cell(w, 7, h, border=1, fill=True, align="C")
                pdf.ln()
                pdf.set_font("Helvetica", "", 8.5)

            x_start = pdf.get_x()
            y_start = pdf.get_y()

            curr_x = x_start
            for w in widths:
                pdf.rect(curr_x, y_start, w, row_h)
                curr_x += w

            pdf.set_xy(x_start, y_start + 1)
            pdf.cell(widths[0], line_height, sl_no, align="C")

            pdf.set_xy(x_start + widths[0] + 1, y_start + 1)
            pdf.multi_cell(widths[1] - 2, line_height, point_txt, align="L")

            pdf.set_xy(x_start + widths[0] + widths[1] + 1, y_start + 1)
            pdf.multi_cell(widths[2] - 2, line_height, action_by, align="L")

            pdf.set_xy(x_start + widths[0] + widths[1] + widths[2], y_start + 1)
            pdf.cell(widths[3], line_height, target_dt, align="C")

            pdf.set_xy(x_start + widths[0] + widths[1] + widths[2] + widths[3], y_start + 1)
            pdf.cell(widths[4], line_height, status, align="C")

            pdf.set_y(y_start + row_h)

    pdf.ln(4)

    if remarks.strip():
        pdf.set_font("Helvetica", "B", 9.5)
        pdf.set_fill_color(235, 240, 248)
        pdf.set_text_color(20, 45, 85)
        pdf.cell(0, 7, "  4. REMARKS / NEXT MEETING", border=1, ln=True, fill=True)
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Helvetica", "", 9)
        pdf.multi_cell(0, 6, clean_text(remarks), border=1)
        pdf.ln(6)
    else:
        pdf.ln(6)

    if pdf.get_y() + 22 > pdf.page_break_trigger:
        pdf.add_page()
    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(95, 6, "Prepared By (Fabtech Supplies and Services):", border=0)
    pdf.cell(95, 6, "Acknowledged By (Client / Other Party):", border=0, ln=True)
    pdf.ln(10)
    pdf.set_font("Helvetica", "", 8.5)
    pdf.cell(95, 6, f"Name & Signature: {clean_text(meta['prepared_by'])}", border=0)
    pdf.cell(95, 6, "Name & Signature: ___________________________", border=0, ln=True)

    return bytes(pdf.output())


# -------------------- SIDEBAR: COMPANY FOLDER SELECTOR & LOGO --------------------
with st.sidebar:
    st.header("Company Folder")
    existing_companies = list_existing_companies()
    company_choice = st.selectbox(
        "Select Company",
        options=(existing_companies if existing_companies else ["-- Type New Company Below --"]) + ["+ Add New Company"],
    )
    if company_choice in {"-- Type New Company Below --", "+ Add New Company"}:
        active_company = st.text_input("New Company Name", placeholder="e.g., Company A Engineering").strip()
    else:
        active_company = company_choice

    if active_company:
        c_paths = get_company_paths(active_company)
        st.caption(f"Folder: `{c_paths['folder']}`")

    st.divider()
    st.header("Company Branding")
    uploaded_logo = st.file_uploader("Upload Fabtech Logo (PNG/JPG)", type=["png", "jpg", "jpeg"])
    if uploaded_logo is not None:
        img = Image.open(uploaded_logo).convert("RGBA")
        bg = Image.new("RGBA", img.size, (255, 255, 255, 255))
        flat = Image.alpha_composite(bg, img).convert("RGB")
        flat.save(LOGO_CACHE_PATH, format="PNG")

    active_logo = str(LOGO_CACHE_PATH) if LOGO_CACHE_PATH.exists() else None
    if active_logo:
        st.image(active_logo, caption="Active Header Logo", width=150)

if not active_company:
    st.warning("Select an existing company or enter a new company name in the sidebar to begin.")
    st.stop()

company_paths = get_company_paths(active_company)
meetings_hist, actions_hist = load_company_log(company_paths["log_path"])

tab_create, tab_prev = st.tabs(["Create / Edit MoM", f"Previous & Open Items ({active_company})"])

with tab_prev:
    st.subheader(f"All Previous Items — {active_company}")
    if actions_hist.empty:
        st.info(f"No past items recorded yet for **{active_company}**.")
    else:
        show_open_only = st.checkbox("Show Open / Pending Items Only", value=True)
        view_df = (
            actions_hist[~actions_hist["Status"].isin(["Completed", "Closed", "Info Only"])].copy()
            if show_open_only
            else actions_hist.copy()
        )
        st.dataframe(view_df, use_container_width=True, hide_index=True)

        if st.button("Carry Open Items into New MoM Editor"):
            open_df = actions_hist[~actions_hist["Status"].isin(["Completed", "Closed", "Info Only"])]
            carried = pd.DataFrame(
                [
                    {
                        "Discussion / Action Point": f"[Carry-over from {r['MoM Ref No']}] {r['Discussion / Action Point']}",
                        "Action By": r["Action By"],
                        "Target Date": r["Target Date"],
                        "Status": r["Status"],
                    }
                    for _, r in open_df.iterrows()
                ]
            )
            st.session_state[f"carry_points_{slugify_company(active_company)}"] = carried
            st.success("Open items loaded into the editor. Switch to the **Create / Edit MoM** tab to review.")

    if not meetings_hist.empty:
        st.markdown("**Saved Meetings in This Folder**")
        st.dataframe(meetings_hist, use_container_width=True, hide_index=True)

    saved_pdfs = sorted(company_paths["pdf_dir"].glob("*.pdf"), reverse=True)
    if saved_pdfs:
        st.markdown("**Exported PDFs in Folder**")
        for pdf_file in saved_pdfs:
            st.download_button(
                label=f"Download {pdf_file.name}",
                data=pdf_file.read_bytes(),
                file_name=pdf_file.name,
                mime="application/pdf",
                key=f"dl_{pdf_file.name}",
            )

with tab_create:
    st.title(f"MoM — {active_company}")
    st.caption(f"Saved inside folder: `{company_paths['folder']}`")

    c1, c2, c3 = st.columns(3)
    with c1:
        next_idx = len(meetings_hist) + 1
        mom_no = st.text_input(
            "MoM Reference No.",
            value=f"FSS/{slugify_company(active_company)[:8].upper()}/{datetime.date.today().strftime('%Y%m%d')}-{next_idx:02d}",
        )
        venue = st.text_input("Venue / Mode", value="Client Office / Online (MS Teams)")
    with c2:
        meeting_date = st.date_input("Meeting Date", value=datetime.date.today())
        prepared_by = st.text_input("Prepared By", placeholder="Your Name & Designation")
    with c3:
        meeting_time = st.text_input("Meeting Time", value="11:00 AM - 12:00 PM")
        subject = st.text_input("Project / Meeting Subject", placeholder="e.g., Fabrication & Supply Review")

    st.divider()
    st.subheader("Persons Present")
    att_col1, att_col2 = st.columns(2)
    with att_col1:
        st.markdown("**From Fabtech Supplies and Services**")
        fabtech_attendees = st.data_editor(
            pd.DataFrame([{"Name": "", "Designation": ""}, {"Name": "", "Designation": ""}]),
            num_rows="dynamic",
            use_container_width=True,
            key=f"fab_{slugify_company(active_company)}",
        )
    with att_col2:
        st.markdown(f"**From {active_company}**")
        other_attendees = st.data_editor(
            pd.DataFrame([{"Name": "", "Designation": ""}, {"Name": "", "Designation": ""}]),
            num_rows="dynamic",
            use_container_width=True,
            key=f"oth_{slugify_company(active_company)}",
        )

    st.divider()
    st.subheader("Discussion Points & Action Plan")
    carry_key = f"carry_points_{slugify_company(active_company)}"
    default_pts = st.session_state.get(
        carry_key,
        pd.DataFrame(
            [
                {
                    "Discussion / Action Point": "",
                    "Action By": "Fabtech",
                    "Target Date": (datetime.date.today() + datetime.timedelta(days=7)).strftime("%d-%m-%Y"),
                    "Status": "Open",
                }
            ]
        ),
    )

    points_df = st.data_editor(
        default_pts,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Discussion / Action Point": st.column_config.TextColumn("Discussion / Action Point", width="large", required=True),
            "Action By": st.column_config.TextColumn("Action By", width="medium"),
            "Target Date": st.column_config.TextColumn("Target Date", width="small"),
            "Status": st.column_config.SelectboxColumn(
                "Status",
                options=["Open", "In Progress", "Completed", "Closed", "Hold", "Info Only"],
                default="Open",
                width="small",
            ),
        },
        key=f"pts_{slugify_company(active_company)}",
    )

    remarks = st.text_area("Remarks / Next Meeting", placeholder="Optional notes or next meeting date/time.")

    meta = {
        "mom_no": mom_no,
        "date": meeting_date.strftime("%d-%m-%Y"),
        "time": meeting_time,
        "subject": subject,
        "client_name": active_company,
        "venue": venue,
        "prepared_by": prepared_by,
    }

    pdf_bytes = generate_mom_pdf(meta, fabtech_attendees, other_attendees, points_df, remarks, logo_path=active_logo)
    safe_ref = "".join(c if c.isalnum() or c in "-_" else "_" for c in mom_no)
    pdf_save_path = company_paths["pdf_dir"] / f"{safe_ref}.pdf"

    b1, b2 = st.columns(2)
    with b1:
        if st.button("Save MoM & PDF to Company Folder", type="primary", use_container_width=True):
            if not mom_no.strip():
                st.error("Please enter a MoM Reference No.")
            else:
                pdf_save_path.write_bytes(pdf_bytes)
                log_file_saved = save_company_mom(active_company, meta, fabtech_attendees, other_attendees, points_df, remarks)
                if carry_key in st.session_state:
                    del st.session_state[carry_key]
                st.success(f"Saved PDF to `{pdf_save_path}` and updated `{log_file_saved.name}`.")
    with b2:
        st.download_button(
            label="Download PDF Now",
            data=pdf_bytes,
            file_name=f"{safe_ref}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
