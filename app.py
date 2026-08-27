import json
import os
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="PV Design Criteria - Project Summary", page_icon="☀️", layout="wide"
)

# Custom CSS for professional styling, table-like headers, centered units input, and light green background
st.markdown(
    """
    <style>
    /* Uniform height and styling for inputs */
    div.stTextInput > div > div > input {
        height: 38px;
    }
    div.stSelectbox > div > div > div {
        min-height: 38px;
    }
    
    /* Specific styling for Units text inputs to have a light green background and centered text */
    input[aria-label^="Units_"] {
        background-color: #e8f5e9 !important;
        color: #1b5e20 !important;
        font-weight: 500;
        text-align: center !important;
    }

    /* Center-align column headers */
    .header-col {
        text-align: center;
        font-weight: bold;
        font-size: 15px;
        text-transform: uppercase;
        color: #31333F;
    }
    
    /* Chapter section container styling */
    .chapter-container {
        background-color: #f8f9fa;
        padding: 20px;
        border-radius: 8px;
        border: 1px solid #e0e0e0;
        margin-bottom: 20px;
    }

    /* Enhanced table-effect header banner for chapters */
    .chapter-title-banner {
        background: linear-gradient(135deg, #e3f2fd 0%, #bbdefb 100%);
        padding: 14px 20px;
        border-radius: 6px;
        border-left: 5px solid #1976d2;
        margin-bottom: 15px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.08);
    }
    .chapter-title-banner h2 {
        margin: 0;
        color: #0d47a1;
        font-size: 24px;
        font-weight: 700;
    }

    /* Subheader styling */
    .subheader-title {
        font-size: 18px;
        font-weight: bold;
        color: #1f77b4;
        margin-top: 15px;
        margin-bottom: 10px;
        border-bottom: 2px solid #1f77b4;
        padding-bottom: 4px;
    }
    
    /* Compact file uploader styling */
    div[data-testid="stFileUploader"] {
        padding: 0px;
    }
    div[data-testid="stFileUploader"] section {
        padding: 4px 8px !important;
        min-height: 38px !important;
    }
    div[data-testid="stFileUploader"] section button {
        padding: 2px 8px !important;
        font-size: 12px !important;
    }
    </style>
""",
    unsafe_allow_html=True,
)

EXCEL_PATH = "PV Design - test.xlsx"
DATA_STORE = "project_revisions_data.json"
UPLOAD_DIR = "uploaded_files"

if not os.path.exists(UPLOAD_DIR):
  os.makedirs(UPLOAD_DIR)


@st.cache_data
def load_template_structure():
  df = pd.read_excel(EXCEL_PATH, sheet_name=0, header=None)
  chapters = {}
  current_chapter = None
  current_subheader = None

  exact_subheaders = {
      "0. PROJECT DATA": ["System Voltages", "Operation Period"],
      "1. MAIN EQUIPMENT": ["PV Modules", "Racking Struture", "Inverter"],
      "2. ELECTRICAL DESIGN": [
          "LV DC System - PV Modules",
          "LV DC System - Feeder",
          "String Box/DC Bus Box",
          "Grounding system",
          "Inverters",
          "Transformer Station",
          "MV AC System",
          "HV Substation",
          "HV Line",
          "Length",
          "Cable Cross-Section",
          "Cable Material",
      ],
      "3. MECHANICAL & CIVIL DESIGN": [
          "Racking structure",
          "Racking Structure Foundation System",
          "Roads",
          "Drainage",
          "Fence",
          "PCS Foundation",
          "Horizontal drills",
          "Laydownyard",
          "Buildings",
      ],
      "4. ELECTRICAL LOSSES AND VOLTAGE DROP": [
          "LV DC System",
          "LV AC System",
          "MV System",
          "MV Transformer",
          "HV Transformer",
          "HV Interconection Line",
          "Total Energy losses (Inverter - POI)",
      ],
      "5. MONITORING, CONTROL AND SECURITY SYSTEM": [
          "Communication System",
          "Monitoring System",
          "Meteo Station",
          "Security System",
      ],
      "6. ENERGY PRODUCTION (EPC)": [],
      "7. ENVIRONMENTAL DATA": [
          "SOLAR RADIATION",
          "HUMIDITY",
          "TEMPERATURE",
          "SNOW",
          "WIND",
          "CORROSION",
          "LIGHTNING",
          "HAIL STORM",
          "ENVIRONMENTAL RISK",
          "ENVIRONMENT",
          "AMONIA CONCENTRATION RISK",
          "OTHER",
      ],
      "8. BUILDING CODE": ["BUILDING CODE DATA"],
      "9. ADDITIONAL DESIGN ITEMS": [],
  }

  for idx, row in df.iterrows():
    col1 = row[1]
    col2 = row[2]
    col3 = row[3]

    if pd.notna(col1):
      c1_str = str(col1).strip()
      if any(c1_str.startswith(f"{i}.") for i in range(10)):
        current_chapter = c1_str
        chapters[current_chapter] = []
        current_subheader = None
        continue

      if (
          current_chapter
          and c1_str != "Item"
          and not c1_str.startswith("Notes:")
      ):
        chapter_subs = exact_subheaders.get(current_chapter, [])
        if c1_str in chapter_subs:
          current_subheader = c1_str
          continue

        units = (
            str(col2).strip()
            if pd.notna(col2) and str(col2).strip() != "nan"
            else ""
        )
        default_val = (
            str(col3).strip()
            if pd.notna(col3) and str(col3).strip() != "nan"
            else ""
        )

        options = []
        is_file_upload = False
        u_lower = units.lower()
        d_lower = default_val.lower()

        if (
            "attach file" in d_lower
            or "*.pan" in d_lower
            or "*.ond" in d_lower
        ):
          is_file_upload = True
        elif (
            u_lower == "select"
            or "yes/no" in u_lower
            or "yes/no" in d_lower
            or "/" in default_val
            or "\\" in default_val
        ):
          if (
              ("yes" in d_lower and "no" in d_lower)
              or "yes/no" in d_lower
              or u_lower == "yes/no"
          ):
            options = ["", "YES", "NO"]
          elif "/" in default_val:
            options = [""] + [p.strip() for p in default_val.split("/")]
          elif "\\" in default_val:
            options = [""] + [p.strip() for p in default_val.split("\\")]
          elif u_lower == "select":
            options = (
                [""] + [p.strip() for p in default_val.split("/")]
                if "/" in default_val
                else ["", "YES", "NO"]
            )
          else:
            options = [""] + [p.strip() for p in default_val.split("/")]
        elif "buried" in d_lower or "aerial" in d_lower:
          options = ["", "Buried", "Aerial", "Direct Buried", "Conduits"]
        elif "leapfrog" in d_lower:
          options = ["", "Leapfrog (preferred option)", "Daisy Chain"]
        elif "dc bus" in d_lower or "string box" in d_lower:
          options = ["", "DC Bus", "String box", "String inverter"]
        elif "solar duty" in d_lower:
          options = ["", "Solar Duty", "Standard Duty"]
        elif "trefoil" in d_lower:
          options = ["", "Trefoil", "Triplex", "Flat"]
        elif (
            "fixed / tracker" in d_lower
            or "fixed / tracker / east-west / floating" in d_lower
        ):
          options = ["", "Fixed", "Tracker", "East-West", "Floating"]

        chapters[current_chapter].append({
            "id": f"{current_chapter}_{idx}_{c1_str}",
            "item": c1_str,
            "subheader": current_subheader,
            "units": units,
            "default": default_val,
            "options": options,
            "is_file": is_file_upload,
        })
  return chapters


chapters_structure = load_template_structure()


def load_data():
  if os.path.exists(DATA_STORE):
    try:
      with open(DATA_STORE, "r", encoding="utf-8") as f:
        return json.load(f)
    except Exception:
      pass

  initial_data = {"Rev 00": {}}
  for ch, items in chapters_structure.items():
    for item in items:
      initial_data["Rev 00"][item["id"]] = {
          "unit_val": item["units"],
          "owner_val": item["default"],
          "bidder_val": "",
          "comment": "",
          "file_name": "",
      }
  return initial_data


if "revisions_data" not in st.session_state:
  st.session_state["revisions_data"] = load_data()

st.title("☀️ PV DESIGN CRITERIA - PROJECT SUMMARY")
st.markdown("Interactive tool for PV project data management and revision tracking.")

st.sidebar.header("📁 Revision Management")
revisions_list = list(st.session_state["revisions_data"].keys())
selected_rev = st.sidebar.selectbox("Select Active Revision", revisions_list)

st.sidebar.markdown("---")
st.sidebar.subheader("Create New Revision")
new_rev_name = st.sidebar.text_input("Revision name (e.g. Rev 01)")
if st.sidebar.button("Duplicate and Create Revision"):
  if new_rev_name and new_rev_name not in st.session_state["revisions_data"]:
    import copy

    st.session_state["revisions_data"][new_rev_name] = copy.deepcopy(
        st.session_state["revisions_data"][selected_rev]
    )
    with open(DATA_STORE, "w", encoding="utf-8") as f:
      json.dump(st.session_state["revisions_data"], f, ensure_ascii=False, indent=4)
    st.sidebar.success(f"Revision {new_rev_name} successfully created!")
    st.rerun()
  elif new_rev_name in st.session_state["revisions_data"]:
    st.sidebar.error("Revision already exists.")

if st.sidebar.button("💾 Save Changes"):
  with open(DATA_STORE, "w", encoding="utf-8") as f:
    json.dump(st.session_state["revisions_data"], f, ensure_ascii=False, indent=4)
  st.sidebar.success("Changes successfully saved to disk!")

chapter_names = list(chapters_structure.keys())
tabs = st.tabs(chapter_names + ["📊 Revisions Comparison"])

for idx, chapter in enumerate(chapter_names):
  with tabs[idx]:
    st.markdown(f"<div class='chapter-container'>", unsafe_allow_html=True)

    st.markdown(
        f"""
        <div class='chapter-title-banner'>
            <h2>Chapter: {chapter}</h2>
        </div>
    """,
        unsafe_allow_html=True,
    )

    st.markdown(
        "Modify **Owner Criteria**, **Bidder Criteria**, attach files if"
        " applicable, and add **comments**."
    )

    items = chapters_structure[chapter]

    cols = st.columns([3, 1, 2, 2, 3])
    cols[0].markdown(
        "<div class='header-col'>ITEM</div>", unsafe_allow_html=True
    )
    cols[1].markdown(
        "<div class='header-col'>UNITS</div>", unsafe_allow_html=True
    )
    cols[2].markdown(
        "<div class='header-col'>OWNER CRITERIA</div>", unsafe_allow_html=True
    )
    cols[3].markdown(
        "<div class='header-col'>BIDDER CRITERIA</div>", unsafe_allow_html=True
    )
    cols[4].markdown(
        "<div class='header-col'>COMMENTS / JUSTIFICATION</div>",
        unsafe_allow_html=True,
    )
    st.markdown("---")

    current_sub = None
    for i_item, item in enumerate(items):
      if item["subheader"] != current_sub:
        current_sub = item["subheader"]
        if current_sub:
          st.markdown(
              f"<div class='subheader-title'>{current_sub}</div>",
              unsafe_allow_html=True,
          )

      item_id = item["id"]
      if item_id not in st.session_state["revisions_data"][selected_rev]:
        st.session_state["revisions_data"][selected_rev][item_id] = {
            "unit_val": item["units"],
            "owner_val": item["default"],
            "bidder_val": "",
            "comment": "",
            "file_name": "",
        }

      c0, c1, c2, c3, c4 = st.columns([3, 1, 2, 2, 3])
      c0.write(f"- {item['item']}")

      current_unit = (
          st.session_state["revisions_data"][selected_rev][item_id]
          .get("unit_val", item["units"])
      )
      new_unit = c1.text_input(
          f"Units_{item_id}",
          value=current_unit,
          key=f"unit_{selected_rev}_{item_id}",
          label_visibility="collapsed",
      )

      current_owner = st.session_state["revisions_data"][selected_rev][item_id][
          "owner_val"
      ]
      current_file = st.session_state["revisions_data"][selected_rev][item_id][
          "file_name"
      ]

      if item["is_file"]:
        sub_cols = c2.columns([2, 1])
        uploaded_file = sub_cols[0].file_uploader(
            f"File_{item_id}",
            label_visibility="collapsed",
            key=f"file_{selected_rev}_{item_id}",
        )
        if uploaded_file is not None:
          file_path = os.path.join(UPLOAD_DIR, uploaded_file.name)
          with open(file_path, "wb") as f:
            f.write(uploaded_file.getbuffer())
          current_file = uploaded_file.name
          st.session_state["revisions_data"][selected_rev][item_id][
              "file_name"
          ] = current_file
          st.session_state["revisions_data"][selected_rev][item_id][
              "owner_val"
          ] = current_file

        if current_file:
          sub_cols[1].markdown(
              f"<small style='color:green;'>📎 {current_file}</small>",
              unsafe_allow_html=True,
          )
        else:
          if current_owner and current_owner != "attach file":
            sub_cols[1].markdown(
                f"<small>{current_owner}</small>", unsafe_allow_html=True
            )
          else:
            sub_cols[1].markdown(
                "<small style='color:gray;'>Empty</small>",
                unsafe_allow_html=True,
            )
        new_owner = current_owner
      elif item["options"]:
        opt_idx = 0
        if current_owner in item["options"]:
          opt_idx = item["options"].index(current_owner)
        new_owner = c2.selectbox(
            f"Owner_{item_id}",
            item["options"],
            index=opt_idx,
            key=f"own_{selected_rev}_{item_id}",
            label_visibility="collapsed",
        )
      else:
        new_owner = c2.text_input(
            f"Owner_{item_id}",
            value=current_owner,
            key=f"own_{selected_rev}_{item_id}",
            label_visibility="collapsed",
        )

      current_bidder = st.session_state["revisions_data"][selected_rev][
          item_id
      ]["bidder_val"]
      new_bidder = c3.text_input(
          f"Bidder_{item_id}",
          value=current_bidder,
          key=f"bid_{selected_rev}_{item_id}",
          label_visibility="collapsed",
      )

      current_comment = st.session_state["revisions_data"][selected_rev][
          item_id
      ]["comment"]
      new_comment = c4.text_input(
          f"Comment_{item_id}",
          value=current_comment,
          key=f"com_{selected_rev}_{item_id}",
          label_visibility="collapsed",
      )

      st.session_state["revisions_data"][selected_rev][item_id][
          "unit_val"
      ] = new_unit
      st.session_state["revisions_data"][selected_rev][item_id][
          "owner_val"
      ] = new_owner
      st.session_state["revisions_data"][selected_rev][item_id][
          "bidder_val"
      ] = new_bidder
      st.session_state["revisions_data"][selected_rev][item_id][
          "comment"
      ] = new_comment

      if chapter == "0. PROJECT DATA" and item["item"] == "Revision":
        st.markdown(
            "<hr style='margin-top: 15px; margin-bottom: 15px; border: 0;"
            " border-top: 2px solid #b0bec5;'>",
            unsafe_allow_html=True,
        )

    st.markdown("</div>", unsafe_allow_html=True)

with tabs[-1]:
  st.header("📊 Revisions Comparison & Evolution")
  st.markdown(
      "Select two revisions to compare changes made in criteria, bidder"
      " offers, and attached files."
  )

  rev_options = list(st.session_state["revisions_data"].keys())
  if len(rev_options) >= 2:
    col_a, col_b = st.columns(2)
    r1 = col_a.selectbox("Base Revision", rev_options, index=0)
    r2 = col_b.selectbox(
        "Compared Revision", rev_options, index=len(rev_options) - 1
    )

    diff_rows = []
    for ch, items in chapters_structure.items():
      for item in items:
        iid = item["id"]
        val1 = st.session_state["revisions_data"][r1].get(iid, {})
        val2 = st.session_state["revisions_data"][r2].get(iid, {})

        if val1 != val2:
          diff_rows.append({
              "Chapter": ch,
              "Item": item["item"],
              f"Unit ({r1})": val1.get("unit_val", ""),
              f"Unit ({r2})": val2.get("unit_val", ""),
              f"Owner ({r1})": val1.get("owner_val", ""),
              f"Owner ({r2})": val2.get("owner_val", ""),
              f"Bidder ({r1})": val1.get("bidder_val", ""),
              f"Bidder ({r2})": val2.get("bidder_val", ""),
              f"Comment ({r2})": val2.get("comment", ""),
          })

    if diff_rows:
      df_diff = pd.DataFrame(diff_rows)
      st.dataframe(df_diff, use_container_width=True)
    else:
      st.info("No differences found between the two selected revisions.")
  else:
    st.warning("Please create at least a second revision to view the comparison.")