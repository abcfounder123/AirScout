from datetime import datetime, timedelta

import streamlit as st

from ear_engine import (
    MM_TZ,
    ExcelExporter,
    TelegramWebScraper,
    clean_before_id,
    clean_channel_name,
    clean_filename,
)

st.set_page_config(
    page_title="Telegram EAR Excel Exporter",
    page_icon="✈️",
    layout="centered",
)

# ဖုန်းနှင့် ကွန်ပျူတာ နှစ်မျိုးလုံးတွင် နှိပ်ရလွယ်ကူစေရန် CSS ချိန်ညှိခြင်း
st.markdown(
    """
    <style>
    .stButton > button, .stDownloadButton > button {
        width: 100%;
        min-height: 48px;
        font-size: 16px;
        font-weight: 600;
        border-radius: 10px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("✈️ Telegram EAR Excel Exporter")
st.caption(
    "Public Telegram Channel မှ message များကို မြန်မာစံတော်ချိန် (MMT) ဖြင့် Excel (.xlsx) အလိုအလျောက် ခွဲထုတ်ပေးသည့် Hybrid Web App"
)

now_mm = datetime.now(MM_TZ).date()
default_start = now_mm - timedelta(days=4)

# Input Form (လိုအပ်သော အချက် ၄ မျိုး)
with st.form("scrape_form"):
    channel_input = st.text_input(
        "၁။ Channel အမည် (သို့မဟုတ် Link)",
        value="earorg",
        placeholder="ဥပမာ: earorg သို့မဟုတ် https://t.me/earorg",
    )

    col1, col2 = st.columns(2)
    with col1:
        start_date_in = st.date_input("၂။ အစရက်စွဲ (MMT)", value=default_start)
    with col2:
        end_date_in = st.date_input("အဆုံးရက်စွဲ (MMT)", value=now_mm)

    before_id_input = st.text_input(
        "၃။ START_BEFORE_ID (Optional)",
        value="",
        placeholder="မထည့်လည်းရပါသည် (ဥပမာ: 4520 သို့မဟုတ် https://t.me/earorg/4520)",
        help="ရက်စွဲဟောင်းရှာလျှင် အဆုံးရက်စွဲအနီးစပ်ဆုံး Post ID သို့မဟုတ် Link ထည့်ခြင်းဖြင့် ပိုမြန်စေပါသည်။",
    )

    filename_input = st.text_input(
        "၄။ သိမ်းမည့်ဖိုင်အမည် (.xlsx)",
        value=f"EAR_{default_start:%Y%m%d}_to_{now_mm:%Y%m%d}.xlsx",
        placeholder="ဥပမာ: EAR_Last5Days.xlsx",
    )

    submitted = st.form_submit_button("🚀 Excel ဖိုင် ထုတ်ယူမည်", type="primary")

if submitted:
    channel_clean = clean_channel_name(channel_input)
    before_id_clean = clean_before_id(before_id_input)
    output_filename = clean_filename(filename_input)

    if not channel_clean:
        st.error("Channel အမည်ကို မှန်ကန်စွာ ထည့်ပေးပါ။")
    elif start_date_in > end_date_in:
        st.error("အစရက်စွဲသည် အဆုံးရက်စွဲထက် နောက်ကျ၍မရပါ။")
    elif before_id_input.strip() and before_id_clean is None:
        st.error("START_BEFORE_ID ပုံစံ မမှန်ပါ။ နံပါတ် (ဥပမာ 4520) သို့မဟုတ် Post Link ထည့်ပေးပါ။")
    else:
        start_dt = datetime(
            start_date_in.year, start_date_in.month, start_date_in.day, 0, 0, 0, tzinfo=MM_TZ
        )
        end_dt = datetime(
            end_date_in.year, end_date_in.month, end_date_in.day, 23, 59, 59, tzinfo=MM_TZ
        )

        scraper = TelegramWebScraper(channel_clean, delay_sec=1.0)

        with st.status(f"@{channel_clean} မှ message များ ဆွဲယူနေပါသည်...", expanded=True) as status:
            progress_box = st.empty()

            def on_progress(page: int, oldest_dt, count: int):
                oldest_str = oldest_dt.strftime("%Y-%m-%d %H:%M") if oldest_dt else "N/A"
                progress_box.write(
                    f"📄 Page **{page}** စစ်ဆေးပြီး | အဟောင်းဆုံးရက်: `{oldest_str}` | ရရှိပြီး: **{count}** ခု"
                )

            try:
                rows = scraper.scrape(
                    start_dt=start_dt,
                    end_dt=end_dt,
                    start_before_id=before_id_clean,
                    on_progress=on_progress,
                )
            except Exception as exc:
                status.update(label="ဆွဲယူမှု မအောင်မြင်ပါ", state="error")
                st.error(f"Error ဖြစ်ပွားပါသည်: {exc}")
                rows = None

            if rows is not None:
                if len(rows) == 0:
                    status.update(label="သတ်မှတ်ရက်စွဲအတွင်း message မတွေ့ပါ", state="complete")
                    st.warning(
                        "သတ်မှတ်ရက်စွဲအတွင်း message မတွေ့ပါ။ Channel သည် Public Web Preview ဖွင့်ထားခြင်း ရှိ/မရှိ နှင့် ရက်စွဲ/START_BEFORE_ID ကို ပြန်စစ်ပေးပါ။"
                    )
                    st.session_state.pop("export_result", None)
                else:
                    excel_bytes = ExcelExporter.to_bytes(rows, sheet_title="EAR")
                    st.session_state["export_result"] = {
                        "rows": rows,
                        "excel_bytes": excel_bytes,
                        "filename": output_filename,
                        "channel": channel_clean,
                    }
                    status.update(
                        label=f"ပြီးပါပြီ — စုစုပေါင်း {len(rows)} ကြောင်း ထုတ်ယူပြီးပါပြီ",
                        state="complete",
                        expanded=False,
                    )

# ရလဒ်ပြသခြင်းနှင့် Download ခလုတ် (Session State ဖြင့် ထိန်းထားသဖြင့် Download နှိပ်လျှင် မပျောက်ပါ)
if "export_result" in st.session_state:
    res = st.session_state["export_result"]
    rows = res["rows"]

    st.divider()
    st.subheader(f"📊 ရလဒ်အနှစ်ချုပ် (@{res['channel']})")

    dep_count = sum(1 for r in rows if r["_event_type"] == "departure")
    pass_count = sum(1 for r in rows if r["_event_type"] == "passing")
    arr_count = sum(1 for r in rows if r["_event_type"] == "arrival")

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("စုစုပေါင်း", len(rows))
    m2.metric("ပျံတက်", dep_count)
    m3.metric("ဖြတ်ပျံ / ပျံဝဲ", pass_count)
    m4.metric("ဆင်းသက်", arr_count)

    st.download_button(
        label=f"📥 Excel ဖိုင် Download ဆွဲရန် ({res['filename']})",
        data=res["excel_bytes"],
        file_name=res["filename"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    preview_rows = [
        {
            "No": i,
            "Date": str(r["Date"]),
            "Aircraft": r["Aircraft"],
            "Dep Base": r["Departure Base"],
            "Dep Time": r["Departure Time"].strftime("%H:%M") if r["Departure Time"] else "",
            "Pass From": r["Passing (From Base)"],
            "Flying Place": r["Flying Place"],
            "Pass Time": r["Passing Time"].strftime("%H:%M") if r["Passing Time"] else "",
            "Arr Base": r["Arrival Base"],
            "Arr Time": r["Arrival Time"].strftime("%H:%M") if r["Arrival Time"] else "",
            "Sent Time (MMT)": r["Message Sent Time (MMT)"],
        }
        for i, r in enumerate(rows, start=1)
    ]

    with st.expander("🔍 ထွက်လာသော Data နမူနာ ကြည့်ရန်", expanded=True):
        st.dataframe(preview_rows, use_container_width=True, hide_index=True)


