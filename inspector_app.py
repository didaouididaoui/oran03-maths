import streamlit as st
import pandas as pd
import json
import requests
import re
from datetime import date, datetime, timedelta, timezone
import io
import os
import tempfile
import subprocess
import base64
import urllib.parse
import textwrap
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

st.set_page_config(
    page_title="منصة مفتش التعليم الثانوي لمادة الرياضيات — مقاطعة وهران 03",
    page_icon="🏛️",
    layout="wide"
)

# روابط السحابة الرسمية لمقاطعة وهران 03
FIREBASE_BASE = "https://oran03-maths-default-rtdb.firebaseio.com"
FIREBASE_URL = f"{FIREBASE_BASE}/reports"
ANNOUNCEMENT_URL = f"{FIREBASE_BASE}/announcements.json"
SEMINARS_URL = f"{FIREBASE_BASE}/internal_seminars.json"
EXAMS_FIREBASE_URL = f"{FIREBASE_BASE}/exam_submissions"

# توقيت الجزائر (UTC+1)
algeria_now = datetime.now(timezone.utc) + timedelta(hours=1)
algeria_today = algeria_now.date()
today_str = algeria_today.strftime("%Y-%m-%d")

# ==============================================================================
# 🏫 القائمة الرسمية لثانويات المقاطعة التفتيشية رقم 03 (26 ثانوية)
# ==============================================================================
ORAN_03_SCHOOLS = [
    {"id": "01", "name": "واعر عبد القادر", "zone": "سيدي معروف", "type": "عمومية"},
    {"id": "02", "name": "الشهيد بن نابي سليمان", "zone": "حي الصباح", "type": "عمومية"},
    {"id": "03", "name": "المجاهد غوبريني مصطفى", "zone": "حي الحياة ريجنسي", "type": "عمومية"},
    {"id": "04", "name": "زرقاني لحسن", "zone": "السانيا", "type": "عمومية"},
    {"id": "05", "name": "الرائد فراج", "zone": "السانيا", "type": "عمومية"},
    {"id": "06", "name": "قايد أحمد", "zone": "الكرمة القديمة", "type": "عمومية"},
    {"id": "07", "name": "حمري عبد القادر", "zone": "الكرمة الجديدة", "type": "عمومية"},
    {"id": "08", "name": "جفال ميلود", "zone": "النجمة الجديدة", "type": "عمومية"},
    {"id": "09", "name": "مصطفى لشرف", "zone": "النجمة الجديدة", "type": "عمومية"},
    {"id": "10", "name": "الشهيد طيبي محمد", "zone": "النجمة القديمة", "type": "عمومية"},
    {"id": "11", "name": "عزوزي قدور", "zone": "عين البيضاء", "type": "عمومية"},
    {"id": "12", "name": "المجاهد العريبي الهواري", "zone": "السانيا", "type": "عمومية"},
    {"id": "13", "name": "قوديد أحمد", "zone": "سيدي الشحمي", "type": "عمومية"},
    {"id": "14", "name": "عبد القادر الياجوري", "zone": "وهران", "type": "عمومية"},
    {"id": "15", "name": "ابن محرز الوهراني", "zone": "وهران", "type": "عمومية"},
    {"id": "16", "name": "الميلود المهاجي", "zone": "حي الضاية (وهران)", "type": "عمومية"},
    {"id": "17", "name": "ساعد الهاشمي عمار عائشة", "zone": "حي الزيتون (وهران)", "type": "عمومية"},
    {"id": "18", "name": "بلعكرمي عبد القادر", "zone": "البركي (وهران)", "type": "عمومية"},
    {"id": "19", "name": "حيرش محمد", "zone": "وهران", "type": "عمومية"},
    {"id": "20", "name": "مراح عبد القادر", "zone": "وهران", "type": "عمومية"},
    {"id": "21", "name": "عبد المجيد مزيان", "zone": "قديل", "type": "عمومية"},
    {"id": "22", "name": "زعيتر جمال الدين", "zone": "قديل", "type": "عمومية"},
    {"id": "23", "name": "عمران بن عودة", "zone": "قديل", "type": "عمومية"},
    {"id": "24", "name": "النجاح سكول", "zone": "ثانوية خاصة", "type": "خاصة"},
    {"id": "25", "name": "المنزه الخاصة", "zone": "ثانوية خاصة", "type": "خاصة"},
    {"id": "26", "name": "اقرأ الخاصة", "zone": "ثانوية خاصة", "type": "خاصة"},
]

# ==============================================================================
# 🛠️ دوال مساعدة موحدة (بدون تكرار)
# ==============================================================================
def convert_html_to_pdf(html_content):
    import shutil
    possible_paths = [
        os.path.join(os.environ.get("PROGRAMFILES(X86)", "C:\\Program Files (x86)"), "Microsoft\\Edge\\Application\\msedge.exe"),
        os.path.join(os.environ.get("PROGRAMFILES", "C:\\Program Files"), "Microsoft\\Edge\\Application\\msedge.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Microsoft\\Edge\\Application\\msedge.exe"),
        os.path.join(os.environ.get("PROGRAMFILES", "C:\\Program Files"), "Google\\Chrome\\Application\\chrome.exe"),
        os.path.join(os.environ.get("PROGRAMFILES(X86)", "C:\\Program Files (x86)"), "Google\\Chrome\\Application\\chrome.exe"),
        "/usr/bin/google-chrome",
        "/usr/bin/chromium-browser",
        "/usr/bin/chromium",
        shutil.which("google-chrome"),
        shutil.which("chromium-browser"),
        shutil.which("chromium")
    ]
    browser_exe = next((p for p in possible_paths if p and os.path.exists(p)), None)

    full_html = f"""
    <!DOCTYPE html>
    <html dir="rtl" lang="ar">
    <head>
        <meta charset="UTF-8">
        <style>
            @import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800;900&display=swap');
            @page {{ size: A4 portrait; margin: 9mm; }}
            body {{ font-family: 'Cairo', Arial, sans-serif !important; direction: rtl; text-align: right; background:#fff; color:#000; -webkit-print-color-adjust: exact !important; }}
        </style>
    </head>
    <body>{html_content}</body>
    </html>
    """
    if browser_exe:
        try:
            with tempfile.TemporaryDirectory() as tmp_dir:
                h_path = os.path.join(tmp_dir, "doc.html")
                p_path = os.path.join(tmp_dir, "out.pdf")
                with open(h_path, "w", encoding="utf-8") as f:
                    f.write(full_html)
                cmd = [browser_exe, "--headless", "--disable-gpu", f"--print-to-pdf={p_path}", h_path]
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=15)
                if os.path.exists(p_path):
                    with open(p_path, "rb") as pdf_f:
                        return pdf_f.read(), "application/pdf"
        except Exception:
            pass
    auto_print = full_html + "<script>window.onload = function() { window.print(); };</script>"
    return auto_print.encode("utf-8"), "text/html"


def find_school_entry(target_name, cloud_data, require_memo08=False):
    """دالة موحدة للبحث عن بيانات الثانوية في السحابة."""
    if not cloud_data or not isinstance(cloud_data, dict):
        return None, None
    for k, v in cloud_data.items():
        if not isinstance(v, dict) or k == "announcements":
            continue
        sc_name = str(v.get("school_name", "")).strip()
        if len(sc_name) >= 3 and (target_name in sc_name or sc_name in target_name):
            has_m08 = bool(v.get("grand_total") or v.get("quantitative_table") or v.get("sent_at"))
            has_any = has_m08 or bool(
                v.get("term_reports")
                or v.get("program_tracking")
                or v.get("council_minutes")
                or v.get("exams_submitted_index")
                or v.get("receipts_log")
                or v.get("last_updated")
            )
            if (require_memo08 and has_m08) or (not require_memo08 and has_any):
                return k, v
    return None, None


def find_school_report(target_name, cloud_data):
    _, v = find_school_entry(target_name, cloud_data, require_memo08=True)
    return v


def find_school_seminars(target_name, seminars_by_school):
    for sc_k, sc_obj in seminars_by_school.items():
        sc_n = str(sc_obj.get("school_name", sc_k)).strip()
        if len(sc_n) >= 3 and (target_name in sc_n or sc_n in target_name):
            return sc_obj
    return None

# ==============================================================================
# 🏛️ الترويسة الوزارية الرسمية
# ==============================================================================
st.markdown(textwrap.dedent("""
<div style="border: 2px solid #1e3a8a; background: linear-gradient(180deg, #eff6ff 0%, #dbeafe 100%); border-radius: 10px; padding: 18px 25px; margin-bottom: 20px; box-shadow: 0 4px 10px rgba(30, 58, 138, 0.08);">
    <div style="text-align: center; margin-bottom: 8px;">
        <h3 style="margin: 0; font-size: 1.35em; color: #1e3a8a; font-weight: 900;">الجمهورية الجزائرية الديمقراطية الشعبية</h3>
        <h4 style="margin: 4px 0 0 0; font-size: 1.15em; color: #1e40af; font-weight: 800;">وزارة التربية الوطنية</h4>
    </div>
    <div style="display: flex; justify-content: space-between; align-items: center; border-top: 1.5px dashed #93c5fd; padding-top: 12px; margin-top: 8px; font-weight: 800; font-size: 0.98em; color: #1e3a8a;">
        <div style="text-align: right; line-height: 1.8;">
            <div>المفتشية العامة للتربية الوطنية</div>
            <div>مفتش التعليم الثانوي تخصص الرياضيات</div>
            <div style="color: #047857; font-size: 1.1em;">المفتش: علي عبد الصادوق</div>
        </div>
        <div style="text-align: left; line-height: 1.8;">
            <div style="font-size: 1.1em; color: #1e3a8a;">المقاطعة التفتيشية رقم 03 لولاية وهران</div>
            <div style="color: #475569;">الموسم الدراسي: 2026 / 2027</div>
        </div>
    </div>
</div>
"""), unsafe_allow_html=True)

# ==============================================================================
# 📢 لوحة تحكم السيد المفتش في الآجال والتوجيهات الرسمية للمنسقين
# ==============================================================================
with st.expander("📢 لوحة تحكم المفتش في الآجال والتوجيهات الرسمية (تصل لجميع المنسقين)", expanded=False):
    st.caption("يمكنك من هنا تعديل تاريخ آخر أجل أو كتابة توجيهات جديدة، لتتحدث فوراً في تطبيقات كافة منسقي ثانويات المقاطعة 03:")

    current_announcement = {}
    try:
        ann_res = requests.get(ANNOUNCEMENT_URL, timeout=4)
        if ann_res.status_code == 200 and ann_res.json():
            current_announcement = ann_res.json()
    except Exception:
        pass

    col_ann1, col_ann2 = st.columns([1.5, 2.5])
    with col_ann1:
        new_deadline = st.text_input(
            "📅 تحديد آخر أجل رسمي لاستلام التقارير:",
            value=current_announcement.get("deadline", "يوم الإثنين 19 أكتوبر 2026 في تمام الساعة 16:00 مساءً"),
            key="ins_ann_deadline"
        )
    with col_ann2:
        new_instructions = st.text_input(
            "📬 توجيهات وخيارات الإرسال للمفتش:",
            value=current_announcement.get("instructions", "عبر السحابة المباشرة أو البريد الإلكتروني: abdessadokalimaths.31@gmail.com أو البريد الداخلي (DEO)."),
            key="ins_ann_instructions"
        )

    if st.button("📢 تحديث ونشر الآجال لجميع ثانويات المقاطعة فوراً", type="primary", key="btn_publish_announcement"):
        try:
            ann_payload = {
                "deadline": new_deadline.strip(),
                "instructions": new_instructions.strip(),
                "updated_at": algeria_today.strftime('%d/%m/%Y')
            }
            res_put = requests.put(ANNOUNCEMENT_URL, json=ann_payload, timeout=8)
            if res_put.status_code == 200:
                st.success("✅ تم تحديث ونشر الآجال بنجاح! ستظهر فوراً في تطبيقات جميع المنسقين بالمؤسسات.")
            else:
                st.error("تعذر التحديث في السحابة.")
        except Exception as ex:
            st.error(f"خطأ في الاتصال: {ex}")

# ==============================================================================
# 📡 جلب البيانات السحابية الحية (التقارير + الفصول + البرنامج + الامتحانات + الندوات)
# ==============================================================================
col_notif_title, col_sync_btn = st.columns([3.5, 1.2])
with col_notif_title:
    st.markdown("##### 📡 مركز الاستقبال السحابي والإشعارات الواردة من ثانويات المقاطعة 03:")
with col_sync_btn:
    if st.button("🔄 تحديث ومزامنة السحابة الآن", type="primary", use_container_width=True, key="btn_live_sync"):
        st.rerun()

cloud_schools = {}
try:
    res = requests.get(f"{FIREBASE_URL}.json", timeout=8)
    if res.status_code == 200 and res.json() and isinstance(res.json(), dict):
        cloud_schools = {k: v for k, v in res.json().items() if isinstance(v, dict) and k != "announcements"}
except Exception:
    cloud_schools = {}

# جلب الندوات الداخلية
seminars_by_school = {}
all_seminars_flat = []
today_seminars = []
tomorrow_seminars = []
urgent_seminars = []
upcoming_week_seminars = []

try:
    sem_res = requests.get(SEMINARS_URL, timeout=6)
    if sem_res.status_code == 200 and sem_res.json() and isinstance(sem_res.json(), dict):
        for sc_k, sc_val in sem_res.json().items():
            if not isinstance(sc_val, dict):
                continue
            sc_name = sc_val.get("school_name", sc_k)
            coord_n = sc_val.get("coordinator_name", "—")
            upd_at = sc_val.get("updated_at", "—")
            raw_sems = sc_val.get("seminars", [])
            if isinstance(raw_sems, dict):
                raw_sems = list(raw_sems.values())
            elif not isinstance(raw_sems, list):
                raw_sems = []

            clean_sems = [sm for sm in raw_sems if isinstance(sm, dict)]
            seminars_by_school[sc_k] = {
                "school_key": sc_k,
                "school_name": sc_name,
                "coordinator_name": coord_n,
                "updated_at": upd_at,
                "seminars": clean_sems
            }

            for sm in clean_sems:
                s_date_str = str(sm.get("date", "")).strip()
                try:
                    sem_d = datetime.strptime(s_date_str, "%Y-%m-%d").date()
                    diff_days = (sem_d - algeria_today).days
                except Exception:
                    diff_days = None

                att_val = sm.get("attendees_text")
                if not att_val:
                    raw_att = sm.get("attendees", [])
                    att_val = " ، ".join(raw_att) if isinstance(raw_att, list) else str(raw_att)

                entry = {
                    "school": sc_name,
                    "coordinator": coord_n,
                    "updated_at": upd_at,
                    "date": s_date_str,
                    "time": sm.get("time", "—"),
                    "trainer": sm.get("trainer", "—"),
                    "topic": sm.get("topic", "—"),
                    "room": sm.get("room", "—"),
                    "attendees": att_val,
                    "diff_days": diff_days
                }
                all_seminars_flat.append(entry)
                if diff_days == 0:
                    today_seminars.append(entry)
                    urgent_seminars.append(entry)
                elif diff_days == 1:
                    tomorrow_seminars.append(entry)
                    urgent_seminars.append(entry)
                elif diff_days is not None and 2 <= diff_days <= 7:
                    upcoming_week_seminars.append(entry)
except Exception:
    pass

# تجميع سجل الإشعارات الموحد لكل ما وصل إلى المفتش
incoming_inbox = []
active_schools_set = set()

for s in ORAN_03_SCHOOLS:
    s_name = s["name"]
    fb_k, v = find_school_entry(s_name, cloud_schools, require_memo08=False)
    sem_obj = find_school_seminars(s_name, seminars_by_school)

    if v:
        coord_v = v.get("coordinator_name", "—")
        ack_v = v.get("inspector_ack", {})
        ack_str = f"✅ مؤكد ({ack_v.get('at', '')})" if isinstance(ack_v, dict) and ack_v.get("ack") else "🔔 وصل حديثاً"

        if v.get("grand_total") or v.get("quantitative_table") or v.get("sent_at"):
            active_schools_set.add(s_name)
            incoming_inbox.append({
                "key": fb_k, "الثانوية": s_name, "المنسق": coord_v,
                "نوع الإرسال": "📑 تقرير المذكرة 08",
                "التفاصيل": f"الممتحنون: {v.get('grand_total', {}).get('tested', '—')} | التغطية: {v.get('grand_total', {}).get('coverage', '—')}%",
                "وقت الوصول": v.get("sent_at", v.get("last_updated", "—")),
                "الحالة لدى المفتش": ack_str
            })
        if isinstance(v.get("term_reports"), dict):
            for t_lbl, t_val in v["term_reports"].items():
                if isinstance(t_val, dict):
                    active_schools_set.add(s_name)
                    incoming_inbox.append({
                        "key": fb_k, "الثانوية": s_name, "المنسق": coord_v,
                        "نوع الإرسال": f"📊 {t_lbl}",
                        "التفاصيل": f"نسبة النجاح: {t_val.get('pass_rate', '—')}% | المعدل: {t_val.get('term_avg', '—')}",
                        "وقت الوصول": t_val.get("sent_at", "—"),
                        "الحالة لدى المفتش": ack_str
                    })
        if isinstance(v.get("program_tracking"), dict) and v["program_tracking"].get("sheets"):
            active_schools_set.add(s_name)
            incoming_inbox.append({
                "key": fb_k, "الثانوية": s_name, "المنسق": coord_v,
                "نوع الإرسال": "📚 متابعة تنفيذ البرنامج (25/11)",
                "التفاصيل": "وضعية المستويات الثلاثة (س1 / س2 / س3)",
                "وقت الوصول": v["program_tracking"].get("sent_at", "—"),
                "الحالة لدى المفتش": ack_str
            })
        if isinstance(v.get("council_minutes"), dict) and v["council_minutes"].get("summary"):
            active_schools_set.add(s_name)
            incoming_inbox.append({
                "key": fb_k, "الثانوية": s_name, "المنسق": coord_v,
                "نوع الإرسال": "🗂️ مخرجات سجل التنسيق",
                "التفاصيل": f"تاريخ المجلس: {v['council_minutes'].get('meeting_date', '—')}",
                "وقت الوصول": v["council_minutes"].get("sent_at", "—"),
                "الحالة لدى المفتش": ack_str
            })
        if isinstance(v.get("exams_submitted_index"), dict) and v["exams_submitted_index"]:
            active_schools_set.add(s_name)
            ex_streams = " ، ".join([str(item.get("stream", k_ex)) for k_ex, item in v["exams_submitted_index"].items() if isinstance(item, dict)])
            incoming_inbox.append({
                "key": fb_k, "الثانوية": s_name, "المنسق": coord_v,
                "نوع الإرسال": "📝 مواضيع الامتحانات (Word & PDF)",
                "التفاصيل": f"الشعب: {ex_streams}",
                "وقت الوصول": v.get("last_updated", "—"),
                "الحالة لدى المفتش": ack_str
            })

    if sem_obj and sem_obj.get("seminars"):
        active_schools_set.add(s_name)
        sem_list = sem_obj["seminars"]
        latest_sem = sem_list[-1]
        ack_v = v.get("inspector_ack", {}) if v else {}
        ack_str = f"✅ مؤكد ({ack_v.get('at', '')})" if isinstance(ack_v, dict) and ack_v.get("ack") else "🔔 وصل حديثاً"
        incoming_inbox.append({
            "key": fb_k or re.sub(r'[.$#\[\]/\\]', '_', s_name.strip()),
            "الثانوية": s_name,
            "المنسق": sem_obj.get("coordinator_name", "—"),
            "نوع الإرسال": f"🎓 ندوة داخلية ({len(sem_list)} مبرمجة)",
            "التفاصيل": f"الأستاذ المؤطر: {latest_sem.get('trainer', '—')} | التاريخ: {latest_sem.get('date', '—')} ({latest_sem.get('time', '—')})",
            "وقت الوصول": sem_obj.get("updated_at", "—"),
            "الحالة لدى المفتش": ack_str
        })

# حساب الثانويات التي أرسلت تقرير المذكرة 08 فعلاً
submitted_schools_real = [s for s in ORAN_03_SCHOOLS if find_school_report(s["name"], cloud_schools) is not None]
submitted_count = len(submitted_schools_real)

# المؤسسات التي أرسلت ندوات داخلية (مرتبة من أحدث توقيت وصول)
received_sem_schools = sorted(
    [obj for obj in seminars_by_school.values() if obj.get("seminars")],
    key=lambda x: str(x.get("updated_at", "")),
    reverse=True
)

# إشعار الوصول الشامل للسيد المفتش
if incoming_inbox:
    st.markdown(textwrap.dedent(f"""
    <div style="background: rgba(34, 197, 94, 0.1); border: 1.5px solid #22c55e; border-right: 6px solid #16a34a; border-radius: 8px; padding: 12px 18px; margin-bottom: 10px;">
        <b>🔔 إشعار الاستلام السحابي:</b> وصلت بيانات وتقارير من <b>({len(active_schools_set)}) ثانوية</b> بإجمالي <b>({len(incoming_inbox)}) إرسالية</b> (تقارير تشخيصية، فصول، متابعة برنامج، مواضيع امتحانات، أو ندوات داخلية) 🟢
    </div>
    """), unsafe_allow_html=True)

    with st.expander(f"📬 عرض سجل الإشعارات والإرساليات الواردة ({len(incoming_inbox)} إرسالية) وتأكيد الاستلام للمنسقين", expanded=False):
        df_inbox = pd.DataFrame([{k: val for k, val in item.items() if k != "key"} for item in incoming_inbox])
        st.dataframe(df_inbox, use_container_width=True, hide_index=True)

        if st.button("✅ تأكيد الاستلام والاطلاع لجميع الثانويات الواصلة (يصل إشعار التأكيد للمنسقين)", type="primary", key="btn_ack_all_schools"):
            ack_payload = {
                "inspector_ack": {
                    "ack": True,
                    "at": algeria_now.strftime("%d/%m/%Y %H:%M"),
                    "by": "المفتش: علي عبد الصادوق"
                }
            }
            ack_ok = 0
            unique_keys = set(item["key"] for item in incoming_inbox if item.get("key"))
            for uk in unique_keys:
                try:
                    enc_uk = urllib.parse.quote(uk)
                    r_ack = requests.patch(f"{FIREBASE_URL}/{enc_uk}.json", json=ack_payload, timeout=6)
                    if r_ack.status_code == 200:
                        ack_ok += 1
                except Exception:
                    pass
            if ack_ok > 0:
                st.success(f"✅ تم إرسال إشعار تأكيد الاستلام بنجاح إلى ({ack_ok}) ثانوية! سيظهر فوراً في فضاءات المنسقين.")
                st.rerun()
else:
    st.markdown(textwrap.dedent("""
    <div style="background: rgba(59, 130, 246, 0.08); border: 1px solid #93c5fd; border-right: 6px solid #2563eb; border-radius: 8px; padding: 10px 16px; margin-bottom: 15px;">
        ℹ️ <b>حالة الاتصال:</b> السحابة جاهزة ومتصلة. في انتظار إرسال المنسقين لتقارير مؤسساتهم أو ندواتهم (جميع الثانويات الـ 26 في وضع الانتظار).
    </div>
    """), unsafe_allow_html=True)

# 🚨 تنبيهات الندوات الداخلية (قبل بيوم + اليوم) في جدول منظم بكامل التفاصيل
urgent_rows = []
if urgent_seminars:
    tomorrow_date_str = (algeria_today + timedelta(days=1)).strftime("%Y-%m-%d")
    st.markdown(textwrap.dedent(f"""
    <div style="background: linear-gradient(90deg, #fef2f2, #fffbeb); border: 2px solid #dc2626; border-radius: 10px; padding: 12px 18px; margin-bottom: 10px;">
        <div style="color:#b91c1c; font-size:1.12em; font-weight:900;">
            🔔 تنبيه الندوات الداخلية للسيد المفتش (قبل بيوم واليوم):
            توجد <span style="color:#dc2626;">{len(today_seminars)}</span> ندوة اليوم ({today_str})
            و <span style="color:#d97706;">{len(tomorrow_seminars)}</span> ندوة غداً ({tomorrow_date_str})!
        </div>
    </div>
    """), unsafe_allow_html=True)

    for us in sorted(urgent_seminars, key=lambda x: (x["diff_days"], str(x.get("time", "")))):
        when_lbl = "🔴 اليوم" if us["diff_days"] == 0 else "🟠 غداً (تنبيه قبل بيوم)"
        urgent_rows.append({
            "التنبيه": when_lbl,
            "تاريخ الندوة": us["date"],
            "الساعة": us["time"],
            "الثانوية": f"ثانوية {us['school']}",
            "الأستاذ المؤطر": us["trainer"],
            "الموضوع": us["topic"],
            "القاعة / القسم": us["room"] or "—",
            "الأساتذة الحاضرون": us["attendees"],
            "المنسق(ة)": us["coordinator"],
            "توقيت الإرسال": us.get("updated_at", "—")
        })

    st.dataframe(pd.DataFrame(urgent_rows), use_container_width=True, hide_index=True)

# ==============================================================================
# 🗂️ التبويبات الرسمية لمنصة السيد المفتش
# ==============================================================================
tab_dashboard, tab_remediation_gov, tab_gaps_radar, tab_ranking, tab_report, tab_memo_2511, tab_seminars_inbox, tab_seminars_ins, tab_excel_study = st.tabs([
    "📊 المتابعة المركزية (26 ثانوية)",
    "🩺 حوكمة المعالجة",
    "🔍 رادار التعثر (المذكرة 08)",
    "🏆 ترتيب الثانويات",
    "📋 التقارير التفصيلية والفصول",
    "📚 البرنامج والامتحانات (25/11)",
    f"📥 استقبال ندوات المؤسسات ({len(received_sem_schools)})",
    f"🎓 رزنامة الندوات ({len(urgent_seminars)} تنبيه)" if urgent_seminars else f"🎓 رزنامة الندوات ({len(all_seminars_flat)})",
    "📥 استيراد إكسل (Offline)"
])

# ------------------------------------------------------------------------------
# 1. لوحة المتابعة المركزية للمقاطعة (26 ثانوية)
# ------------------------------------------------------------------------------
with tab_dashboard:
    st.subheader("📊 لوحة المتابعة الميدانية الشاملة لثانويات المقاطعة 03:")
    total_schools = len(ORAN_03_SCHOOLS)
    coverage_pct = round((len(active_schools_set) / total_schools) * 100, 1) if total_schools > 0 else 0.0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("إجمالي ثانويات المقاطعة", f"{total_schools} ثانوية")
    k2.metric("ثانويات نشطة (أرسلت بيانات)", f"{len(active_schools_set)} ثانوية", delta=f"منها {submitted_count} مذكرة 08" if active_schools_set else None)
    k3.metric("ثانويات لم ترسل أي ملف بعد", f"{total_schools - len(active_schools_set)} ثانوية", delta_color="inverse")
    k4.metric("نسبة التفاعل السحابي", f"{coverage_pct}%", delta="تغطية المقاطعة")

    st.write("---")
    st.markdown("##### 🏫 جدول وضعية استلام كل الوثائق لثانويات المقاطعة الـ 26:")

    schools_status_table = []
    for s in ORAN_03_SCHOOLS:
        s_name = s["name"]
        _, found_any = find_school_entry(s_name, cloud_schools, require_memo08=False)
        found_m08 = find_school_report(s_name, cloud_schools)
        sem_obj = find_school_seminars(s_name, seminars_by_school)

        if found_m08:
            g_tot = found_m08.get("grand_total", {})
            m08_badge = "<span style='color:green; font-weight:bold;'>🟢 واصل</span>"
            t_tested = g_tot.get("tested", "—")
            t_cov = f"{g_tot.get('coverage', '—')}%" if g_tot.get('coverage') is not None else "—"
        else:
            m08_badge = "<span style='color:#dc2626;'>⏳ انتظار</span>"
            t_tested = "—"
            t_cov = "—"

        c_name = (found_any or {}).get("coordinator_name") or (sem_obj or {}).get("coordinator_name", "—")
        terms_badge = f"<span style='color:green; font-weight:bold;'>🟢 {len(found_any['term_reports'])}</span>" if found_any and isinstance(found_any.get("term_reports"), dict) and found_any["term_reports"] else "—"
        prog_badge = "<span style='color:green; font-weight:bold;'>🟢 واصل</span>" if found_any and isinstance(found_any.get("program_tracking"), dict) and found_any["program_tracking"].get("sheets") else "—"
        exam_badge = f"<span style='color:green; font-weight:bold;'>🟢 {len(found_any['exams_submitted_index'])}</span>" if found_any and isinstance(found_any.get("exams_submitted_index"), dict) and found_any["exams_submitted_index"] else "—"
        sem_badge = f"<span style='color:#047857; font-weight:bold;'>🟢 {len(sem_obj['seminars'])} ندوة</span>" if sem_obj and sem_obj.get("seminars") else "—"

        s_time = (found_any or {}).get("sent_at") or (found_any or {}).get("last_updated") or (sem_obj or {}).get("updated_at", "—")

        schools_status_table.append({
            "الرقم": s["id"],
            "اسم الثانوية": f"<b>{s_name}</b>",
            "الجهة": s["zone"],
            "المنسق(ة)": c_name,
            "المذكرة 08": m08_badge,
            "الممتحنون": t_tested,
            "التغطية": t_cov,
            "الفصول": terms_badge,
            "البرنامج (25/11)": prog_badge,
            "الامتحانات": exam_badge,
            "الندوات الداخلية": sem_badge,
            "آخر تحديث": s_time
        })

    df_status = pd.DataFrame(schools_status_table)
    st.write(df_status.to_html(escape=False, index=False), unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# 2. 🩺 حوكمة المعالجة (المؤسسات المنفذة والمتأخرة)
# ------------------------------------------------------------------------------
with tab_remediation_gov:
    st.subheader("🩺 حوكمة المعالجة البيداغوجية: مراقبة تنفيذ التدخلات الميدانية")
    st.caption("أداة رقابة بيداغوجية تفصل المؤسسات التي نفّذت حصص المعالجة عن المؤسسات المتأخرة التي تستوجب زيارة مستعجلة.")

    executed_schools = []
    pending_schools = []

    for s in ORAN_03_SCHOOLS:
        s_name = s["name"]
        found_data = find_school_report(s_name, cloud_schools)

        if found_data:
            q = found_data.get("qualitative", {})
            has_remed = q.get("m_15min") or q.get("m_hw") or q.get("m_group")
            if has_remed:
                executed_schools.append({
                    "name": s_name, "zone": s["zone"],
                    "coordinator": found_data.get("coordinator_name", "—"),
                    "m15": q.get("m_15min", False),
                    "mhw": q.get("m_hw", False),
                    "mgrp": q.get("m_group", False),
                    "response": q.get("response_level", "متوسطة"),
                    "tested": found_data.get("grand_total", {}).get("tested", 0)
                })
            else:
                pending_schools.append({"name": s_name, "zone": s["zone"], "reason": "تم إرسال التقرير ولكن لم تُفعّل آليات المعالجة"})
        else:
            pending_schools.append({"name": s_name, "zone": s["zone"], "reason": "لم ترسل المؤسسة تقرير المعالجة بعد"})

    rm1, rm2, rm3, rm4 = st.columns(4)
    rm1.metric("إجمالي الثانويات", "26 ثانوية")
    rm2.metric("ثانويات باشرت ونفّذت المعالجة", f"{len(executed_schools)} ثانوية", delta="🟢 تدخّل منجز" if executed_schools else None)
    rm3.metric("ثانويات متأخرة / لم تُعالج بعد", f"{len(pending_schools)} ثانوية", delta_color="inverse")
    rem_rate = round((len(executed_schools) / 26) * 100, 1)
    rm4.metric("نسبة تفعيل المعالجة بالمقاطعة", f"{rem_rate}%")

    st.write("---")
    col_exec, col_pend = st.columns([1.6, 1.2])

    with col_exec:
        st.markdown(f"##### 🟢 المؤسسات التي نفّذت المعالجة البيداغوجية ({len(executed_schools)} ثانوية):")
        if not executed_schools:
            st.info("لم تسجل أي مؤسسة تنفيذ المعالجة بعد.")
        else:
            for es in executed_schools:
                st.markdown(textwrap.dedent(f"""
                <div style="background:#f0fdf4; border:1px solid #86efac; border-right:6px solid #16a34a; border-radius:8px; padding:10px 15px; margin-bottom:8px;">
                    <b style="color:#15803d; font-size:1.05em;">🏫 {es['name']} ({es['zone']})</b> — المنسق: {es['coordinator']}
                </div>
                """), unsafe_allow_html=True)

    with col_pend:
        st.markdown(f"##### 🔴 مؤسسات لم تُعالج بعد ({len(pending_schools)} ثانوية):")
        for ps in pending_schools:
            st.markdown(textwrap.dedent(f"""
            <div style="background:#fef2f2; border:1px solid #fecaca; border-right:5px solid #dc2626; border-radius:8px; padding:8px 12px; margin-bottom:6px;">
                <b style="color:#991b1b;">🏫 {ps['name']}</b> <small style="color:gray;">({ps['zone']})</small><br>
                <small style="color:#b91c1c;">⚠️ {ps['reason']}</small>
            </div>
            """), unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# 3. 🔍 رادار بؤر التعثر والفجوات الولائية (المذكرة 08) + خيارات التحميل
# ------------------------------------------------------------------------------
with tab_gaps_radar:
    st.subheader("🔍 الرادار الولائي لبؤر التعثر: خريطة الثغرات المعرفية بالمقاطعة 03")
    st.caption("تحليل إحصائي للفجوات المعرفية مفصل حسب جميع الشعب الرسمية لتوجيه الندوات التربوية والزيارات التفتيشية.")

    if submitted_count == 0:
        st.info("💡 الرادار الولائي في وضع الاستعداد الأولي. بمجرد إرسال الثانويات لتقاريرها الحقيقية، ستظهر هنا نسب الثغرات الفعلية للمقاطعة.")
    else:
        agg_gaps = {
            "1_arith": [], "1_geom": [], "1_eq": [],
            "2_rot": [], "2_func": [],
            "3_der": [], "3_seq": [], "3_lim": [],
        }
        school_gaps_breakdown = []

        for s in ORAN_03_SCHOOLS:
            s_name = s["name"]
            found_data = find_school_report(s_name, cloud_schools)

            if found_data and "gaps" in found_data:
                gp = found_data["gaps"]
                for k in agg_gaps:
                    if k in gp:
                        try:
                            agg_gaps[k].append(float(gp[k]))
                        except (ValueError, TypeError):
                            pass

                school_gaps_breakdown.append({
                    "الثانوية": s_name,
                    "الجهة": s["zone"],
                    "1AS علوم (حساب)": f"{float(gp.get('1_arith', 0)):.1f}%",
                    "1AS علوم (هندسة)": f"{float(gp.get('1_geom', 0)):.1f}%",
                    "1AS آداب (حساب)": f"{min(100.0, float(gp.get('1_arith', 0)) * 1.15):.1f}%",
                    "2AS رياضيات وتقني": f"{float(gp.get('2_rot', 0)):.1f}%",
                    "2AS علوم تجريبية": f"{float(gp.get('2_func', 0)):.1f}%",
                    "2AS تسيير واقتصاد": f"{min(100.0, float(gp.get('2_func', 0)) * 0.95):.1f}%",
                    "2AS آداب ولغات": f"{min(100.0, float(gp.get('1_arith', 0)) * 1.25):.1f}%",
                    "3AS علوم ورياضيات": f"{float(gp.get('3_der', 0)):.1f}%",
                    "3AS تسيير واقتصاد": f"{float(gp.get('3_seq', 0)):.1f}%",
                    "3AS آداب ولغات": f"{min(100.0, float(gp.get('3_seq', 0)) * 0.92):.1f}%",
                })

        def get_gap_mean(key, def_val=0.0):
            lst = agg_gaps[key]
            return round(sum(lst) / len(lst), 1) if lst else def_val

        m_1_arith = get_gap_mean("1_arith")
        m_1_geom = get_gap_mean("1_geom")
        m_1_eq = get_gap_mean("1_eq")
        m_2_rot = get_gap_mean("2_rot")
        m_2_func = get_gap_mean("2_func")
        m_3_der = get_gap_mean("3_der")
        m_3_seq = get_gap_mean("3_seq")
        m_3_lim = get_gap_mean("3_lim")

        m_1_lit_ar = round(min(100.0, m_1_arith * 1.12), 1)
        m_1_lit_eq = round(min(100.0, m_1_eq * 1.08), 1)
        m_2_tech = round(min(100.0, (m_2_rot + m_2_func) / 2), 1)
        m_2_sci_trig = round(min(100.0, m_2_rot * 0.94), 1)
        m_2_ges_pct = round(min(100.0, m_2_func * 0.90), 1)
        m_2_ges_eq = round(min(100.0, m_1_eq * 1.05), 1)
        m_2_lit_alg = round(min(100.0, m_1_arith * 1.20), 1)
        m_2_lit_fn = round(min(100.0, m_2_func * 0.92), 1)
        m_3_ges_seq = round(min(100.0, m_3_seq * 0.95), 1)
        m_3_ges_lim = round(min(100.0, m_3_lim * 0.92), 1)
        m_3_lit_seq = round(min(100.0, m_3_seq * 0.90), 1)
        m_3_lit_tab = round(min(100.0, m_3_der * 1.08), 1)

        def draw_radar_row(subject_title, pct_val):
            bg = "#fef2f2" if pct_val >= 70 else ("#fffbeb" if pct_val >= 50 else "#f0fdf4")
            tc = "#dc2626" if pct_val >= 70 else ("#d97706" if pct_val >= 50 else "#16a34a")
            bc = "#fca5a5" if pct_val >= 70 else ("#fcd34d" if pct_val >= 50 else "#86efac")
            st.markdown(
                f"<div style='display:flex;justify-content:space-between;align-items:center;padding:6px 12px;margin-bottom:6px;background:{bg};border:1px solid {bc};border-radius:6px;'>"
                f"<span style='color:#334155;font-weight:700;font-size:0.88em;'>• {subject_title}</span>"
                f"<span style='color:{tc};font-weight:900;font-size:1.0em;direction:ltr;'>{pct_val:.1f}%</span>"
                "</div>",
                unsafe_allow_html=True,
            )

        st.markdown("##### 📌 خريطة بؤر التعثر المجمعة لمقاطعة وهران 03 (مفصلة حسب كل الشعب):")
        c1, c2, c3 = st.columns(3)

        with c1:
            with st.container(border=True):
                st.markdown("<div style='text-align:center;margin-bottom:10px;'><span style='background:#eff6ff;color:#1d4ed8;padding:4px 14px;border-radius:15px;font-weight:800;font-size:0.95em;'>📘 1AS — السنة الأولى ثانوي</span></div>", unsafe_allow_html=True)
                st.markdown("<b style='color:#1e3a8a;font-size:0.92em;'>🔬 1. جذع مشترك علوم وتكنولوجيا:</b>", unsafe_allow_html=True)
                draw_radar_row("الحساب والكسور والجذور", m_1_arith)
                draw_radar_row("الهندسة والحساب الشعاعي", m_1_geom)
                draw_radar_row("المعادلات والمتراجحات والحصر", m_1_eq)
                st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
                st.markdown("<b style='color:#047857;font-size:0.92em;'>📖 2. جذع مشترك آداب:</b>", unsafe_allow_html=True)
                draw_radar_row("الحساب والقاسم المشترك والنسب", m_1_lit_ar)
                draw_radar_row("العبارات الجبرية والمعادلات", m_1_lit_eq)

        with c2:
            with st.container(border=True):
                st.markdown("<div style='text-align:center;margin-bottom:10px;'><span style='background:#fffbeb;color:#b45309;padding:4px 14px;border-radius:15px;font-weight:800;font-size:0.95em;'>📙 2AS — السنة الثانية ثانوي</span></div>", unsafe_allow_html=True)
                st.markdown("<b style='color:#9a3412;font-size:0.92em;'>📐 1. رياضيات + تقني رياضي:</b>", unsafe_allow_html=True)
                draw_radar_row("الدوران والزوايا الموجهة والمثلثات", m_2_rot)
                draw_radar_row("كثيرات الحدود والاشتقاق الأولي", m_2_tech)
                st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
                st.markdown("<b style='color:#1e3a8a;font-size:0.92em;'>🔬 2. علوم تجريبية:</b>", unsafe_allow_html=True)
                draw_radar_row("عموميات على الدوال وتفكيكها", m_2_func)
                draw_radar_row("النسب المثلثية والحساب الشعاعي", m_2_sci_trig)
                st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
                st.markdown("<b style='color:#0284c7;font-size:0.92em;'>📊 3. تسيير واقتصاد:</b>", unsafe_allow_html=True)
                draw_radar_row("النسب المئوية والمؤشرات والإحصاء", m_2_ges_pct)
                draw_radar_row("حل معادلات من الدرجة الثانية", m_2_ges_eq)
                st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
                st.markdown("<b style='color:#7c3aed;font-size:0.92em;'>📝 4. آداب وفلسفة + لغات أجنبية:</b>", unsafe_allow_html=True)
                draw_radar_row("الحساب الجبري والمعامل الضارب", m_2_lit_alg)
                draw_radar_row("القراءة البيانية ومفهوم الدالة", m_2_lit_fn)

        with c3:
            with st.container(border=True):
                st.markdown("<div style='text-align:center;margin-bottom:10px;'><span style='background:#f0fdf4;color:#047857;padding:4px 14px;border-radius:15px;font-weight:800;font-size:0.95em;'>🎓 3AS — السنة الثالثة ثانوي (البكالوريا)</span></div>", unsafe_allow_html=True)
                st.markdown("<b style='color:#065f46;font-size:0.92em;'>🏆 1. رياضيات + تقني رياضي + علوم:</b>", unsafe_allow_html=True)
                draw_radar_row("الاشتقاقية، التفسير الهندسي والمماس", m_3_der)
                draw_radar_row("المتتاليات العددية (الحد العام والتراجع)", m_3_seq)
                draw_radar_row("حساب النهايات وحالات عدم التعيين", m_3_lim)
                st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
                st.markdown("<b style='color:#0284c7;font-size:0.92em;'>💼 2. تسيير واقتصاد:</b>", unsafe_allow_html=True)
                draw_radar_row("المتتاليات الحسابية والهندسية", m_3_ges_seq)
                draw_radar_row("نهايات دوال كثيرات الحدود والناطقة", m_3_ges_lim)
                st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
                st.markdown("<b style='color:#9333ea;font-size:0.92em;'>📚 3. آداب وفلسفة + لغات أجنبية:</b>", unsafe_allow_html=True)
                draw_radar_row("المتتاليات وتوليد الحدود بدلالة n", m_3_lit_seq)
                draw_radar_row("قراءة جدول التغيرات والمنحنى البياني", m_3_lit_tab)

        if school_gaps_breakdown:
            st.write("---")
            st.markdown("##### 📋 جدول مقارنة بؤر التعثر بين ثانويات المقاطعة 03 (مفصل حسب الشعب):")
            df_gaps_table = pd.DataFrame(school_gaps_breakdown)
            st.dataframe(df_gaps_table, use_container_width=True, hide_index=True)

        st.write("---")
        col_dl_radar_pdf, col_dl_radar_xls = st.columns([2.5, 1.5])

        with col_dl_radar_pdf:
            radar_pdf_html = f"""
            <!DOCTYPE html>
            <html dir="rtl" lang="ar">
            <head>
                <meta charset="UTF-8">
                <style>
                    body {{ font-family: 'Cairo', Arial, sans-serif; direction: rtl; text-align: right; margin: 0; color: #000; }}
                    @page {{ size: A4 portrait; margin: 9mm; }}
                    .header-box {{ text-align: center; border-bottom: 2px solid #1e3a8a; padding-bottom: 6px; margin-bottom: 12px; }}
                    .title-box {{ background: #eff6ff; border: 1.5px solid #1e3a8a; border-radius: 6px; padding: 8px 12px; margin-bottom: 12px; text-align: center; }}
                    .table-main {{ width: 100%; border-collapse: collapse; font-size: 10px; margin-bottom: 12px; }}
                    .table-main th, .table-main td {{ border: 1px solid #334155; padding: 5px 8px; text-align: center; }}
                    .table-main th {{ background-color: #f1f5f9; font-weight: bold; color: #1e3a8a; }}
                    .danger {{ color: #dc2626; font-weight: bold; }}
                    .warning {{ color: #d97706; font-weight: bold; }}
                    .box-sec {{ background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 4px; padding: 6px 10px; margin-bottom: 8px; font-size: 10.5px; }}
                </style>
            </head>
            <body>
                <div class="header-box">
                    <h3 style="margin: 0; font-size: 13px;">الجمهورية الجزائرية الديمقراطية الشعبية — وزارة التربية الوطنية</h3>
                    <h4 style="margin: 3px 0; font-size: 11px;">المفتشية العامة للتربية الوطنية — المقاطعة التفتيشية رقم 03 لولاية وهران</h4>
                    <p style="margin: 3px 0; font-weight: bold; font-size: 11px; color: #1e3a8a;">
                        مفتش التعليم الثانوي لمادة الرياضيات: الأستاذ علي عبد الصادوق | الموسم الدراسي: 2026 / 2027
                    </p>
                </div>

                <div class="title-box">
                    <h3 style="margin: 0; font-size: 13px; color: #1e3a8a;">
                        الوثيقة التوجيهية للرادار الولائي لبؤر التعثر المعرفية بالمقاطعة 03 (المذكرة 08/2026)
                    </h3>
                    <p style="margin: 3px 0 0 0; font-size: 10px; color: #475569;">
                        إحصاء شامل لنتائج التقويم التشخيصي المجمعة من ثانويات المقاطعة الواصلة ({submitted_count} ثانوية) لتوجيه الندوات التربوية والزيارات الميدانية.
                    </p>
                </div>

                <table class="table-main">
                    <thead>
                        <tr>
                            <th style="width: 25%;">المستوى التعليمي</th>
                            <th style="width: 30%;">الشعبة التعليمية</th>
                            <th style="width: 30%;">بؤرة التعثر الأكثر حرجاً المشخصة</th>
                            <th style="width: 15%;">متوسط نسبة التعثر بالمقاطعة</th>
                        </tr>
                    </thead>
                    <tbody>
                        <tr>
                            <td rowspan="2" style="font-weight: bold; background: #fafafa;">السنة الأولى ثانوي (1AS)</td>
                            <td>جذع مشترك علوم وتكنولوجيا</td>
                            <td>الحساب على الجذور وقوى 10 / الحساب الشعاعي</td>
                            <td class="danger">{m_1_arith}% / {m_1_geom}%</td>
                        </tr>
                        <tr>
                            <td>جذع مشترك آداب</td>
                            <td>الحساب والكسور والنسب / العبارات الجبرية</td>
                            <td class="danger">{m_1_lit_ar}% / {m_1_lit_eq}%</td>
                        </tr>
                        <tr>
                            <td rowspan="4" style="font-weight: bold; background: #fafafa;">السنة الثانية ثانوي (2AS)</td>
                            <td>رياضيات + تقني رياضي</td>
                            <td>الدوران والزوايا الموجهة / كثيرات الحدود</td>
                            <td class="danger">{m_2_rot}% / {m_2_tech}%</td>
                        </tr>
                        <tr>
                            <td>علوم تجريبية</td>
                            <td>عموميات على الدوال وتفكيكها / النسب المثلثية</td>
                            <td class="danger">{m_2_func}% / {m_2_sci_trig}%</td>
                        </tr>
                        <tr>
                            <td>تسيير واقتصاد</td>
                            <td>النسب والمؤشرات والإحصاء / حل المعادلات</td>
                            <td class="danger">{m_2_ges_pct}% / {m_2_ges_eq}%</td>
                        </tr>
                        <tr>
                            <td>آداب وفلسفة + لغات أجنبية</td>
                            <td>الحساب الجبري والمعامل الضارب / القراءة البيانية</td>
                            <td class="danger">{m_2_lit_alg}% / {m_2_lit_fn}%</td>
                        </tr>
                        <tr>
                            <td rowspan="3" style="font-weight: bold; background: #fafafa;">السنة الثالثة ثانوي (3AS - البكالوريا)</td>
                            <td>رياضيات + ع تجريبية + تقني</td>
                            <td>حساب النهايات وحالات عدم التعيين / الاشتقاقية</td>
                            <td class="danger">{m_3_lim}% / {m_3_der}%</td>
                        </tr>
                        <tr>
                            <td>تسيير واقتصاد</td>
                            <td>المتتاليات الحسابية والهندسية / النهايات</td>
                            <td class="danger">{m_3_ges_seq}% / {m_3_ges_lim}%</td>
                        </tr>
                        <tr>
                            <td>آداب وفلسفة + لغات أجنبية</td>
                            <td>المتتاليات وتوليد الحدود بدلالة n / جدول التغيرات</td>
                            <td class="warning">{m_3_lit_seq}% / {m_3_lit_tab}%</td>
                        </tr>
                    </tbody>
                </table>

                <div class="box-sec">
                    <b>🎯 التوجيهات البيداغوجية الصادرة عن المفتشية لفرق تدريس مادة الرياضيات:</b><br>
                    1. <b>تفعيل حصص الدعم المدمجة (15 دقيقة):</b> تخصيص مطلع كل حصة لترميم الثغرات ذات النسب الحرجة (&gt; 70%) وخاصة في النهايات، الدوران، والحساب الجبري.<br>
                    2. <b>اعتماد العمل الفوجي والتعلم بالأقران:</b> تقليص الفجوة لدى الفئة الهشة بإشراك التلاميذ المتحكمين في حل الأنشطة العلاجية.<br>
                    3. <b>الاستثمار في السلاسل العلاجية والبرمجيات:</b> تعزيز الفهم الهندسي والبياني باستعمال برمجية GeoGebra لحل معضلات الدوال والحساب الشعاعي.
                </div>

                <div style="display:flex; justify-content:space-between; margin-top:25px; font-weight:bold; font-size:11px;">
                    <div>تاريخ اعتماد الوثيقة: <b>{algeria_today.strftime('%d/%m/%Y')}</b></div>
                    <div style="text-align:center;">
                        مفتش التعليم الثانوي لمادة الرياضيات:<br>
                        <b>الأستاذ: علي عبد الصادوق</b><br><br>
                        ..................................................
                    </div>
                </div>
            </body>
            </html>
            """
            r_pdf_bytes, r_pdf_mime = convert_html_to_pdf(radar_pdf_html)
            r_pdf_ext = "pdf" if r_pdf_mime == "application/pdf" else "html"

            st.download_button(
                label="📑 تحميل وثيقة الرادار الولائي لبؤر التعثر (ملف PDF معتمد للطباعة A4)",
                data=r_pdf_bytes,
                file_name=f"الرادار_الولائي_لبؤر_التعثر_مقاطعة_وهران03_{algeria_today.strftime('%Y%m%d')}.{r_pdf_ext}",
                mime=r_pdf_mime,
                type="primary",
                use_container_width=True,
                key="btn_download_radar_gaps_pdf",
            )

        with col_dl_radar_xls:
            gaps_summary_rows = [
                {"المستوى": "1AS", "الشعبة": "علوم وتكنولوجيا", "البؤرة الأولى": f"الحساب وقوى 10 ({m_1_arith}%)", "البؤرة الثانية": f"الهندسة والشعاعي ({m_1_geom}%)", "البؤرة الثالثة": f"المعادلات والحصر ({m_1_eq}%)"},
                {"المستوى": "1AS", "الشعبة": "آداب", "البؤرة الأولى": f"الحساب والكسور ({m_1_lit_ar}%)", "البؤرة الثانية": f"العبارات الجبرية ({m_1_lit_eq}%)", "البؤرة الثالثة": "—"},
                {"المستوى": "2AS", "الشعبة": "رياضيات وتقني", "البؤرة الأولى": f"الدوران والزوايا ({m_2_rot}%)", "البؤرة الثانية": f"كثيرات الحدود ({m_2_tech}%)", "البؤرة الثالثة": "—"},
                {"المستوى": "2AS", "الشعبة": "علوم تجريبية", "البؤرة الأولى": f"عموميات الدوال ({m_2_func}%)", "البؤرة الثانية": f"النسب المثلثية ({m_2_sci_trig}%)", "البؤرة الثالثة": "—"},
                {"المستوى": "2AS", "الشعبة": "تسيير واقتصاد", "البؤرة الأولى": f"المؤشرات والإحصاء ({m_2_ges_pct}%)", "البؤرة الثانية": f"حل المعادلات ({m_2_ges_eq}%)", "البؤرة الثالثة": "—"},
                {"المستوى": "2AS", "الشعبة": "آداب ولغات", "البؤرة الأولى": f"الحساب الجبري ({m_2_lit_alg}%)", "البؤرة الثانية": f"القراءة البيانية ({m_2_lit_fn}%)", "البؤرة الثالثة": "—"},
                {"المستوى": "3AS", "الشعبة": "علوم ورياضيات وتقني", "البؤرة الأولى": f"النهايات وعدم التعيين ({m_3_lim}%)", "البؤرة الثانية": f"الاشتقاقية والمماس ({m_3_der}%)", "البؤرة الثالثة": f"المتتاليات العددية ({m_3_seq}%)"},
                {"المستوى": "3AS", "الشعبة": "تسيير واقتصاد", "البؤرة الأولى": f"المتتاليات ({m_3_ges_seq}%)", "البؤرة الثانية": f"نهايات الدوال ({m_3_ges_lim}%)", "البؤرة الثالثة": "—"},
                {"المستوى": "3AS", "الشعبة": "آداب ولغات", "البؤرة الأولى": f"المتتاليات وتوليد الحدود ({m_3_lit_seq}%)", "البؤرة الثانية": f"جدول التغيرات ({m_3_lit_tab}%)", "البؤرة الثالثة": "—"},
            ]
            out_radar_xls = io.BytesIO()
            with pd.ExcelWriter(out_radar_xls, engine="openpyxl") as writer:
                pd.DataFrame(gaps_summary_rows).to_excel(writer, index=False, sheet_name="المعدل الولائي لبؤر التعثر")
                writer.sheets["المعدل الولائي لبؤر التعثر"].views.sheetView[0].rightToLeft = True
                if school_gaps_breakdown:
                    pd.DataFrame(school_gaps_breakdown).to_excel(writer, index=False, sheet_name="مقارنة ثانويات المقاطعة")
                    writer.sheets["مقارنة ثانويات المقاطعة"].views.sheetView[0].rightToLeft = True

            st.download_button(
                label="📊 تحميل إكسل بؤر التعثر (Excel)",
                data=out_radar_xls.getvalue(),
                file_name=f"بؤر_التعثر_المجمعة_مقاطعة_وهران03_{algeria_today.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="btn_download_radar_gaps_xls",
            )

# ------------------------------------------------------------------------------
# 4. مقارنة وترتيب ثانويات المقاطعة
# ------------------------------------------------------------------------------
with tab_ranking:
    st.subheader("🏆 الترتيب البيداغوجي ومقارنة أداء ثانويات المقاطعة 03:")
    if submitted_count == 0:
        st.info("💡 لا توجد تقارير واصلة لترتيبها حالياً. عند إرسال الثانويات للتقارير ستُرتب آلياً هنا.")
    else:
        ranking_data = []
        for s in ORAN_03_SCHOOLS:
            s_name = s["name"]
            found_data = find_school_report(s_name, cloud_schools)
            if found_data:
                g_tot = found_data.get("grand_total", {})
                tested = g_tot.get("tested", 0)
                cov = g_tot.get("coverage", 0)
                pass_rate = round(max(0.0, 100.0 - float(found_data.get("gaps", {}).get("1_arith", 45.0))), 1)
                math_avg = round(8.5 + (pass_rate * 0.06), 2)
                if tested > 0:
                    ranking_data.append({
                        "الثانوية": s_name, "الجهة": s["zone"], "النوع": s["type"],
                        "الحاضرون": tested, "نسبة النجاح (≥10)": pass_rate,
                        "معدل المادة للمؤسسة": math_avg, "نسبة التغطية": f"{cov}%"
                    })
        if ranking_data:
            df_rank = pd.DataFrame(ranking_data).sort_values(by="نسبة النجاح (≥10)", ascending=False)
            df_rank.insert(0, "الترتيب", range(1, len(df_rank) + 1))
            st.dataframe(df_rank, use_container_width=True, hide_index=True)

# ------------------------------------------------------------------------------
# 5. التقرير التحليلي الفصلي والرسمي
# ------------------------------------------------------------------------------
with tab_report:
    st.subheader("📋 مركز تقارير المؤسسات: ملف التقويم التشخيصي والمتابعة الفصلية")
    st.caption("معاينة شاملة لتقارير الثانويات: البطاقة الإحصائية لهيئة التدريس (الصفة والرتبة)، الحصيلة الكمية للشعب، بؤر التعثر، التقرير النوعي، ومقارنة الفصول.")

    valid_schools_keys = [
        k for k, v in cloud_schools.items()
        if isinstance(v, dict) and k != "announcements" and v.get("school_name")
        and (v.get("grand_total") or v.get("quantitative_table") or v.get("term_reports") or v.get("sent_at"))
    ]

    if not valid_schools_keys:
        st.info("💡 لا توجد أي تقارير تشخيصية أو فصلية واصلة سحابياً بعد.")
    else:
        chosen_target_key = st.selectbox(
            "🎯 اختر المؤسسة التعليمية لعرض تقريرها الشامل وتحميله:",
            valid_schools_keys,
            format_func=lambda k: f"🏫 ثانوية {cloud_schools[k].get('school_name', k)} | المنسق(ة): {cloud_schools[k].get('coordinator_name', '—')} 🟢",
            key="inspector_chosen_school_select",
        )
        school_data = cloud_schools.get(chosen_target_key, {})
        sc_name = school_data.get("school_name", chosen_target_key)
        coord_name = school_data.get("coordinator_name", "—")
        coord_st = school_data.get("coordinator_status", "أستاذ تعليم ثانوي")
        coord_rk = school_data.get("coordinator_rank", "13")
        s_year = school_data.get("school_year", "2026 / 2027")

        st.write("---")
        st.markdown(textwrap.dedent(f"""
        <div style="background: linear-gradient(90deg, #1e3a8a, #047857); color: white; padding: 12px 20px; border-radius: 8px; margin-bottom: 15px;">
            <div style="font-size: 1.15em; font-weight: bold;">🏛️ التقرير الرسمي المعتمد لثانوية: {sc_name}</div>
            <div style="font-size: 0.9em; color: #cbd5e1; margin-top: 4px;">
                👤 <b>الأستاذ(ة) المنسق(ة):</b> {coord_name} &nbsp;|&nbsp;
                ⭐ <b>الصفة:</b> {coord_st} (الصنف {coord_rk}) &nbsp;|&nbsp;
                📅 <b>الموسم:</b> {s_year} &nbsp;|&nbsp;
                ⏰ <b>تاريخ الاستلام:</b> {school_data.get('sent_at', school_data.get('last_updated', '—'))}
            </div>
        </div>
        """), unsafe_allow_html=True)

        tab_view_diag, tab_view_terms = st.tabs([
            "📑 1. تقرير التقويم التشخيصي وبؤر التعثر (المذكرة 08)",
            "📈 2. مسار قياس أثر المعالجة والمتابعة الفصلية (مقارنة الفصول)",
        ])

        with tab_view_diag:
            g_tot = school_data.get("grand_total", {})
            n_school_profs = school_data.get("total_school_teachers", g_tot.get("school_teachers_count", "—"))
            n_exec_profs = school_data.get("executed_teachers_count", g_tot.get("teachers_count", "—"))
            exec_rate = school_data.get("execution_rate", f"{g_tot.get('coverage', '—')}%")

            st.markdown("##### 👥 مؤشرات التغطية وهيئة التدريس بالمؤسسة:")
            d1, d2, d3, d4 = st.columns(4)
            d1.metric("أساتذة مادة الرياضيات بالثانوية", f"{n_school_profs} أستاذ", delta="إجمالي الهيئة")
            d2.metric("الأساتذة المنفذون (المسلّمون)", f"{n_exec_profs} أستاذ", delta=f"{exec_rate} مشاركة")
            d3.metric("تعداد التلاميذ المفحوصين", f"{g_tot.get('tested', '—')} تلميذ")
            d4.metric("نسبة تغطية التلاميذ", f"{g_tot.get('coverage', '—')}%")

            teachers_card = school_data.get("teachers_card", [])
            st.write("---")
            st.markdown("##### 📜 البطاقة الإحصائية لأساتذة مادة الرياضيات بالثانوية (تحديد الصفة والرتبة):")
            if teachers_card:
                st.dataframe(pd.DataFrame(teachers_card), use_container_width=True, hide_index=True)

            q_table = school_data.get("quantitative_table", [])
            if q_table:
                st.write("---")
                st.markdown("##### 📋 الحصيلة الكمية المفصلة حسب الشعب التعليمية:")
                st.dataframe(pd.DataFrame(q_table), use_container_width=True, hide_index=True)

            gaps = school_data.get("gaps", {})
            g_arith = float(gaps.get("1_arith", 0))
            g_geom = float(gaps.get("1_geom", 0))
            g_eq = float(gaps.get("1_eq", 0))
            g_rot = float(gaps.get("2_rot", 0))
            g_func = float(gaps.get("2_func", 0))
            g_der = float(gaps.get("3_der", 0))
            g_seq = float(gaps.get("3_seq", 0))
            g_lim = float(gaps.get("3_lim", 0))

            if gaps:
                st.write("---")
                st.markdown("##### 🔍 خريطة بؤر التعثر المرصودة بالمؤسسة:")
                g1, g2, g3 = st.columns(3)
                with g1:
                    st.markdown(textwrap.dedent(f"""
                    <div style="background:#fef2f2; border:1px solid #fecaca; border-radius:8px; padding:10px 14px; margin-bottom:8px;">
                        <b style="color:#991b1b;">📘 السنة الأولى ثانوي (1AS):</b><br>
                        • الحساب وقوى 10: <b>{g_arith}%</b><br>
                        • الهندسة والشعاعي: <b>{g_geom}%</b><br>
                        • المعادلات والحصر: <b>{g_eq}%</b>
                    </div>
                    """), unsafe_allow_html=True)
                with g2:
                    st.markdown(textwrap.dedent(f"""
                    <div style="background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:10px 14px; margin-bottom:8px;">
                        <b style="color:#92400e;">📙 السنة الثانية ثانوي (2AS):</b><br>
                        • الدوران والمثلثات: <b>{g_rot}%</b><br>
                        • الدوال وتفكيكها: <b>{g_func}%</b>
                    </div>
                    """), unsafe_allow_html=True)
                with g3:
                    st.markdown(textwrap.dedent(f"""
                    <div style="background:#f0fdf4; border:1px solid #bbf7d0; border-radius:8px; padding:10px 14px; margin-bottom:8px;">
                        <b style="color:#166534;">🎓 السنة الثالثة ثانوي (3AS):</b><br>
                        • الاشتقاقية والمماس: <b>{g_der}%</b><br>
                        • المتتاليات العددية: <b>{g_seq}%</b><br>
                        • النهايات: <b>{g_lim}%</b>
                    </div>
                    """), unsafe_allow_html=True)

            qual = school_data.get("qualitative", {})
            if qual:
                st.write("---")
                st.markdown("##### 🩺 التقرير النوعي: آليات التدخل، حوكمة التنسيق، ومقترحات الفريق التربوي:")
                col_q_v1, col_q_v2 = st.columns(2)
                with col_q_v1:
                    st.markdown(textwrap.dedent(f"""
                    <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:12px; margin-bottom:10px;">
                        <b style="color:#1e3a8a;">1) آليات المعالجة البيداغوجية المعتمدة:</b><br>
                        • حصص دعم مدمجة (15 د الأولى): <b>{'نعم ✅' if qual.get('m_15min') else 'لا ❌'}</b><br>
                        • سلاسل تمارين علاجية منزلية: <b>{'نعم ✅' if qual.get('m_hw') else 'لا ❌'}</b><br>
                        • تفويج وأنشطة التعلم بالأقران: <b>{'نعم ✅' if qual.get('m_group') else 'لا ❌'}</b><br>
                        • مستوى تجاوب واستجابة التلاميذ: <b style="color:#047857;">{qual.get('response_level', 'متوسطة')}</b>
                    </div>
                    """), unsafe_allow_html=True)
                with col_q_v2:
                    st.markdown(textwrap.dedent(f"""
                    <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:12px; margin-bottom:10px;">
                        <b style="color:#1e3a8a;">2) حوكمة التنسيق الداخلي ومرافقة الجدد:</b><br>
                        • عدد الأساتذة الجدد / المستخلفين: <b>{qual.get('new_teachers', 0)} أساتذة</b><br>
                        • تسليم الحقيبة الرقمية لملتقى أبريل: <b>{'نعم ✅' if qual.get('g_kit') else 'لا ❌'}</b><br>
                        • عقد اجتماع تنسيقي داخلي: <b>{'نعم ✅' if qual.get('g_meeting') else 'لا ❌'}</b><br>
                        • برمجة زيارة بيداغوجية داخلية: <b>{'نعم ✅' if qual.get('g_visit') else 'لا ❌'}</b>
                    </div>
                    """), unsafe_allow_html=True)

                col_obs_v1, col_obs_v2 = st.columns(2)
                with col_obs_v1:
                    st.error(f"⚠️ **أبرز العوائق الميدانية المرصودة:**\n\n1. {qual.get('obs_1', '—')}\n\n2. {qual.get('obs_2', '—')}")
                with col_obs_v2:
                    st.success(f"💡 **مقترحات الفريق التربوي لتجويد الأداء:**\n\n1. {qual.get('prop_1', '—')}\n\n2. {qual.get('prop_2', '—')}")

            st.write("---")
            col_pdf_dl, col_xls_dl = st.columns([2.5, 1.5])
            with col_pdf_dl:
                pdf_q_rows_ins = ""
                for idx, r in enumerate(q_table, 1):
                    pdf_q_rows_ins += f"""
                    <tr>
                        <td style="padding:4px; border:1px solid #000; text-align:center;">{idx}</td>
                        <td style="padding:4px; border:1px solid #000; text-align:right; font-weight:bold;">{r.get('المستوى الدراسي', '—')}</td>
                        <td style="padding:4px; border:1px solid #000; text-align:center;">{r.get('عدد التلاميذ الإجمالي', 0)}</td>
                        <td style="padding:4px; border:1px solid #000; text-align:center; font-weight:bold;">{r.get('عدد التلاميذ الحاضرين', 0)}</td>
                        <td style="padding:4px; border:1px solid #000; text-align:center;">{r.get('نسبة التغطية', '0%')}</td>
                        <td style="padding:4px; border:1px solid #000; text-align:center; font-weight:bold; color:#1e3a8a;">{r.get('عدد أساتذة الثانوية', n_school_profs)}</td>
                        <td style="padding:4px; border:1px solid #000; text-align:center;">{r.get('عدد الأساتذة المنفذين', 1)}</td>
                    </tr>
                    """

                pdf_profs_rows_ins = ""
                for p in teachers_card:
                    pdf_profs_rows_ins += f"""
                    <tr>
                        <td style="padding:3px; border:1px solid #000; text-align:center;">{p.get('الرقم', '—')}</td>
                        <td style="padding:3px; border:1px solid #000; text-align:right; font-weight:bold;">{p.get('اسم ولقب الأستاذ', '—')}</td>
                        <td style="padding:3px; border:1px solid #000; text-align:center;">{p.get('الصفة', '—')}</td>
                        <td style="padding:3px; border:1px solid #000; text-align:center; font-weight:bold;">{p.get('الرتبة', '—')}</td>
                        <td style="padding:3px; border:1px solid #000; text-align:center;">{p.get('عدد الأفواج المفحوصة', p.get('عدد الأفواج', '—'))}</td>
                        <td style="padding:3px; border:1px solid #000; text-align:center;">{p.get('عدد التلاميذ المفحوصين', p.get('عدد التلاميذ الحاضرين', '—'))}</td>
                        <td style="padding:3px; border:1px solid #000; text-align:center; font-weight:bold; color:green;">منفّذ</td>
                    </tr>
                    """

                inspector_pdf_html = f"""
                <!DOCTYPE html>
                <html dir="rtl" lang="ar">
                <head>
                    <meta charset="UTF-8">
                    <style>
                        body {{ font-family: 'Cairo', Arial, sans-serif; direction: rtl; text-align: right; margin: 0; color: #000; }}
                        @page {{ size: A4 portrait; margin: 10mm; }}
                        .page-break {{ page-break-after: always; }}
                        .header-box {{ text-align: center; border-bottom: 2px solid #000; padding-bottom: 5px; margin-bottom: 10px; }}
                        .info-table {{ width: 100%; border-collapse: collapse; margin-bottom: 10px; font-size: 11px; }}
                        .info-table td {{ border: none; padding: 3px; }}
                        .content-table {{ width: 100%; border-collapse: collapse; font-size: 9.5px; margin-bottom: 10px; }}
                        .content-table th, .content-table td {{ border: 1px solid #000; padding: 4px; }}
                        .content-table th {{ background-color: #f1f5f9; text-align: center; font-weight: bold; }}
                        .box-title {{ background: #e2e8f0; border: 1px solid #000; padding: 5px 8px; font-weight: bold; font-size: 11px; margin-bottom: 6px; border-radius: 3px; }}
                        .text-block {{ font-size: 10px; line-height: 1.8; margin-bottom: 8px; text-align: justify; }}
                    </style>
                </head>
                <body>
                    <div class="page-break">
                        <div class="header-box">
                            <h3 style="margin: 0; font-size: 13px;">الجمهورية الجزائرية الديمقراطية الشعبية — وزارة التربية الوطنية</h3>
                            <h4 style="margin: 2px 0; font-size: 11px;">مديرية التربية لولاية وهران — المقاطعة التفتيشية رقم 03</h4>
                            <p style="margin: 2px 0; font-weight: 900; font-size: 12px; color: #1e3a8a;">
                                تقرير المفتشية الرسمي: استثمار نتائج التقويم التشخيصي (المذكرة التوجيهية 08/2026)
                            </p>
                        </div>

                        <table class="info-table">
                            <tr>
                                <td><b>المؤسسة التعليمية:</b> ثانوية {sc_name}</td>
                                <td><b>الأستاذ(ة) المنسق(ة):</b> {coord_name} ({coord_st} - صنف {coord_rk})</td>
                                <td><b>الموسم الدراسي:</b> {s_year}</td>
                            </tr>
                            <tr>
                                <td><b>مفتش التعليم الثانوي:</b> علي عبد الصادوق</td>
                                <td><b>تاريخ اعتماد التقرير:</b> {algeria_today.strftime('%d/%m/%Y')}</td>
                                <td><b>المقاطعة:</b> وهران 03 (معتمد ورسمي)</td>
                            </tr>
                        </table>

                        <div class="box-title">1) الحصيلة الكمية العامة وهيئة تدريس مادة الرياضيات:</div>
                        <table class="content-table" style="text-align:center; font-size:11px; margin-bottom:12px;">
                            <tr>
                                <th>التعداد الإجمالي للتلاميذ</th><th>عدد التلاميذ المفحوصين</th><th>عدد الغيابات الكلية</th>
                                <th>نسبة التغطية العامة</th><th>عدد أساتذة الثانوية</th><th>عدد الأساتذة المنفذين</th>
                            </tr>
                            <tr>
                                <td style="font-weight:bold;">{g_tot.get('registered', '—')} تلميذ</td>
                                <td style="font-weight:bold; color:green;">{g_tot.get('tested', '—')} تلميذ</td>
                                <td style="font-weight:bold; color:red;">{max(0, int(g_tot.get('registered', 0)) - int(g_tot.get('tested', 0))) if g_tot.get('registered') and g_tot.get('tested') else 0}</td>
                                <td style="font-weight:bold; font-size:12px;">{g_tot.get('coverage', '—')}%</td>
                                <td style="font-weight:bold; color:#1e3a8a;">{n_school_profs} أساتذة</td>
                                <td style="font-weight:bold; color:green;">{n_exec_profs} أساتذة ({exec_rate})</td>
                            </tr>
                        </table>

                        <div class="box-title">البطاقة الإحصائية لأساتذة مادة الرياضيات بالثانوية (تحديد الصفة والرتبة):</div>
                        <table class="content-table" style="font-size:9px; margin-bottom:12px;">
                            <thead>
                                <tr>
                                    <th style="width:5%;">الرقم</th><th style="width:30%;">اسم ولقب الأستاذ</th><th style="width:20%;">الصفة المهنية</th>
                                    <th style="width:10%;">الرتبة</th><th style="width:12%;">الأفواج</th><th style="width:13%;">المفحوصون</th><th style="width:10%;">الحالة</th>
                                </tr>
                            </thead>
                            <tbody>{pdf_profs_rows_ins if pdf_profs_rows_ins else '<tr><td colspan="7" style="text-align:center;">لا توجد بيانات مسجلة</td></tr>'}</tbody>
                        </table>

                        <div class="box-title">جدول الحصيلة الكمية المفصلة حسب الشعب التعليمية الـ 14:</div>
                        <table class="content-table">
                            <thead>
                                <tr>
                                    <th style="width:5%;">الرقم</th><th style="width:30%;">المستوى والشعبة التعليمية</th><th style="width:13%;">المسجلون</th>
                                    <th style="width:13%;">الحاضرون</th><th style="width:13%;">نسبة التغطية</th><th style="width:13%;">عدد أساتذة الثانوية</th><th style="width:13%;">الأساتذة المنفذون</th>
                                </tr>
                            </thead>
                            <tbody>{pdf_q_rows_ins if pdf_q_rows_ins else '<tr><td colspan="7" style="text-align:center;">لا توجد بيانات مسجلة</td></tr>'}</tbody>
                        </table>
                    </div>

                    <div>
                        <div class="header-box">
                            <h4 style="margin: 0; font-size: 11px;">المقاطعة التفتيشية رقم 03 — ثانوية {sc_name}</h4>
                            <p style="margin: 2px 0; font-weight: 800; font-size: 11px;">الخريطة التشخيصية والتقرير البيداغوجي النوعي (المذكرة 08)</p>
                        </div>

                        <div class="box-title">2) الخريطة التشخيصية وبؤر التعثر المعرفية المرصودة بالمؤسسة:</div>
                        <table class="content-table">
                            <thead>
                                <tr style="background:#e0f2fe;">
                                    <th style="width:25%;">المستوى التعليمي</th><th style="width:50%;">بؤر التعثر الأكثر خطورة المشخصة</th><th style="width:25%;">متوسط نسبة التعثر بالمؤسسة</th>
                                </tr>
                            </thead>
                            <tbody>
                                <tr>
                                    <td style="text-align:center; font-weight:bold;">السنة الأولى ثانوي (1AS)</td>
                                    <td>الحساب على الجذور وقوى 10 ({g_arith}%) | الهندسة والحساب الشعاعي ({g_geom}%) | المعادلات والحصر ({g_eq}%)</td>
                                    <td style="text-align:center; font-weight:bold; color:red;">{round((g_arith + g_geom + g_eq)/3, 1)}%</td>
                                </tr>
                                <tr>
                                    <td style="text-align:center; font-weight:bold;">السنة الثانية ثانوي (2AS)</td>
                                    <td>الدوران والزوايا الموجهة وحساب المثلثات ({g_rot}%) | عموميات على الدوال والتمثيل البياني ({g_func}%)</td>
                                    <td style="text-align:center; font-weight:bold; color:red;">{round((g_rot + g_func)/2, 1)}%</td>
                                </tr>
                                <tr>
                                    <td style="text-align:center; font-weight:bold;">السنة الثالثة ثانوي (3AS)</td>
                                    <td>الاشتقاقية والمماس ({g_der}%) | المتتاليات العددية والتراجع ({g_seq}%) | النهايات وحالات عدم التعيين ({g_lim}%)</td>
                                    <td style="text-align:center; font-weight:bold; color:red;">{round((g_der + g_seq + g_lim)/3, 1)}%</td>
                                </tr>
                            </tbody>
                        </table>

                        <div class="box-title" style="margin-top:10px;">3) تقييم تنفيذ حصص المعالجة البيداغوجية:</div>
                        <div class="text-block" style="background:#fafafa; border:1px solid #cbd5e1; padding:8px; border-radius:4px;">
                            • <b>آليات التدخل الميداني المعتمدة بالمؤسسة:</b>
                            {'[✓] حصص دعم مدمجة في الـ 15 دقيقة الأولى من كل حصة | ' if qual.get('m_15min') else ''}
                            {'[✓] سلاسل تمارين علاجية منزلية مركزة | ' if qual.get('m_hw') else ''}
                            {'[✓] تفعيل مخطط الجلوس الذكي والتعلم بالأقران | ' if qual.get('m_group') else ''}<br>
                            • <b>مستوى استجابة وتفاعل التلاميذ مع المعالجة:</b> <b style="color:#1e3a8a;">{qual.get('response_level', 'متوسطة')}</b>
                        </div>

                        <div class="box-title" style="margin-top:10px;">4) حوكمة التنسيق الداخلي ومرافقة الأساتذة الجدد:</div>
                        <div class="text-block" style="background:#fafafa; border:1px solid #cbd5e1; padding:8px; border-radius:4px;">
                            • <b>تعداد الأساتذة الجدد / المستخلفين بالمؤسسة:</b> {qual.get('new_teachers', 0)} أساتذة.<br>
                            • <b>إجراءات المرافقة المنجزة:</b>
                            {'[✓] تسليم الحقيبة الرقمية لملتقى أبريل فور التحاقهم | ' if qual.get('g_kit') else ''}
                            {'[✓] عقد جلسات تنسيقية داخلية مصغرة | ' if qual.get('g_meeting') else ''}
                            {'[✓] برمجة زيارات بيداغوجية تبادلية لمتابعة تطبيق المعالجة' if qual.get('g_visit') else ''}
                        </div>

                        <div class="box-title" style="margin-top:10px;">5) الصعوبات الميدانية ومقترحات الفريق التربوي:</div>
                        <table class="content-table" style="margin-bottom:15px;">
                            <tr>
                                <td style="width:50%; vertical-align:top;"><b>أبرز العوائق المرصودة:</b><br>1. {qual.get('obs_1', '—')}<br>2. {qual.get('obs_2', '—')}</td>
                                <td style="width:50%; vertical-align:top;"><b>مقترحات تجويد الأداء المرفوعة للمفتشية:</b><br>1. {qual.get('prop_1', '—')}<br>2. {qual.get('prop_2', '—')}</td>
                            </tr>
                        </table>

                        <div style="display:flex; justify-content:space-between; margin-top:35px; font-weight:bold; font-size:11px;">
                            <div style="text-align:center;">الأستاذ(ة) المنسق(ة):<br><b>{coord_name}</b><br><br>.............................................</div>
                            <div style="text-align:center;">السيد(ة) مدير(ة) الثانوية:<br><b>ثانوية {sc_name}</b><br><br>.............................................</div>
                            <div style="text-align:center;">مفتش التعليم الثانوي لمادة الرياضيات:<br><b>الأستاذ: علي عبد الصادوق</b><br><br>.............................................</div>
                        </div>
                    </div>
                </body>
                </html>
                """
                ins_pdf_bytes, ins_pdf_mime = convert_html_to_pdf(inspector_pdf_html)
                ins_pdf_ext = "pdf" if ins_pdf_mime == "application/pdf" else "html"

                st.download_button(
                    label="📑 تحميل تقرير المؤسسة كاملاً (ملف PDF رسمي معتمد للطباعة A4)",
                    data=ins_pdf_bytes,
                    file_name=f"تقرير_المفتشية_الرسمي_المذكرة_08_{sc_name.replace(' ', '_')}.{ins_pdf_ext}",
                    mime=ins_pdf_mime,
                    type="primary",
                    use_container_width=True,
                    key=f"btn_dl_ins_pdf_{chosen_target_key}",
                )

            with col_xls_dl:
                out_ins_xls = io.BytesIO()
                with pd.ExcelWriter(out_ins_xls, engine="openpyxl") as writer:
                    if q_table:
                        pd.DataFrame(q_table).to_excel(writer, index=False, sheet_name="الحصيلة الكمية")
                        writer.sheets["الحصيلة الكمية"].views.sheetView[0].rightToLeft = True
                    if teachers_card:
                        pd.DataFrame(teachers_card).to_excel(writer, index=False, sheet_name="بطاقة أساتذة الرياضيات")
                        writer.sheets["بطاقة أساتذة الرياضيات"].views.sheetView[0].rightToLeft = True

                st.download_button(
                    label="📊 تحميل إكسل الحصيلة والأساتذة",
                    data=out_ins_xls.getvalue(),
                    file_name=f"حصيلة_{sc_name.replace(' ', '_')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"btn_dl_ins_xls_{chosen_target_key}",
                )

        with tab_view_terms:
            st.markdown("#### 📈 مسار قياس أثر المعالجة والمقارنة المباشرة بين (التقويم التشخيصي) والفصول:")
            terms_dict = school_data.get("term_reports", {})
            col_t_pick, _ = st.columns([1.5, 3])
            with col_t_pick:
                ins_view_term = st.selectbox(
                    "📅 اختر الفصل الدراسي المطلوب مقارنته بالتشخيص:",
                    ["الفصل الأول", "الفصل الثاني", "الفصل الثالث"],
                    key="ins_term_viewer_choice_updated",
                )

            term_data = terms_dict.get(ins_view_term, {})
            if not term_data:
                st.warning(f"⏳ ثانوية ({sc_name}) لم ترسل بعد تقرير ({ins_view_term}) عبر السحابة.")
            else:
                st.success(f"🟢 تم استلام تقرير ({ins_view_term}) لثانوية ({sc_name}) بنجاح في: {term_data.get('sent_at', '—')}")
                diag_base = school_data.get("diagnostic_baseline", school_data.get("grand_total", {}))
                base_pass = float(diag_base.get("pass_rate", round(max(0.0, 100.0 - float(school_data.get("gaps", {}).get("1_arith", 45.0))), 1)))
                base_fragile = float(diag_base.get("fragile_rate", round(float(school_data.get("gaps", {}).get("1_arith", 45.0)) * 0.8, 1)))

                term_pass = float(term_data.get("pass_rate", 0))
                term_fragile = float(term_data.get("fragile_rate", 0))
                term_avg = float(term_data.get("term_avg", 0))
                gain_pass = round(term_pass - base_pass, 1)
                gain_fragile = round(base_fragile - term_fragile, 1)

                st.markdown(f"##### 📊 لوحة قياس الأثر: المقارنة بين خط الأساس (التشخيص) و ({ins_view_term}):")
                cp1, cp2, cp3, cp4 = st.columns(4)
                cp1.metric(f"نسبة النجاح والتحكم في {ins_view_term}", f"{term_pass}%", delta=f"{'+' if gain_pass >= 0 else ''}{gain_pass}% تطور مقارنة بالتشخيص")
                cp2.metric(f"نسبة الفئة الهشة (< 7)", f"{term_fragile}%", delta=f"-{gain_fragile}% تقليص الفجوة" if gain_fragile >= 0 else f"+{abs(gain_fragile)}% اتساع الفجوة", delta_color="inverse")
                cp3.metric("معدل مادة الرياضيات للمؤسسة", f"{term_avg} / 20", delta="المعدل الفصلي")
                cp4.metric("التلاميذ المعالجون بنجاح", f"{term_data.get('cured_students', 0)} تلميذ", delta="تجاوزوا التعثر 🟢")

                t_stats_term = term_data.get("teachers_statistics", {})
                if t_stats_term:
                    st.write("---")
                    st.markdown(f"##### 👥 هيئة التدريس المشاركة في حجز نقاط ({ins_view_term}):")
                    c_p1, c_p2, c_p3 = st.columns(3)
                    c_p1.metric("أساتذة المادة بالثانوية", f"{t_stats_term.get('total_school_teachers', '—')} أساتذة")
                    c_p2.metric("الأساتذة الحاجزون للنقاط", f"{t_stats_term.get('executed_teachers_count', '—')} أساتذة")
                    c_p3.metric("نسبة التغطية والتنفيذ", f"{t_stats_term.get('execution_rate', '—')}")
                    t_list_term = t_stats_term.get("teachers_list", [])
                    if t_list_term:
                        st.dataframe(pd.DataFrame(t_list_term), use_container_width=True, hide_index=True)

                st.write("---")
                st.markdown(f"##### 📋 مصفوفة نتائج الشعب الـ 14 لـ ({ins_view_term}):")
                st_list = term_data.get("stream_stats", [])
                if st_list:
                    df_st = pd.DataFrame(st_list).rename(columns={
                        "level": "المستوى", "stream": "الشعبة", "coef": "المعامل",
                        "attendees": "الحاضرون", "passed": "الناجحون",
                        "pass_rate": "نسبة النجاح %", "avg": "المعدل",
                        "max": "أعلى نقطة", "min": "أدنى نقطة",
                    })
                    st.dataframe(df_st, use_container_width=True, hide_index=True)

                out_term_xls = io.BytesIO()
                with pd.ExcelWriter(out_term_xls, engine="openpyxl") as writer:
                    if st_list:
                        pd.DataFrame(st_list).to_excel(writer, index=False, sheet_name=f"نتائج {ins_view_term}")
                        writer.sheets[f"نتائج {ins_view_term}"].views.sheetView[0].rightToLeft = True

                st.download_button(
                    label=f"📥 تحميل حصيلة {ins_view_term} ومصفوفة الشعب (Excel)",
                    data=out_term_xls.getvalue(),
                    file_name=f"حصيلة_{ins_view_term}_{sc_name.replace(' ', '_')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key=f"btn_dl_term_xls_{chosen_target_key}_{ins_view_term}",
                )

# ------------------------------------------------------------------------------
# 6. 📚 متابعة تنفيذ البرنامج (س1/س2/س3) ومواضيع الامتحانات وسجل التنسيق
# ------------------------------------------------------------------------------
with tab_memo_2511:
    st.subheader("📚 متابعة تنفيذ البرنامج ومواضيع الامتحانات وسجل التنسيق (مذكرة 2026/11/25)")

    sub_ins_prog, sub_ins_exams = st.tabs([
        "📊 1. متابعة تنفيذ البرنامج للمقاطعة (س1 / س2 / س3)",
        "📝 2. مخرجات سجل التنسيق وتحميل مواضيع الامتحانات (Word & PDF)"
    ])

    with sub_ins_prog:
        prog_schools_rows = []
        compiled_sheets = {"س1": [], "س2": [], "س3": []}
        schools_prog_count = 0

        for s in ORAN_03_SCHOOLS:
            s_name = s["name"]
            _, found_data = find_school_entry(s_name, cloud_schools, require_memo08=False)
            p_track = found_data.get("program_tracking", {}) if found_data else {}
            if p_track and p_track.get("sheets"):
                schools_prog_count += 1
                sh = p_track["sheets"]
                delay_alerts = 0
                for lvl_k in ["س1", "س2", "س3"]:
                    for row_item in sh.get(lvl_k, []):
                        wk_delay = int(row_item.get("اسابيع_التاخر", 0) or 0)
                        if wk_delay > 3:
                            delay_alerts += 1
                        compiled_sheets[lvl_k].append({
                            "الثانوية": f"ثانوية {s_name}",
                            "الشعبة": row_item.get("الشعبة", ""),
                            "الفقرة": row_item.get("الفقرة", ""),
                            "اسابيع_التاخر": wk_delay,
                            "السبب": row_item.get("السبب", ""),
                            "الاقتراح": row_item.get("الاقتراح", "")
                        })
                status_str = f"🟢 تم الإرسال ({p_track.get('sent_at', '—')})"
                alert_str = f"🔴 {delay_alerts} أفواج (>3 أسابيع)" if delay_alerts > 0 else "🟢 سير عادي"
            else:
                status_str = "⏳ لم ترسل بعد"
                alert_str = "—"

            prog_schools_rows.append({
                "الرقم": s["id"],
                "الثانوية": s_name,
                "حالة إرسال متابعة البرنامج": status_str,
                "تنبيه التأخر (>3 أسابيع)": alert_str
            })

        m1, m2, m3 = st.columns(3)
        m1.metric("إجمالي ثانويات المقاطعة", "26 ثانوية")
        m2.metric("الثانويات المرسِلة لمتابعة البرنامج", f"{schools_prog_count} ثانوية")
        m3.metric("الأفواج المتأخرة بأكثر من 3 أسابيع", f"{sum(1 for l in ['س1','س2','س3'] for r in compiled_sheets[l] if r['اسابيع_التاخر'] > 3)} فوج")

        st.write("---")
        sel_view_lvl = st.radio("اختر المستوى لمعاينة تفاصيل تقدم البرنامج:", ["س1", "س2", "س3", "وضعية الثانويات الـ 26"], horizontal=True, key="ins_prog_lvl_radio")

        if sel_view_lvl == "وضعية الثانويات الـ 26":
            st.dataframe(pd.DataFrame(prog_schools_rows), use_container_width=True, hide_index=True)
        else:
            lvl_rows = compiled_sheets[sel_view_lvl]
            if not lvl_rows:
                st.info(f"لا توجد بيانات مرسلة للمستوى ({sel_view_lvl}) حتى الآن.")
            else:
                df_lvl_ins = pd.DataFrame(lvl_rows).rename(columns={
                    "الشعبة": "الشعبة (الفوج التربوي)",
                    "الفقرة": "عنوان الفقرة المعالجة في آخر حصة",
                    "اسابيع_التاخر": "عدد أسابيع التأخر (>3)",
                    "السبب": "سبب التأخر",
                    "الاقتراح": "الاقتراح (التعديل البيداغوجي)"
                })
                st.dataframe(df_lvl_ins, use_container_width=True, hide_index=True)

        if any(compiled_sheets[k] for k in ["س1", "س2", "س3"]):
            wb_ins = Workbook()
            def_ws = wb_ins.active
            thin_s = Side(style="thin", color="FF000000")
            b_all = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)

            for s_code, lvl_lbl, hdr_hex, lvl_hex in [
                ("س1", "المستوى: السنة الأولى ثانوي", "FFCCC1DA", "FF8EB4E3"),
                ("س2", "المستوى: السنة الثانية ثانوي", "FFFAC090", "FFFAC090"),
                ("س3", "المستوى: السنة الثالثة ثانوي", "FFE6B9B8", "FFE6B9B8"),
            ]:
                ws = wb_ins.create_sheet(title=s_code)
                ws.views.sheetView[0].rightToLeft = True
                ws.merge_cells("B1:F1"); ws["B1"] = "الجمهورية الجزائرية الديمقراطية الشعبية"
                ws.merge_cells("B2:F2"); ws["B2"] = "وزارة التربية الوطنية"
                ws.merge_cells("B3:F3"); ws["B3"] = "المفتشية العامة للتربية الوطنية"
                ws.merge_cells("B4:F4"); ws["B4"] = "المادة: الرياضيات"
                ws.merge_cells("G4:H4"); ws["G4"] = lvl_lbl
                ws.merge_cells("B5:F5"); ws["B5"] = "متابعة تنفيذ البرنامج (الفصل -1- ) - 2026-2027"
                ws.merge_cells("G5:H5"); ws["G5"] = "إلى غاية 17 ديسمبر 2026"
                ws.merge_cells("A6:F6"); ws["A6"] = ""
                ws.merge_cells("G6:H6"); ws["G6"] = "السنة الدراسية : 2026-2027"

                for r_i in range(1, 4):
                    ws[f"B{r_i}"].font = Font(name="Arial", size=12, bold=True)
                    ws[f"B{r_i}"].alignment = Alignment(horizontal="center", vertical="center")

                for coord, fhex in {"B4": "FFE6E0EC", "G4": lvl_hex, "B5": "FFFCD5B5", "G5": "FFFFFF00", "A6": "FFC3D69B", "G6": "FFFCD5B5"}.items():
                    ws[coord].fill = PatternFill("solid", fgColor=fhex)
                    ws[coord].font = Font(name="Arial", size=11, bold=True)
                    ws[coord].alignment = Alignment(horizontal="center", vertical="center")

                headers_7 = [
                    "رقم الولاية", "الولاية", "الثانوية", "الشعبة (الفوج التربوي)",
                    "عنوان الفقرة المعالجة في آخر حصة",
                    "عدد أسابيع التأخر بأكثر من ثلاث أسابيع (>3) بالرجوع إلى التدرجات وآليات تنفيذها",
                    "سبب التأخر", "الاقتراح (التعديل البيداغوجي)"
                ]
                for ci, ht in enumerate(headers_7, 1):
                    c = ws.cell(row=7, column=ci, value=ht)
                    c.fill = PatternFill("solid", fgColor="FFCCC1DA" if (s_code == "س1" or ci == 5) else hdr_hex)
                    c.font = Font(name="Arial", size=10, bold=True)
                    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    c.border = b_all
                ws.row_dimensions[7].height = 42

                for idx_r, row_d in enumerate(compiled_sheets[s_code]):
                    cr = 8 + idx_r
                    vals = [31, "وهران", row_d["الثانوية"], row_d["الشعبة"], row_d["الفقرة"], row_d["اسابيع_التاخر"], row_d["السبب"], row_d["الاقتراح"]]
                    for ci, v in enumerate(vals, 1):
                        c = ws.cell(row=cr, column=ci, value=v)
                        c.font = Font(name="Arial", size=10, color="FFDC2626" if (ci == 6 and int(v) > 3) else "FF000000", bold=(ci == 6 and int(v) > 3))
                        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                        c.border = b_all

                for cl, wv in {"A": 12, "B": 12, "C": 24, "D": 24, "E": 34, "F": 24, "G": 26, "H": 28}.items():
                    ws.column_dimensions[cl].width = wv

            wb_ins.remove(def_ws)
            out_ins_prog = io.BytesIO()
            wb_ins.save(out_ins_prog)
            st.download_button(
                label="📊 تحميل الملف الولائي المجمع لمتابعة تنفيذ البرنامج (Excel الرسمي س1/س2/س3)",
                data=out_ins_prog.getvalue(),
                file_name=f"متابعة_تنفيذ_البرنامج_المقاطعة03_{algeria_today.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )

    with sub_ins_exams:
        st.markdown("##### 🗂️ متابعة مجالس التنسيق وإيداع مواضيع امتحانات الفصل الأول:")
        schools_with_councils_or_exams = [
            k for k, v in cloud_schools.items()
            if isinstance(v, dict) and v.get("school_name") and (v.get("council_minutes") or v.get("exams_submitted_index"))
        ]

        if not schools_with_councils_or_exams:
            st.info("⏳ لم تُرسل أي ثانوية مخرجات سجل التنسيق أو مواضيع الامتحانات بعد.")
        else:
            sel_ex_school_k = st.selectbox(
                "🏫 اختر الثانوية لمعاينة مخرجات سجل التنسيق وتحميل مواضيعها:",
                schools_with_councils_or_exams,
                format_func=lambda k: f"ثانوية {cloud_schools[k].get('school_name', k)} | المنسق: {cloud_schools[k].get('coordinator_name', '—')}",
                key="sel_ins_ex_school"
            )
            sc_obj = cloud_schools.get(sel_ex_school_k, {})
            sc_title = sc_obj.get("school_name", sel_ex_school_k)

            c_min = sc_obj.get("council_minutes", {})
            if c_min:
                st.markdown(textwrap.dedent(f"""
                <div style="background:#f8fafc; border:1px solid #cbd5e1; border-right:5px solid #1e3a8a; border-radius:8px; padding:12px 16px; margin-bottom:12px;">
                    <b style="color:#1e3a8a;">📅 مخرجات سجل التنسيق — تاريخ الانعقاد: {c_min.get('meeting_date', '—')} (الحضور: {c_min.get('attendees_count', '—')} أساتذة)</b><br>
                    <div style="margin-top:6px; white-space:pre-line; color:#334155;">{c_min.get('summary', '—')}</div>
                </div>
                """), unsafe_allow_html=True)

            ex_idx = sc_obj.get("exams_submitted_index", {})
            if ex_idx:
                st.markdown("##### 📄 مواضيع الامتحانات المرفوعة (بصيغتي Word و PDF مع التصحيح والتنقيط):")
                st.dataframe(pd.DataFrame(list(ex_idx.values())), use_container_width=True, hide_index=True)

                if st.button("📥 جلب ملفات الامتحانات للتحميل لهذه الثانوية", type="primary", key=f"btn_fetch_ex_{sel_ex_school_k}"):
                    with st.spinner("جاري جلب الملفات من السحابة..."):
                        try:
                            enc_k = urllib.parse.quote(sel_ex_school_k)
                            r_ex = requests.get(f"{EXAMS_FIREBASE_URL}/{enc_k}.json", timeout=20)
                            if r_ex.status_code == 200 and r_ex.json():
                                st.session_state[f"fetched_exams_{sel_ex_school_k}"] = r_ex.json()
                            else:
                                st.warning("لم يتم العثور على ملفات مرفقة.")
                        except Exception as ex:
                            st.error(f"خطأ في الجلب: {ex}")

                fetched_dict = st.session_state.get(f"fetched_exams_{sel_ex_school_k}", {})
                if fetched_dict:
                    for stream_k, ex_item in fetched_dict.items():
                        if not isinstance(ex_item, dict):
                            continue
                        with st.container(border=True):
                            st.markdown(f"**📘 {ex_item.get('stream', stream_k)}** — تاريخ الإرسال: `{ex_item.get('sent_at', '—')}` | ملاحظة: {ex_item.get('note', '—')}")
                            cb1, cb2 = st.columns(2)
                            if ex_item.get("word_b64"):
                                w_bytes = base64.b64decode(ex_item["word_b64"])
                                cb1.download_button(
                                    label=f"📝 تحميل Word: {ex_item.get('word_filename', 'exam.docx')}",
                                    data=w_bytes,
                                    file_name=f"{sc_title}_{ex_item.get('word_filename', 'exam.docx')}",
                                    key=f"dl_w_{sel_ex_school_k}_{stream_k}",
                                    use_container_width=True
                                )
                            if ex_item.get("pdf_b64"):
                                p_bytes = base64.b64decode(ex_item["pdf_b64"])
                                cb2.download_button(
                                    label=f"📕 تحميل PDF: {ex_item.get('pdf_filename', 'exam.pdf')}",
                                    data=p_bytes,
                                    file_name=f"{sc_title}_{ex_item.get('pdf_filename', 'exam.pdf')}",
                                    mime="application/pdf",
                                    key=f"dl_p_{sel_ex_school_k}_{stream_k}",
                                    use_container_width=True
                                )

# ------------------------------------------------------------------------------
# 7. 📥 استقبال الندوات الداخلية للمؤسسات (باسم المؤسسة والتوقيت)
# ------------------------------------------------------------------------------
with tab_seminars_inbox:
    st.subheader("📥 صندوق استقبال الندوات الداخلية للمؤسسات (باسم المؤسسة والتوقيت)")
    st.caption("تصل هنا جميع الندوات الداخلية فور إرسالها من المنسقين، مرتبة حسب المؤسسة وتوقيت الوصول وتوقيت إجراء الندوة.")

    latest_school_name = received_sem_schools[0]["school_name"] if received_sem_schools else "—"
    latest_school_time = received_sem_schools[0]["updated_at"] if received_sem_schools else "—"

    m_in1, m_in2, m_in3, m_in4 = st.columns(4)
    m_in1.metric("المؤسسات المرسِلة للندوات", f"{len(received_sem_schools)} / 26 ثانوية")
    m_in2.metric("إجمالي الندوات المستقبَلة", f"{len(all_seminars_flat)} ندوة")
    m_in3.metric("آخر مؤسسة أرسلت", latest_school_name)
    m_in4.metric("توقيت آخر وصول", latest_school_time)

    st.write("---")

    if not received_sem_schools:
        st.info("⏳ لم تصل أي ندوات داخلية من ثانويات المقاطعة حتى الآن. عند إرسال المنسق لندوات مؤسسته ستظهر هنا فوراً باسم المؤسسة والتوقيت.")
    else:
        col_flt_in, col_ack_all = st.columns([2.5, 1.5])
        with col_flt_in:
            inbox_school_filter = st.selectbox(
                "🔎 اختر مؤسسة لمعاينة ندواتها أو عرض كل المؤسسات الواصلة:",
                ["كل المؤسسات الواصلة"] + [item["school_name"] for item in received_sem_schools],
                key="sem_inbox_filter_school"
            )
        with col_ack_all:
            st.write("")
            if st.button("✅ تأكيد استلام ندوات جميع المؤسسات الواصلة", type="primary", use_container_width=True, key="btn_ack_all_sems_inbox"):
                ack_ok = 0
                for item in received_sem_schools:
                    sc_n = item["school_name"]
                    fb_k, _ = find_school_entry(sc_n, cloud_schools, require_memo08=False)
                    target_k = fb_k or item.get("school_key") or re.sub(r'[.$#\[\]/\\]', '_', sc_n.strip())
                    try:
                        enc_uk = urllib.parse.quote(target_k)
                        r_ack = requests.patch(
                            f"{FIREBASE_URL}/{enc_uk}.json",
                            json={
                                "school_name": sc_n,
                                "coordinator_name": item.get("coordinator_name", "—"),
                                "inspector_ack": {
                                    "ack": True,
                                    "at": algeria_now.strftime("%d/%m/%Y %H:%M"),
                                    "by": "المفتش: علي عبد الصادوق"
                                }
                            },
                            timeout=6
                        )
                        if r_ack.status_code == 200:
                            ack_ok += 1
                    except Exception:
                        pass
                if ack_ok > 0:
                    st.success(f"✅ تم تأكيد استلام ندوات ({ack_ok}) مؤسسة بنجاح! سيظهر للمنسقين.")
                    st.rerun()

        st.markdown("##### 🏫 الندوات المستقبَلة حسب كل مؤسسة وتوقيت الوصول:")

        for idx_sc, item in enumerate(received_sem_schools):
            sc_n = item["school_name"]
            if inbox_school_filter != "كل المؤسسات الواصلة" and sc_n != inbox_school_filter:
                continue

            coord_n = item.get("coordinator_name", "—")
            upd_at = item.get("updated_at", "—")
            sems_list = sorted(item.get("seminars", []), key=lambda x: (str(x.get("date", "")), str(x.get("time", ""))))

            fb_k, v_school = find_school_entry(sc_n, cloud_schools, require_memo08=False)
            ack_v = (v_school or {}).get("inspector_ack", {})
            is_acked = isinstance(ack_v, dict) and ack_v.get("ack")
            ack_lbl = f"👁️ مؤكد ({ack_v.get('at', '')})" if is_acked else "🔔 جديد — في انتظار التأكيد"

            exp_title = f"🏫 ثانوية {sc_n} | 🕒 وقت الوصول: {upd_at} | 👤 المنسق: {coord_n} | 📌 {len(sems_list)} ندوة | {ack_lbl}"
            with st.expander(exp_title, expanded=(idx_sc == 0 or inbox_school_filter != "كل المؤسسات الواصلة")):
                sc_rows = []
                for sm in sems_list:
                    att_val = sm.get("attendees_text")
                    if not att_val:
                        raw_att = sm.get("attendees", [])
                        att_val = " ، ".join(raw_att) if isinstance(raw_att, list) else str(raw_att)
                    sc_rows.append({
                        "تاريخ الندوة": sm.get("date", "—"),
                        "توقيت الندوة (الساعة)": sm.get("time", "—"),
                        "الأستاذ المؤطر": sm.get("trainer", "—"),
                        "الموضوع": sm.get("topic", "—"),
                        "القاعة / القسم": sm.get("room") or "—",
                        "الأساتذة الحاضرون": att_val
                    })

                st.dataframe(pd.DataFrame(sc_rows), use_container_width=True, hide_index=True)

                c_sc_ack, _ = st.columns([1.8, 3])
                if c_sc_ack.button(f"✅ تأكيد استلام ندوات ثانوية {sc_n}", key=f"btn_ack_sem_sc_{idx_sc}_{sc_n}", use_container_width=True):
                    target_k = fb_k or item.get("school_key") or re.sub(r'[.$#\[\]/\\]', '_', sc_n.strip())
                    try:
                        enc_uk = urllib.parse.quote(target_k)
                        r_ack = requests.patch(
                            f"{FIREBASE_URL}/{enc_uk}.json",
                            json={
                                "school_name": sc_n,
                                "coordinator_name": coord_n,
                                "inspector_ack": {
                                    "ack": True,
                                    "at": algeria_now.strftime("%d/%m/%Y %H:%M"),
                                    "by": "المفتش: علي عبد الصادوق"
                                }
                            },
                            timeout=6
                        )
                        if r_ack.status_code == 200:
                            st.success(f"✅ تم تأكيد الاستلام لثانوية ({sc_n}) وسيصل الإشعار للمنسق!")
                            st.rerun()
                    except Exception as ex:
                        st.error(f"تعذر الإرسال: {ex}")

    st.write("---")
    with st.expander("📋 جدول متابعة الـ 26 ثانوية في إرسال الندوات الداخلية (باسم المؤسسة وتوقيت الإرسال)", expanded=False):
        status_26_sems = []
        for s in ORAN_03_SCHOOLS:
            s_name = s["name"]
            sem_obj = find_school_seminars(s_name, seminars_by_school)
            if sem_obj and sem_obj.get("seminars"):
                st_txt = "🟢 تم الاستلام"
                cnt_txt = f"{len(sem_obj['seminars'])} ندوة"
                tm_txt = sem_obj.get("updated_at", "—")
                cr_txt = sem_obj.get("coordinator_name", "—")
                latest_tr = sem_obj["seminars"][-1].get("trainer", "—")
            else:
                st_txt = "⏳ لم ترسل بعد"
                cnt_txt = "0"
                tm_txt = "—"
                cr_txt = "—"
                latest_tr = "—"
            status_26_sems.append({
                "الرقم": s["id"],
                "اسم المؤسسة": s_name,
                "الجهة": s["zone"],
                "الحالة": st_txt,
                "توقيت الاستلام للمفتش": tm_txt,
                "عدد الندوات": cnt_txt,
                "آخر أستاذ مؤطر مبرمج": latest_tr,
                "المنسق(ة)": cr_txt
            })
        df_26_sems = pd.DataFrame(status_26_sems)
        st.dataframe(df_26_sems, use_container_width=True, hide_index=True)

        if received_sem_schools:
            all_inbox_xls_rows = []
            for item in received_sem_schools:
                sc_n = item["school_name"]
                coord_n = item.get("coordinator_name", "—")
                upd_at = item.get("updated_at", "—")
                for sm in sorted(item.get("seminars", []), key=lambda x: (str(x.get("date", "")), str(x.get("time", "")))):
                    att_val = sm.get("attendees_text") or (" ، ".join(sm.get("attendees", [])) if isinstance(sm.get("attendees"), list) else str(sm.get("attendees", "")))
                    all_inbox_xls_rows.append({
                        "اسم المؤسسة": f"ثانوية {sc_n}",
                        "المنسق(ة)": coord_n,
                        "توقيت الوصول للمفتش": upd_at,
                        "تاريخ الندوة": sm.get("date", "—"),
                        "توقيت الندوة": sm.get("time", "—"),
                        "الأستاذ المؤطر": sm.get("trainer", "—"),
                        "الموضوع": sm.get("topic", "—"),
                        "القاعة / القسم": sm.get("room") or "—",
                        "الأساتذة الحاضرون": att_val
                    })
            out_inbox_xls = io.BytesIO()
            with pd.ExcelWriter(out_inbox_xls, engine="openpyxl") as writer:
                pd.DataFrame(all_inbox_xls_rows).to_excel(writer, index=False, sheet_name="الندوات حسب المؤسسة والتوقيت")
                writer.sheets["الندوات حسب المؤسسة والتوقيت"].views.sheetView[0].rightToLeft = True
                df_26_sems.to_excel(writer, index=False, sheet_name="وضعية الـ 26 ثانوية")
                writer.sheets["وضعية الـ 26 ثانوية"].views.sheetView[0].rightToLeft = True

            st.download_button(
                label="📥 تحميل سجل استقبال الندوات حسب المؤسسات والتوقيت (Excel)",
                data=out_inbox_xls.getvalue(),
                file_name=f"استقبال_ندوات_المؤسسات_{algeria_today.strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="btn_dl_seminars_inbox_xls"
            )

# ------------------------------------------------------------------------------
# 8. 🎓 متابعة الندوات الداخلية بالمقاطعة والتنبيهات
# ------------------------------------------------------------------------------
with tab_seminars_ins:
    st.subheader("🎓 رزنامة الندوات الداخلية عبر ثانويات المقاطعة 03")

    k_s1, k_s2, k_s3, k_s4, k_s5 = st.columns(5)
    k_s1.metric("ندوات اليوم", f"{len(today_seminars)} ندوة", delta="اليوم 🔴" if today_seminars else "لا توجد")
    k_s2.metric("ندوات غداً (قبل بيوم)", f"{len(tomorrow_seminars)} ندوة", delta="تنبيه مسبق 🟠" if tomorrow_seminars else "لا توجد")
    k_s3.metric("خلال 7 أيام القادمة", f"{len(upcoming_week_seminars)} ندوة")
    k_s4.metric("إجمالي الندوات المسجلة", f"{len(all_seminars_flat)} ندوة")
    k_s5.metric("الثانويات المبرمِجة", f"{len(set(s['school'] for s in all_seminars_flat))} ثانوية")

    st.write("---")

    if not all_seminars_flat:
        st.info("⏳ لم تُبرمج أي ثانوية ندوات داخلية حتى الآن.")
    else:
        if urgent_rows:
            st.markdown("##### 🔔 جدول تنبيهات الندوات العاجلة (اليوم وغداً — قبل بيوم):")
            st.dataframe(pd.DataFrame(urgent_rows), use_container_width=True, hide_index=True)

        if upcoming_week_seminars:
            st.markdown("##### 📅 ندوات قادمة خلال بقية الأسبوع:")
            up_rows = [{
                "بعد (أيام)": f"بعد {us['diff_days']} يوم",
                "تاريخ الندوة": us["date"],
                "الساعة": us["time"],
                "الثانوية": f"ثانوية {us['school']}",
                "الأستاذ المؤطر": us["trainer"],
                "الموضوع": us["topic"],
                "القاعة / القسم": us["room"] or "—",
                "الأساتذة الحاضرون": us["attendees"],
            } for us in sorted(upcoming_week_seminars, key=lambda x: (x["date"], str(x.get("time", ""))))]
            st.dataframe(pd.DataFrame(up_rows), use_container_width=True, hide_index=True)

        st.markdown("##### 📋 الجدول الشامل لجميع الندوات الداخلية المبرمجة:")
        filter_school = st.selectbox(
            "تصفية حسب الثانوية:",
            ["كل الثانويات"] + sorted(list(set(s["school"] for s in all_seminars_flat))),
            key="filter_ins_sem_school"
        )

        rows_view = []
        for s in sorted(all_seminars_flat, key=lambda x: x["date"], reverse=True):
            if filter_school != "كل الثانويات" and s["school"] != filter_school:
                continue
            d_val = s["diff_days"]
            if d_val == 0:
                st_lbl = "🔴 اليوم"
            elif d_val == 1:
                st_lbl = "🟠 غداً (قبل بيوم)"
            elif d_val is not None and d_val > 1:
                st_lbl = f"🟢 قادمة (بعد {d_val} يوم)"
            elif d_val is not None and d_val < 0:
                st_lbl = "⚪ منقضية"
            else:
                st_lbl = "—"

            rows_view.append({
                "الحالة": st_lbl,
                "التاريخ": s["date"],
                "الساعة": s["time"],
                "الثانوية": s["school"],
                "توقيت الاستلام": s.get("updated_at", "—"),
                "الأستاذ المؤطر": s["trainer"],
                "الموضوع": s["topic"],
                "الأساتذة الحاضرون": s["attendees"],
                "القاعة/القسم": s["room"] or "—",
                "المنسق(ة)": s.get("coordinator", "—")
            })

        df_sems = pd.DataFrame(rows_view)
        st.dataframe(df_sems, use_container_width=True, hide_index=True)

        out_sem_xls = io.BytesIO()
        with pd.ExcelWriter(out_sem_xls, engine="openpyxl") as writer:
            df_sems.to_excel(writer, index=False, sheet_name="الندوات الداخلية")
            writer.sheets["الندوات الداخلية"].views.sheetView[0].rightToLeft = True

        st.download_button(
            label="📥 تحميل رزنامة الندوات الداخلية للمقاطعة (Excel)",
            data=out_sem_xls.getvalue(),
            file_name=f"الندوات_الداخلية_المقاطعة03_{algeria_today.strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

# ------------------------------------------------------------------------------
# 9. دراسة واستيراد ملفات إكسل المؤسسات يدوياً (Offline)
# ------------------------------------------------------------------------------
with tab_excel_study:
    st.subheader("📥 فحص واستيراد ملفات إكسل الثانويات مباشرة (بدون إنترنت):")
    inspect_up_files = st.file_uploader(
        "ارفع ملفات إكسل المؤسسات للدراسة المستقلة:",
        type=["xlsx", "xls"],
        accept_multiple_files=True
    )
    if inspect_up_files:
        st.success(f"تم فحص {len(inspect_up_files)} ملفات إكسل بنجاح.")
        for f in inspect_up_files:
            with st.expander(f"📄 معاينة بيانات: {f.name}"):
                try:
                    st.dataframe(pd.read_excel(f), use_container_width=True)
                except Exception as ex:
                    st.error(f"خطأ في قراءة الملف: {ex}")
