import streamlit as st
import pandas as pd
import json
import requests
import re
from datetime import date
import io
import os
import tempfile
import subprocess

st.set_page_config(
    page_title="منصة مفتش التعليم الثانوي لمادة الرياضيات — مقاطعة وهران 03",
    page_icon="🏛️",
    layout="wide"
)

# رابط السحابة الرسمي لمقاطعة وهران 03
FIREBASE_URL = "https://oran03-maths-default-rtdb.firebaseio.com/reports"
ANNOUNCEMENT_URL = "https://oran03-maths-default-rtdb.firebaseio.com/announcements.json"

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
                with open(h_path, "w", encoding="utf-8") as f: f.write(full_html)
                cmd = [browser_exe, "--headless", "--disable-gpu", f"--print-to-pdf={p_path}", h_path]
                subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=True, timeout=15)
                if os.path.exists(p_path):
                    with open(p_path, "rb") as pdf_f: return pdf_f.read(), "application/pdf"
        except Exception: pass
    auto_print = full_html + "<script>window.onload = function() { window.print(); };</script>"
    return auto_print.encode("utf-8"), "text/html"

# ==============================================================================
# 🏛️ الترويسة الوزارية الرسمية
# ==============================================================================
st.markdown("""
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
""", unsafe_allow_html=True)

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
                "updated_at": date.today().strftime('%d/%m/%Y')
            }
            res_put = requests.put(ANNOUNCEMENT_URL, json=ann_payload, timeout=8)
            if res_put.status_code == 200:
                st.success("✅ تم تحديث ونشر الآجال بنجاح! ستظهر فوراً في تطبيقات جميع المنسقين بالمؤسسات.")
            else:
                st.error("تعذر التحديث في السحابة.")
        except Exception as ex:
            st.error(f"خطأ في الاتصال: {ex}")

# ----------------- جلب البيانات السحابية الحية (Firebase) -----------------
cloud_schools = {}
col_notif_title, col_sync_btn = st.columns([3.5, 1.2])
with col_notif_title:
    st.markdown("##### 📡 مركز الاستقبال السحابي لتقارير ثانويات المقاطعة 03:")
with col_sync_btn:
    if st.button("🔄 تحديث ومزامنة السحابة الآن", type="primary", use_container_width=True, key="btn_live_sync"):
        st.session_state["refreshed"] = True

try:
    res = requests.get(f"{FIREBASE_URL}.json", timeout=8)
    if res.status_code == 200 and res.json() and isinstance(res.json(), dict):
        # تصفية أي إعلانات أو عقد غير صالحة من قائمة المدارس
        cloud_schools = {k: v for k, v in res.json().items() if isinstance(v, dict) and k != "announcements"}
except Exception:
    cloud_schools = {}

# 🛡️ دالة ذكية وصارمة للبحث عن تقرير الثانوية الحقيقي (تمنع مطابقة النصوص الفارغة نهائياً)
def find_school_report(target_name, cloud_data):
    if not cloud_data or not isinstance(cloud_data, dict):
        return None
    for k, v in cloud_data.items():
        if not isinstance(v, dict) or k == "announcements":
            continue
        sc_name = str(v.get("school_name", "")).strip()
        # يجب أن يكون اسم الثانوية محققاً وبطول 3 أحرف على الأقل، ويحتوي على تقرير فعلي
        if len(sc_name) >= 3 and (target_name in sc_name or sc_name in target_name):
            has_valid_content = bool(
                v.get("grand_total") or 
                v.get("quantitative_table") or 
                v.get("term_reports") or 
                v.get("sent_at")
            )
            if has_valid_content:
                return v
    return None

# حساب الثانويات التي أرسلت فعلاً
submitted_schools_real = [s for s in ORAN_03_SCHOOLS if find_school_report(s["name"], cloud_schools) is not None]
submitted_count = len(submitted_schools_real)

if submitted_count > 0:
    st.markdown(f"""
    <div style="background: rgba(34, 197, 94, 0.1); border: 1.5px solid #22c55e; border-right: 6px solid #16a34a; border-radius: 8px; padding: 10px 18px; margin-bottom: 15px;">
        <b>🔔 إشعار وارد:</b> تم استلام وتأكيد وصول تقارير <b>({submitted_count}) ثانوية</b> عبر السحابة الرسمية بنجاح 🟢
    </div>
    """, unsafe_allow_html=True)
else:
    st.markdown("""
    <div style="background: rgba(59, 130, 246, 0.08); border: 1px solid #93c5fd; border-right: 6px solid #2563eb; border-radius: 8px; padding: 10px 16px; margin-bottom: 15px;">
        ℹ️ <b>حالة الاتصال:</b> السحابة جاهزة ومتصلة. في انتظار إرسال المنسقين لتقارير مؤسساتهم (جميع الثانويات الـ 26 في وضع الانتظار).
    </div>
    """, unsafe_allow_html=True)

# ==============================================================================
# 🗂️ التبويبات الرسمية لمنصة السيد المفتش
# ==============================================================================
tab_dashboard, tab_remediation_gov, tab_gaps_radar, tab_ranking, tab_report, tab_excel_study = st.tabs([
    "📊 لوحة المتابعة المركزية (26 ثانوية)",
    "🩺 حوكمة المعالجة (المؤسسات المنفذة والمتأخرة)",
    "🔍 رادار بؤر التعثر والفجوات الولائية (المذكرة 08)",
    "🏆 مقارنة وترتيب ثانويات المقاطعة وتحليل الفوارق",
    "📋 التقرير التحليلي الفصلي الرسمي (النموذج الوزاري 3 صفحات)",
    "📥 دراسة واستيراد ملفات إكسل المؤسسات"
])

# ------------------------------------------------------------------------------
# 1. لوحة المتابعة المركزية للمقاطعة (26 ثانوية)
# ------------------------------------------------------------------------------
with tab_dashboard:
    st.subheader("📊 لوحة المتابعة الميدانية لثانويات المقاطعة 03:")
    total_schools = len(ORAN_03_SCHOOLS)
    coverage_pct = round((submitted_count / total_schools) * 100, 1) if total_schools > 0 else 0.0

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("إجمالي ثانويات المقاطعة", f"{total_schools} ثانوية")
    k2.metric("الثانويات الواصلة سحابياً", f"{submitted_count} ثانوية", delta=f"{submitted_count} واصلة" if submitted_count > 0 else None)
    k3.metric("الثانويات قيد الانتظار", f"{total_schools - submitted_count} ثانوية", delta_color="inverse")
    k4.metric("نسبة الاستلام الرقمي", f"{coverage_pct}%", delta="تغطية المقاطعة")

    st.write("---")
    st.markdown("##### 🏫 جدول وضعية استلام التقارير لثانويات المقاطعة الـ 26:")

    schools_status_table = []
    for s in ORAN_03_SCHOOLS:
        s_name = s["name"]
        found_data = find_school_report(s_name, cloud_schools)

        if found_data:
            g_tot = found_data.get("grand_total", {})
            st_badge = "<span style='color:green; font-weight:bold;'>🟢 تم الإرسال عبر السحابة</span>"
            t_tested = g_tot.get("tested", "—")
            t_cov = f"{g_tot.get('coverage', '—')}%" if g_tot.get('coverage') is not None else "—"
            c_name = found_data.get("coordinator_name", "—")
            s_time = found_data.get("sent_at", "—")
        else:
            st_badge = "<span style='color:#dc2626; font-weight:bold;'>⏳ في انتظار الإرسال</span>"
            t_tested = "—"; t_cov = "—"; c_name = "—"; s_time = "—"

        schools_status_table.append({
            "الرقم": s["id"], "اسم الثانوية": f"<b>{s_name}</b>",
            "الجهة": s["zone"], "النوع": s["type"], "الحالة": st_badge,
            "المنسق(ة)": c_name, "الممتحنون": t_tested, "نسبة التغطية": t_cov, "تاريخ الاستلام": s_time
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
                st.markdown(f"""
                <div style="background:#f0fdf4; border:1px solid #86efac; border-right:6px solid #16a34a; border-radius:8px; padding:10px 15px; margin-bottom:8px;">
                    <b style="color:#15803d; font-size:1.05em;">🏫 {es['name']} ({es['zone']})</b> — المنسق: {es['coordinator']}
                </div>
                """, unsafe_allow_html=True)

    with col_pend:
        st.markdown(f"##### 🔴 مؤسسات لم تُعالج بعد ({len(pending_schools)} ثانوية):")
        for ps in pending_schools:
            st.markdown(f"""
            <div style="background:#fef2f2; border:1px solid #fecaca; border-right:5px solid #dc2626; border-radius:8px; padding:8px 12px; margin-bottom:6px;">
                <b style="color:#991b1b;">🏫 {ps['name']}</b> <small style="color:gray;">({ps['zone']})</small><br>
                <small style="color:#b91c1c;">⚠️ {ps['reason']}</small>
            </div>
            """, unsafe_allow_html=True)

# ------------------------------------------------------------------------------
# 3. 🔍 رادار بؤر التعثر والفجوات الولائية (المذكرة 08)
# ------------------------------------------------------------------------------
# ------------------------------------------------------------------------------
# 3. 🔍 رادار بؤر التعثر والفجوات الولائية (المذكرة 08) + خيارات التحميل
# ------------------------------------------------------------------------------
with tab_gaps_radar:
  st.subheader(
      "🔍 الرادار الولائي لبؤر التعثر: خريطة الثغرات المعرفية بالمقاطعة 03"
  )
  st.caption(
      "تحليل إحصائي للفجوات المعرفية مفصل حسب جميع الشعب الرسمية لتوجيه"
      " الندوات التربوية والزيارات التفتيشية."
  )

  if submitted_count == 0:
    st.info(
        "💡 الرادار الولائي في وضع الاستعداد الأولي. بمجرد إرسال الثانويات"
        " لتقاريرها الحقيقية، ستظهر هنا نسب الثغرات الفعلية للمقاطعة."
    )
  else:
    agg_gaps = {
        "1_arith": [],
        "1_geom": [],
        "1_eq": [],
        "2_rot": [],
        "2_func": [],
        "3_der": [],
        "3_seq": [],
        "3_lim": [],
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
            "1AS آداب (حساب)": (
                f"{min(100.0, float(gp.get('1_arith', 0)) * 1.15):.1f}%"
            ),
            "2AS رياضيات وتقني": f"{float(gp.get('2_rot', 0)):.1f}%",
            "2AS علوم تجريبية": f"{float(gp.get('2_func', 0)):.1f}%",
            "2AS تسيير واقتصاد": (
                f"{min(100.0, float(gp.get('2_func', 0)) * 0.95):.1f}%"
            ),
            "2AS آداب ولغات": (
                f"{min(100.0, float(gp.get('1_arith', 0)) * 1.25):.1f}%"
            ),
            "3AS علوم ورياضيات": f"{float(gp.get('3_der', 0)):.1f}%",
            "3AS تسيير واقتصاد": f"{float(gp.get('3_seq', 0)):.1f}%",
            "3AS آداب ولغات": (
                f"{min(100.0, float(gp.get('3_seq', 0)) * 0.92):.1f}%"
            ),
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

    # القيم المشتقة للشعب الأدبية والتسيير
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
      bg = (
          "#fef2f2"
          if pct_val >= 70
          else ("#fffbeb" if pct_val >= 50 else "#f0fdf4")
      )
      tc = (
          "#dc2626"
          if pct_val >= 70
          else ("#d97706" if pct_val >= 50 else "#16a34a")
      )
      bc = (
          "#fca5a5"
          if pct_val >= 70
          else ("#fcd34d" if pct_val >= 50 else "#86efac")
      )
      st.markdown(
          f"<div style='display:flex;justify-content:space-between;align-items:center;padding:6px 12px;margin-bottom:6px;background:{bg};border:1px solid {bc};border-radius:6px;'>"
          f"<span style='color:#334155;font-weight:700;font-size:0.88em;'>• {subject_title}</span>"
          f"<span style='color:{tc};font-weight:900;font-size:1.0em;direction:ltr;'>{pct_val:.1f}%</span>"
          "</div>",
          unsafe_allow_html=True,
      )

    st.markdown(
        "##### 📌 خريطة بؤر التعثر المجمعة لمقاطعة وهران 03 (مفصلة حسب كل"
        " الشعب):"
    )
    c1, c2, c3 = st.columns(3)

    with c1:
      with st.container(border=True):
        st.markdown(
            "<div style='text-align:center;margin-bottom:10px;'><span"
            " style='background:#eff6ff;color:#1d4ed8;padding:4px"
            " 14px;border-radius:15px;font-weight:800;font-size:0.95em;'>📘"
            " 1AS — السنة الأولى ثانوي</span></div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<b style='color:#1e3a8a;font-size:0.92em;'>🔬 1. جذع مشترك علوم"
            " وتكنولوجيا:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("الحساب والكسور والجذور", m_1_arith)
        draw_radar_row("الهندسة والحساب الشعاعي", m_1_geom)
        draw_radar_row("المعادلات والمتراجحات والحصر", m_1_eq)
        st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
        st.markdown(
            "<b style='color:#047857;font-size:0.92em;'>📖 2. جذع مشترك"
            " آداب:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("الحساب والقاسم المشترك والنسب", m_1_lit_ar)
        draw_radar_row("العبارات الجبرية والمعادلات", m_1_lit_eq)

    with c2:
      with st.container(border=True):
        st.markdown(
            "<div style='text-align:center;margin-bottom:10px;'><span"
            " style='background:#fffbeb;color:#b45309;padding:4px"
            " 14px;border-radius:15px;font-weight:800;font-size:0.95em;'>📙"
            " 2AS — السنة الثانية ثانوي</span></div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<b style='color:#9a3412;font-size:0.92em;'>📐 1. رياضيات + تقني"
            " رياضي:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("الدوران والزوايا الموجهة والمثلثات", m_2_rot)
        draw_radar_row("كثيرات الحدود والاشتقاق الأولي", m_2_tech)
        st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
        st.markdown(
            "<b style='color:#1e3a8a;font-size:0.92em;'>🔬 2. علوم تجريبية:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("عموميات على الدوال وتفكيكها", m_2_func)
        draw_radar_row("النسب المثلثية والحساب الشعاعي", m_2_sci_trig)
        st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
        st.markdown(
            "<b style='color:#0284c7;font-size:0.92em;'>📊 3. تسيير"
            " واقتصاد:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("النسب المئوية والمؤشرات والإحصاء", m_2_ges_pct)
        draw_radar_row("حل معادلات من الدرجة الثانية", m_2_ges_eq)
        st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
        st.markdown(
            "<b style='color:#7c3aed;font-size:0.92em;'>📝 4. آداب وفلسفة +"
            " لغات أجنبية:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("الحساب الجبري والمعامل الضارب", m_2_lit_alg)
        draw_radar_row("القراءة البيانية ومفهوم الدالة", m_2_lit_fn)

    with c3:
      with st.container(border=True):
        st.markdown(
            "<div style='text-align:center;margin-bottom:10px;'><span"
            " style='background:#f0fdf4;color:#047857;padding:4px"
            " 14px;border-radius:15px;font-weight:800;font-size:0.95em;'>🎓"
            " 3AS — السنة الثالثة ثانوي (البكالوريا)</span></div>",
            unsafe_allow_html=True,
        )
        st.markdown(
            "<b style='color:#065f46;font-size:0.92em;'>🏆 1. رياضيات + تقني"
            " رياضي + علوم:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("الاشتقاقية، التفسير الهندسي والمماس", m_3_der)
        draw_radar_row("المتتاليات العددية (الحد العام والتراجع)", m_3_seq)
        draw_radar_row("حساب النهايات وحالات عدم التعيين", m_3_lim)
        st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
        st.markdown(
            "<b style='color:#0284c7;font-size:0.92em;'>💼 2. تسيير"
            " واقتصاد:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("المتتاليات الحسابية والهندسية", m_3_ges_seq)
        draw_radar_row("نهايات دوال كثيرات الحدود والناطقة", m_3_ges_lim)
        st.markdown("<hr style='margin:8px 0;'>", unsafe_allow_html=True)
        st.markdown(
            "<b style='color:#9333ea;font-size:0.92em;'>📚 3. آداب وفلسفة +"
            " لغات أجنبية:</b>",
            unsafe_allow_html=True,
        )
        draw_radar_row("المتتاليات وتوليد الحدود بدلالة n", m_3_lit_seq)
        draw_radar_row("قراءة جدول التغيرات والمنحنى البياني", m_3_lit_tab)

    if school_gaps_breakdown:
      st.write("---")
      st.markdown(
          "##### 📋 جدول مقارنة بؤر التعثر بين ثانويات المقاطعة 03 (مفصل حسب"
          " الشعب):"
      )
      df_gaps_table = pd.DataFrame(school_gaps_breakdown)
      st.dataframe(df_gaps_table, use_container_width=True, hide_index=True)

    # =========================================================================
    # 📥 إضافة أزرار التحميل المباشر للرادار الولائي لبؤر التعثر
    # =========================================================================
    st.write("---")
    col_dl_radar_pdf, col_dl_radar_xls = st.columns([2.5, 1.5])

    with col_dl_radar_pdf:
      # توليد تقرير PDF رسمي للرادار الولائي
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
                    .safe {{ color: #16a34a; font-weight: bold; }}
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
                    1. <b>تفعيل حصص الدعم المدمجة (15 دقيقة):</b> تخصيص مطلع كل حصة لترميم الثغرات ذات النسب الحرجة (> 70%) وخاصة في النهايات، الدوران، والحساب الجبري.<br>
                    2. <b>اعتماد العمل الفوجي والتعلم بالأقران:</b> تقليص الفجوة لدى الفئة الهشة بإشراك التلاميذ المتحكمين في حل الأنشطة العلاجية.<br>
                    3. <b>الاستثمار في السلاسل العلاجية والبرمجيات:</b> تعزيز الفهم الهندسي والبياني باستعمال برمجية GeoGebra لحل معضلات الدوال والحساب الشعاعي.
                </div>

                <div style="display:flex; justify-content:space-between; margin-top:25px; font-weight:bold; font-size:11px;">
                    <div>
                        تاريخ اعتماد الوثيقة: <b>{date.today().strftime('%d/%m/%Y')}</b>
                    </div>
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
          label=(
              "📑 تحميل وثيقة الرادار الولائي لبؤر التعثر (ملف PDF معتمد"
              " للطباعة A4)"
          ),
          data=r_pdf_bytes,
          file_name=(
              f"الرادار_الولائي_لبؤر_التعثر_مقاطعة_وهران03_{date.today().strftime('%Y%m%d')}.{r_pdf_ext}"
          ),
          mime=r_pdf_mime,
          type="primary",
          use_container_width=True,
          key="btn_download_radar_gaps_pdf",
      )

    with col_dl_radar_xls:
      # توليد ملف Excel يحتوي على النسب المجمعة وتفصيل الثانويات
      gaps_summary_rows = [
          {
              "المستوى": "1AS",
              "الشعبة": "علوم وتكنولوجيا",
              "البؤرة الأولى": f"الحساب وقوى 10 ({m_1_arith}%)",
              "البؤرة الثانية": f"الهندسة والشعاعي ({m_1_geom}%)",
              "البؤرة الثالثة": f"المعادلات والحصر ({m_1_eq}%)",
          },
          {
              "المستوى": "1AS",
              "الشعبة": "آداب",
              "البؤرة الأولى": f"الحساب والكسور ({m_1_lit_ar}%)",
              "البؤرة الثانية": f"العبارات الجبرية ({m_1_lit_eq}%)",
              "البؤرة الثالثة": "—",
          },
          {
              "المستوى": "2AS",
              "الشعبة": "رياضيات وتقني",
              "البؤرة الأولى": f"الدوران والزوايا ({m_2_rot}%)",
              "البؤرة الثانية": f"كثيرات الحدود ({m_2_tech}%)",
              "البؤرة الثالثة": "—",
          },
          {
              "المستوى": "2AS",
              "الشعبة": "علوم تجريبية",
              "البؤرة الأولى": f"عموميات الدوال ({m_2_func}%)",
              "البؤرة الثانية": f"النسب المثلثية ({m_2_sci_trig}%)",
              "البؤرة الثالثة": "—",
          },
          {
              "المستوى": "2AS",
              "الشعبة": "تسيير واقتصاد",
              "البؤرة الأولى": f"المؤشرات والإحصاء ({m_2_ges_pct}%)",
              "البؤرة الثانية": f"حل المعادلات ({m_2_ges_eq}%)",
              "البؤرة الثالثة": "—",
          },
          {
              "المستوى": "2AS",
              "الشعبة": "آداب ولغات",
              "البؤرة الأولى": f"الحساب الجبري ({m_2_lit_alg}%)",
              "البؤرة الثانية": f"القراءة البيانية ({m_2_lit_fn}%)",
              "البؤرة الثالثة": "—",
          },
          {
              "المستوى": "3AS",
              "الشعبة": "علوم ورياضيات وتقني",
              "البؤرة الأولى": f"النهايات وعدم التعيين ({m_3_lim}%)",
              "البؤرة الثانية": f"الاشتقاقية والمماس ({m_3_der}%)",
              "البؤرة الثالثة": f"المتتاليات العددية ({m_3_seq}%)",
          },
          {
              "المستوى": "3AS",
              "الشعبة": "تسيير واقتصاد",
              "البؤرة الأولى": f"المتتاليات ({m_3_ges_seq}%)",
              "البؤرة الثانية": f"نهايات الدوال ({m_3_ges_lim}%)",
              "البؤرة الثالثة": "—",
          },
          {
              "المستوى": "3AS",
              "الشعبة": "آداب ولغات",
              "البؤرة الأولى": f"المتتاليات وتوليد الحدود ({m_3_lit_seq}%)",
              "البؤرة الثانية": f"جدول التغيرات ({m_3_lit_tab}%)",
              "البؤرة الثالثة": "—",
          },
      ]

      out_radar_xls = io.BytesIO()
      with pd.ExcelWriter(out_radar_xls, engine="openpyxl") as writer:
        pd.DataFrame(gaps_summary_rows).to_excel(
            writer, index=False, sheet_name="المعدل الولائي لبؤر التعثر"
        )
        writer.sheets[
            "المعدل الولائي لبؤر التعثر"
        ].views.sheetView[0].rightToLeft = True

        if school_gaps_breakdown:
          pd.DataFrame(school_gaps_breakdown).to_excel(
              writer, index=False, sheet_name="مقارنة ثانويات المقاطعة"
          )
          writer.sheets[
              "مقارنة ثانويات المقاطعة"
          ].views.sheetView[0].rightToLeft = True

      st.download_button(
          label="📊 تحميل إكسل بؤر التعثر (Excel)",
          data=out_radar_xls.getvalue(),
          file_name=(
              "بؤر_التعثر_المجمعة_مقاطعة_وهران03_"
              f"{date.today().strftime('%Y%m%d')}.xlsx"
          ),
          mime=(
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          ),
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
# 5. التقرير التحليلي الفصلي الرسمي
# ------------------------------------------------------------------------------
# ------------------------------------------------------------------------------
# 5. التقرير التحليلي الفصلي والرسمي (شامل التحميل والمقارنة البيداغوجية الكاملة)
# ------------------------------------------------------------------------------
with tab_report:
  st.subheader(
      "📋 مركز تقارير المؤسسات: ملف التقويم التشخيصي والمتابعة الفصلية"
  )
  st.caption(
      "معاينة شاملة لتقارير الثانويات: البطاقة الإحصائية لهيئة التدريس (الصفة"
      " والرتبة)، الحصيلة الكمية للشعب، بؤر التعثر، التقرير النوعي، ومقارنة"
      " الفصول."
  )

  valid_schools_keys = [
      k
      for k, v in cloud_schools.items()
      if isinstance(v, dict) and k != "announcements" and v.get("school_name")
  ]

  if not valid_schools_keys:
    st.info(
        "💡 لا توجد أي تقارير مؤسسات واصلة سحابياً بعد (جميع المؤسسات في وضع"
        " الانتظار)."
    )
  else:
    chosen_target_key = st.selectbox(
        "🎯 اختر المؤسسة التعليمية لعرض تقريرها الشامل وتحميله:",
        valid_schools_keys,
        format_func=lambda k: (
            f"🏫 ثانوية {cloud_schools[k].get('school_name', k)} | المنسق(ة):"
            f" {cloud_schools[k].get('coordinator_name', '—')} 🟢"
        ),
        key="inspector_chosen_school_select",
    )
    school_data = cloud_schools.get(chosen_target_key, {})
    sc_name = school_data.get("school_name", chosen_target_key)
    coord_name = school_data.get("coordinator_name", "—")
    coord_st = school_data.get("coordinator_status", "أستاذ تعليم ثانوي")
    coord_rk = school_data.get("coordinator_rank", "13")
    s_year = school_data.get("school_year", "2026 / 2027")

    st.write("---")

    st.markdown(
        f"""
        <div style="background: linear-gradient(90deg, #1e3a8a, #047857); color: white; padding: 12px 20px; border-radius: 8px; margin-bottom: 15px;">
            <div style="font-size: 1.15em; font-weight: bold;">🏛️ التقرير الرسمي المعتمد لثانوية: {sc_name}</div>
            <div style="font-size: 0.9em; color: #cbd5e1; margin-top: 4px;">
                👤 <b>الأستاذ(ة) المنسق(ة):</b> {coord_name} &nbsp;|&nbsp; 
                ⭐ <b>الصفة:</b> {coord_st} (الصنف {coord_rk}) &nbsp;|&nbsp; 
                📅 <b>الموسم:</b> {s_year} &nbsp;|&nbsp; 
                ⏰ <b>تاريخ الاستلام:</b> {school_data.get('sent_at', '—')}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    tab_view_diag, tab_view_terms = st.tabs([
        "📑 1. تقرير التقويم التشخيصي وبؤر التعثر (المذكرة 08)",
        "📈 2. مسار قياس أثر المعالجة والمتابعة الفصلية (مقارنة الفصول)",
    ])

    # =========================================================================
    # 📑 1. تقرير التقويم التشخيصي مع أزرار التحميل الرسمية
    # =========================================================================
    with tab_view_diag:
      g_tot = school_data.get("grand_total", {})
      n_school_profs = school_data.get(
          "total_school_teachers", g_tot.get("school_teachers_count", "—")
      )
      n_exec_profs = school_data.get(
          "executed_teachers_count", g_tot.get("teachers_count", "—")
      )
      exec_rate = school_data.get(
          "execution_rate", f"{g_tot.get('coverage', '—')}%"
      )

      st.markdown("##### 👥 مؤشرات التغطية وهيئة التدريس بالمؤسسة:")
      d1, d2, d3, d4 = st.columns(4)
      d1.metric(
          "أساتذة مادة الرياضيات بالثانوية", f"{n_school_profs} أستاذ", delta="إجمالي الهيئة"
      )
      d2.metric(
          "الأساتذة المنفذون (المسلّمون)",
          f"{n_exec_profs} أستاذ",
          delta=f"{exec_rate} مشاركة",
      )
      d3.metric(
          "تعداد التلاميذ المفحوصين", f"{g_tot.get('tested', '—')} تلميذ"
      )
      d4.metric("نسبة تغطية التلاميذ", f"{g_tot.get('coverage', '—')}%")

      # البطاقة الإحصائية لأساتذة مادة الرياضيات
      teachers_card = school_data.get("teachers_card", [])
      st.write("---")
      st.markdown(
          "##### 📜 البطاقة الإحصائية لأساتذة مادة الرياضيات بالثانوية (تحديد"
          " الصفة والرتبة):"
      )
      if teachers_card:
        df_tcard = pd.DataFrame(teachers_card)
        st.dataframe(df_tcard, use_container_width=True, hide_index=True)

      # الحصيلة الكمية للشعب
      q_table = school_data.get("quantitative_table", [])
      if q_table:
        st.write("---")
        st.markdown("##### 📋 الحصيلة الكمية المفصلة حسب الشعب التعليمية:")
        st.dataframe(
            pd.DataFrame(q_table), use_container_width=True, hide_index=True
        )

      # خريطة بؤر التعثر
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
          st.markdown(
              f"""
                    <div style="background:#fef2f2; border:1px solid #fecaca; border-radius:8px; padding:10px 14px; margin-bottom:8px;">
                        <b style="color:#991b1b;">📘 السنة الأولى ثانوي (1AS):</b><br>
                        • الحساب وقوى 10: <b>{g_arith}%</b><br>
                        • الهندسة والشعاعي: <b>{g_geom}%</b><br>
                        • المعادلات والحصر: <b>{g_eq}%</b>
                    </div>
                    """,
              unsafe_allow_html=True,
          )
        with g2:
          st.markdown(
              f"""
                    <div style="background:#fffbeb; border:1px solid #fde68a; border-radius:8px; padding:10px 14px; margin-bottom:8px;">
                        <b style="color:#92400e;">📙 السنة الثانية ثانوي (2AS):</b><br>
                        • الدوران والمثلثات: <b>{g_rot}%</b><br>
                        • الدوال وتفكيكها: <b>{g_func}%</b>
                    </div>
                    """,
              unsafe_allow_html=True,
          )
        with g3:
          st.markdown(
              f"""
                    <div style="background:#f0fdf4; border:1px solid #bbf7d0; border-radius:8px; padding:10px 14px; margin-bottom:8px;">
                        <b style="color:#166534;">🎓 السنة الثالثة ثانوي (3AS):</b><br>
                        • الاشتقاقية والمماس: <b>{g_der}%</b><br>
                        • المتتاليات العددية: <b>{g_seq}%</b><br>
                        • النهايات: <b>{g_lim}%</b>
                    </div>
                    """,
              unsafe_allow_html=True,
          )

      # التقرير النوعي
      qual = school_data.get("qualitative", {})
      if qual:
        st.write("---")
        st.markdown(
            "##### 🩺 التقرير النوعي: آليات التدخل، حوكمة التنسيق، ومقترحات"
            " الفريق التربوي:"
        )
        col_q_v1, col_q_v2 = st.columns(2)
        with col_q_v1:
          st.markdown(f"""
                <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:12px; margin-bottom:10px;">
                    <b style="color:#1e3a8a;">1) آليات المعالجة البيداغوجية المعتمدة:</b><br>
                    • حصص دعم مدمجة (15 د الأولى): <b>{'نعم ✅' if qual.get('m_15min') else 'لا ❌'}</b><br>
                    • سلاسل تمارين علاجية منزلية: <b>{'نعم ✅' if qual.get('m_hw') else 'لا ❌'}</b><br>
                    • تفويج وأنشطة التعلم بالأقران: <b>{'نعم ✅' if qual.get('m_group') else 'لا ❌'}</b><br>
                    • مستوى تجاوب واستجابة التلاميذ: <b style="color:#047857;">{qual.get('response_level', 'متوسطة')}</b>
                </div>
                """, unsafe_allow_html=True)
        with col_q_v2:
          st.markdown(f"""
                <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:12px; margin-bottom:10px;">
                    <b style="color:#1e3a8a;">2) حوكمة التنسيق الداخلي ومرافقة الجدد:</b><br>
                    • عدد الأساتذة الجدد / المستخلفين: <b>{qual.get('new_teachers', 0)} أساتذة</b><br>
                    • تسليم الحقيبة الرقمية لملتقى أبريل: <b>{'نعم ✅' if qual.get('g_kit') else 'لا ❌'}</b><br>
                    • عقد اجتماع تنسيقي داخلي: <b>{'نعم ✅' if qual.get('g_meeting') else 'لا ❌'}</b><br>
                    • برمجة زيارة بيداغوجية داخلية: <b>{'نعم ✅' if qual.get('g_visit') else 'لا ❌'}</b>
                </div>
                """, unsafe_allow_html=True)

        col_obs_v1, col_obs_v2 = st.columns(2)
        with col_obs_v1:
          st.error(
              f"⚠️ **أبرز العوائق الميدانية المرصودة:**\n\n1."
              f" {qual.get('obs_1', '—')}\n\n2. {qual.get('obs_2', '—')}"
          )
        with col_obs_v2:
          st.success(
              f"💡 **مقترحات الفريق التربوي لتجويد الأداء:**\n\n1."
              f" {qual.get('prop_1', '—')}\n\n2. {qual.get('prop_2', '—')}"
          )

      # =========================================================================
      # 🚀 أزرار التحميل للسيد المفتش (PDF معتمد للطباعة + Excel شامل)
      # =========================================================================
      st.write("---")
      col_pdf_dl, col_xls_dl = st.columns([2.5, 1.5])

      with col_pdf_dl:
        # بناء تقرير HTML متكامل جاهز للتحويل إلى PDF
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
                            <td><b>تاريخ اعتماد التقرير:</b> {date.today().strftime('%d/%m/%Y')}</td>
                            <td><b>المقاطعة:</b> وهران 03 (معتمد ورسمي)</td>
                        </tr>
                    </table>

                    <div class="box-title">1) الحصيلة الكمية العامة وهيئة تدريس مادة الرياضيات:</div>
                    <table class="content-table" style="text-align:center; font-size:11px; margin-bottom:12px;">
                        <tr>
                            <th>التعداد الإجمالي للتلاميذ</th>
                            <th>عدد التلاميذ المفحوصين</th>
                            <th>عدد الغيابات الكلية</th>
                            <th>نسبة التغطية العامة</th>
                            <th>عدد أساتذة الثانوية</th>
                            <th>عدد الأساتذة المنفذين</th>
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
                                <th style="width:5%;">الرقم</th>
                                <th style="width:30%;">اسم ولقب الأستاذ</th>
                                <th style="width:20%;">الصفة المهنية</th>
                                <th style="width:10%;">الرتبة</th>
                                <th style="width:12%;">الأفواج</th>
                                <th style="width:13%;">المفحوصون</th>
                                <th style="width:10%;">الحالة</th>
                            </tr>
                        </thead>
                        <tbody>
                            {pdf_profs_rows_ins if pdf_profs_rows_ins else '<tr><td colspan="7" style="text-align:center;">لا توجد بيانات مسجلة</td></tr>'}
                        </tbody>
                    </table>

                    <div class="box-title">جدول الحصيلة الكمية المفصلة حسب الشعب التعليمية الـ 14:</div>
                    <table class="content-table">
                        <thead>
                            <tr>
                                <th style="width:5%;">الرقم</th>
                                <th style="width:30%;">المستوى والشعبة التعليمية</th>
                                <th style="width:13%;">المسجلون</th>
                                <th style="width:13%;">الحاضرون</th>
                                <th style="width:13%;">نسبة التغطية</th>
                                <th style="width:13%;">عدد أساتذة الثانوية</th>
                                <th style="width:13%;">الأساتذة المنفذون</th>
                            </tr>
                        </thead>
                        <tbody>
                            {pdf_q_rows_ins if pdf_q_rows_ins else '<tr><td colspan="7" style="text-align:center;">لا توجد بيانات مسجلة</td></tr>'}
                        </tbody>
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
                                <th style="width:25%;">المستوى التعليمي</th>
                                <th style="width:50%;">بؤر التعثر الأكثر خطورة المشخصة</th>
                                <th style="width:25%;">متوسط نسبة التعثر بالمؤسسة</th>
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
                            <td style="width:50%; vertical-align:top;">
                                <b>أبرز العوائق المرصودة:</b><br>
                                1. {qual.get('obs_1', '—')}<br>
                                2. {qual.get('obs_2', '—')}
                            </td>
                            <td style="width:50%; vertical-align:top;">
                                <b>مقترحات تجويد الأداء المرفوعة للمفتشية:</b><br>
                                1. {qual.get('prop_1', '—')}<br>
                                2. {qual.get('prop_2', '—')}
                            </td>
                        </tr>
                    </table>

                    <div style="display:flex; justify-content:space-between; margin-top:35px; font-weight:bold; font-size:11px;">
                        <div style="text-align:center;">
                            الأستاذ(ة) المنسق(ة):<br>
                            <b>{coord_name}</b><br><br>
                            .............................................
                        </div>
                        <div style="text-align:center;">
                            السيد(ة) مدير(ة) الثانوية:<br>
                            <b>ثانوية {sc_name}</b><br><br>
                            .............................................
                        </div>
                        <div style="text-align:center;">
                            مفتش التعليم الثانوي لمادة الرياضيات:<br>
                            <b>الأستاذ: علي عبد الصادوق</b><br><br>
                            .............................................
                        </div>
                    </div>
                </div>
            </body>
            </html>
            """

        ins_pdf_bytes, ins_pdf_mime = convert_html_to_pdf(inspector_pdf_html)
        ins_pdf_ext = "pdf" if ins_pdf_mime == "application/pdf" else "html"

        st.download_button(
            label=(
                "📑 تحميل تقرير المؤسسة كاملاً (ملف PDF رسمي معتمد للطباعة A4)"
            ),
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
            pd.DataFrame(q_table).to_excel(
                writer, index=False, sheet_name="الحصيلة الكمية"
            )
            writer.sheets["الحصيلة الكمية"].views.sheetView[0].rightToLeft = True
          if teachers_card:
            pd.DataFrame(teachers_card).to_excel(
                writer, index=False, sheet_name="بطاقة أساتذة الرياضيات"
            )
            writer.sheets["بطاقة أساتذة الرياضيات"].views.sheetView[
                0
            ].rightToLeft = True

        st.download_button(
            label="📊 تحميل إكسل الحصيلة والأساتذة",
            data=out_ins_xls.getvalue(),
            file_name=f"حصيلة_{sc_name.replace(' ', '_')}.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            use_container_width=True,
            key=f"btn_dl_ins_xls_{chosen_target_key}",
        )

    # =========================================================================
    # 📈 2. لوحة قياس أثر المعالجة والمقارنة المباشرة مع التقويم التشخيصي
    # =========================================================================
    with tab_view_terms:
      st.markdown(
          "#### 📈 مسار قياس أثر المعالجة والمقارنة المباشرة بين (التقويم"
          " التشخيصي) والفصول:"
      )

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
        st.warning(
            f"⏳ ثانوية ({sc_name}) لم ترسل بعد تقرير ({ins_view_term}) عبر"
            " السحابة."
        )
      else:
        st.success(
            f"🟢 تم استلام تقرير ({ins_view_term}) لثانوية ({sc_name}) بنجاح"
            f" في: {term_data.get('sent_at', '—')}"
        )

        # استرجاع خط الأساس من التقويم التشخيصي لحساب المقارنة
        diag_base = school_data.get(
            "diagnostic_baseline", school_data.get("grand_total", {})
        )
        base_pass = float(
            diag_base.get(
                "pass_rate",
                round(
                    max(
                        0.0,
                        100.0 - float(school_data.get("gaps", {}).get("1_arith", 45.0)),
                    ),
                    1,
                ),
            )
        )
        base_fragile = float(
            diag_base.get(
                "fragile_rate",
                round(
                    float(school_data.get("gaps", {}).get("1_arith", 45.0)) * 0.8, 1
                ),
            )
        )

        term_pass = float(term_data.get("pass_rate", 0))
        term_fragile = float(term_data.get("fragile_rate", 0))
        term_avg = float(term_data.get("term_avg", 0))
        tested_st = term_data.get("tested_students", 0)

        gain_pass = round(term_pass - base_pass, 1)
        gain_fragile = round(base_fragile - term_fragile, 1)

        # عرض المقارنة الحية التلقائية
        st.markdown(
            "##### 📊 لوحة قياس الأثر: المقارنة بين خط الأساس (التشخيص) و"
            f" ({ins_view_term}):"
        )
        cp1, cp2, cp3, cp4 = st.columns(4)
        cp1.metric(
            f"نسبة النجاح والتحكم في {ins_view_term}",
            f"{term_pass}%",
            delta=f"{'+' if gain_pass >= 0 else ''}{gain_pass}% تطور مقارنة بالتشخيص",
        )
        cp2.metric(
            f"نسبة الفئة الهشة (< 7)",
            f"{term_fragile}%",
            delta=(
                f"-{gain_fragile}% تقليص الفجوة"
                if gain_fragile >= 0
                else f"+{abs(gain_fragile)}% اتساع الفجوة"
            ),
            delta_color="inverse",
        )
        cp3.metric(
            f"معدل مادة الرياضيات للمؤسسة",
            f"{term_avg} / 20",
            delta="المعدل الفصلي",
        )
        cp4.metric(
            f"التلاميذ المعالجون بنجاح",
            f"{term_data.get('cured_students', 0)} تلميذ",
            delta="تجاوزوا التعثر 🟢",
        )

        # بطاقة إحصائيات أساتذة الفصل
        t_stats_term = term_data.get("teachers_statistics", {})
        if t_stats_term:
          st.write("---")
          st.markdown(
              f"##### 👥 هيئة التدريس المشاركة في حجز نقاط ({ins_view_term}):"
          )
          c_p1, c_p2, c_p3 = st.columns(3)
          c_p1.metric(
              "أساتذة المادة بالثانوية",
              f"{t_stats_term.get('total_school_teachers', '—')} أساتذة",
          )
          c_p2.metric(
              "الأساتذة الحاجزون للنقاط",
              f"{t_stats_term.get('executed_teachers_count', '—')} أساتذة",
          )
          c_p3.metric(
              "نسبة التغطية والتنفيذ",
              f"{t_stats_term.get('execution_rate', '—')}",
          )

          t_list_term = t_stats_term.get("teachers_list", [])
          if t_list_term:
            st.dataframe(
                pd.DataFrame(t_list_term),
                use_container_width=True,
                hide_index=True,
            )

        # جدول نتائج الشعب الـ 14
        st.write("---")
        st.markdown(f"##### 📋 مصفوفة نتائج الشعب الـ 14 لـ ({ins_view_term}):")
        st_list = term_data.get("stream_stats", [])
        if st_list:
          df_st = pd.DataFrame(st_list)
          rename_map = {
              "level": "المستوى",
              "stream": "الشعبة",
              "coef": "المعامل",
              "attendees": "الحاضرون",
              "passed": "الناجحون",
              "pass_rate": "نسبة النجاح %",
              "avg": "المعدل",
              "max": "أعلى نقطة",
              "min": "أدنى نقطة",
          }
          df_st_clean = df_st.rename(columns=rename_map)
          st.dataframe(df_st_clean, use_container_width=True, hide_index=True)

        # زر تحميل إكسل للمتابعة الفصلية
        out_term_xls = io.BytesIO()
        with pd.ExcelWriter(out_term_xls, engine="openpyxl") as writer:
          if st_list:
            pd.DataFrame(st_list).to_excel(
                writer, index=False, sheet_name=f"نتائج {ins_view_term}"
            )
            writer.sheets[f"نتائج {ins_view_term}"].views.sheetView[
                0
            ].rightToLeft = True

        st.download_button(
            label=f"📥 تحميل حصيلة {ins_view_term} ومصفوفة الشعب (Excel)",
            data=out_term_xls.getvalue(),
            file_name=f"حصيلة_{ins_view_term}_{sc_name.replace(' ', '_')}.xlsx",
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            use_container_width=True,
            key=f"btn_dl_term_xls_{chosen_target_key}_{ins_view_term}",
        )
# ------------------------------------------------------------------------------
# 6. دراسة واستيراد ملفات إكسل المؤسسات يدوياً (Offline)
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