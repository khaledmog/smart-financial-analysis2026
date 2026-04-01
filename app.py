"""
قوائم مدينتي المالية - 3 شيتات مترابطة
Madinaty Financial Statements Generator - TMG Structure
"""

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


# ====================== ألوان وأنماط ======================
COLORS = {
    "header_bg":    "1F3864",  # أزرق غامق للرؤوس
    "section_bg":   "D6E4F0",  # أزرق فاتح للأقسام الرئيسية
    "total_bg":     "BDD7EE",  # أزرق متوسط للإجماليات
    "white":        "FFFFFF",
    "light_gray":   "F2F2F2",
    "input_font":   "0000FF",  # أزرق = إدخال يدوي
    "formula_font": "000000",  # أسود = معادلة
    "link_font":    "00B050",  # أخضر = رابط بين شيتات
}

THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def style_header(cell, text):
    cell.value = text
    cell.font = Font(bold=True, color=COLORS["white"], name="Arial", size=11)
    cell.fill = PatternFill(start_color=COLORS["header_bg"], end_color=COLORS["header_bg"], fill_type="solid")
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = THIN_BORDER


def style_section(cell):
    cell.font = Font(bold=True, name="Arial", size=10)
    cell.fill = PatternFill(start_color=COLORS["section_bg"], end_color=COLORS["section_bg"], fill_type="solid")
    cell.border = THIN_BORDER


def style_total(cell):
    cell.font = Font(bold=True, name="Arial", size=10)
    cell.fill = PatternFill(start_color=COLORS["total_bg"], end_color=COLORS["total_bg"], fill_type="solid")
    cell.border = THIN_BORDER


def style_input(cell):
    cell.font = Font(color=COLORS["input_font"], name="Arial", size=10)
    cell.border = THIN_BORDER


def style_formula(cell):
    cell.font = Font(color=COLORS["formula_font"], name="Arial", size=10)
    cell.border = THIN_BORDER


def style_link(cell):
    cell.font = Font(color=COLORS["link_font"], name="Arial", size=10, italic=True)
    cell.border = THIN_BORDER


def set_col_widths(ws, widths: dict):
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width


def number_format(cell, fmt="EGP #,##0;(EGP #,##0);-"):
    cell.number_format = fmt


# ====================== شيت 1: الميزانية العمومية ======================
def build_balance_sheet(wb):
    ws = wb.active
    ws.title = "الميزانية العمومية"
    ws.sheet_view.rightToLeft = True

    # العنوان الرئيسي
    ws.merge_cells("A1:E1")
    title = ws["A1"]
    title.value = "الميزانية العمومية — مجموعة مدينتي للتطوير العقاري (TMG)"
    title.font = Font(bold=True, size=14, color=COLORS["white"], name="Arial")
    title.fill = PatternFill(start_color=COLORS["header_bg"], end_color=COLORS["header_bg"], fill_type="solid")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # رؤوس الأعمدة
    headers = ["كود", "البند", "القيمة (جنيه)", "مرجع", "ملاحظات"]
    for col, h in enumerate(headers, 1):
        style_header(ws.cell(row=2, column=col), h)
    ws.row_dimensions[2].height = 20

    # بيانات الميزانية
    # العمود C: القيمة  |  العمود D: مرجع  |  العمود E: ملاحظات
    rows = [
        # (كود, اسم البند, نوع, قيمة/فورمولا, مرجع, ملاحظة)
        # نوع: "section" | "item" | "total" | "link"

        # أصول غير متداولة
        ("1",   "الأصول غير المتداولة",                         "section", "",       "",           ""),
        ("11",  "  الأصول الثابتة (PPE)",                       "section", "",       "",           ""),
        ("111", "    الأراضي",                                   "input",   0,        "",           ""),
        ("112", "    المباني والإنشاءات",                        "input",   0,        "",           ""),
        ("113", "    وسائل النقل",                               "input",   0,        "",           ""),
        ("114", "    الأدوات والمعدات",                          "input",   0,        "",           ""),
        ("115", "    الأثاث والتجهيزات",                         "input",   0,        "",           ""),
        ("11T", "  إجمالي الأصول الثابتة",                       "total",   "=SUM(C5:C9)",  "",    ""),
        ("12",  "  العقارات الاستثمارية",                        "input",   0,        "",           ""),
        ("13",  "  الأصول تحت الإنشاء",                          "input",   0,        "",           "Four Seasons Madinaty + Mamsha Ahl Masr"),
        ("14",  "  الأصول غير الملموسة",                         "input",   0,        "",           ""),
        ("15",  "  حق استخدام الأصول (IFRS 16)",                 "input",   0,        "",           ""),
        ("16",  "  Goodwill",                                    "input",   0,        "",           "Arab Company + Alexandria Real Estate"),
        ("17",  "  استثمارات في شركات زميلة",                    "input",   0,        "",           ""),
        ("18",  "  أصول مالية متاحة للبيع",                      "input",   0,        "",           ""),
        ("19",  "  ودائع وأصول مالية مطفأة التكلفة",             "input",   0,        "",           ""),
        ("1T",  "إجمالي الأصول غير المتداولة",                   "total",   "=C10+SUM(C11:C18)", "", ""),

        # أصول متداولة
        ("2",   "الأصول المتداولة",                              "section", "",       "",           ""),
        ("21",  "  عقارات تحت التطوير",                          "input",   0,        "",           ""),
        ("22",  "  أعمال تحت التنفيذ",                           "input",   0,        "",           ""),
        ("23",  "  المخزون (وحدات سكنية + تجارية + فنادق)",      "input",   0,        "",           ""),
        ("24",  "  المدينون وأوراق القبض",                        "input",   0,        "",           ""),
        ("25",  "  أصول أخرى متداولة",                           "input",   0,        "",           ""),
        ("26",  "  النقدية وما في حكمها",                         "link",    "='التدفقات النقدية'!B17", "التدفقات النقدية!B17", "النقدية في نهاية الفترة"),
        ("2T",  "إجمالي الأصول المتداولة",                       "total",   "=SUM(C20:C25)",  "",    ""),

        ("AT",  "إجمالي الأصول",                                 "total",   "=C17+C26",       "",    "يجب = إجمالي المطلوبات + حقوق الملكية"),

        # الالتزامات غير المتداولة
        ("4",   "الالتزامات غير المتداولة",                      "section", "",       "",           ""),
        ("41",  "  القروض والتسهيلات طويلة الأجل",               "input",   0,        "",           ""),
        ("42",  "  التزامات أيجارية طويلة الأجل",                 "input",   0,        "",           ""),
        ("43",  "  التزامات أخرى غير متداولة",                    "input",   0,        "",           ""),
        ("4T",  "إجمالي الالتزامات غير المتداولة",               "total",   "=SUM(C30:C32)",  "",    ""),

        # الالتزامات المتداولة
        ("5",   "الالتزامات المتداولة",                           "section", "",       "",           ""),
        ("51",  "  الموردون والمقاولون وأوراق الدفع",             "input",   0,        "",           ""),
        ("52",  "  مقدمات العملاء",                               "input",   0,        "",           "مدينتي + مشاريع أخرى"),
        ("53",  "  قروض قصيرة الأجل",                             "input",   0,        "",           ""),
        ("54",  "  التزامات أخرى متداولة",                        "input",   0,        "",           ""),
        ("5T",  "إجمالي الالتزامات المتداولة",                    "total",   "=SUM(C36:C39)",  "",    ""),

        ("LT",  "إجمالي الالتزامات",                              "total",   "=C33+C40",       "",    ""),

        # حقوق الملكية
        ("7",   "حقوق الملكية",                                   "section", "",       "",           ""),
        ("71",  "  رأس المال المصدر والمدفوع",                    "input",   0,        "",           ""),
        ("72",  "  الاحتياطي القانوني",                           "input",   0,        "",           ""),
        ("73",  "  الاحتياطي العام",                               "input",   0,        "",           ""),
        ("74",  "  الأرباح المحتجزة",                              "link",    "='قائمة الدخل'!B16", "قائمة الدخل!B16", "= صافي ربح قائمة الدخل"),
        ("75",  "  مصالح غير مسيطرة (NCI)",                       "input",   0,        "",           ""),
        ("ET",  "إجمالي حقوق الملكية",                            "total",   "=SUM(C44:C48)",  "",    ""),

        ("TL",  "إجمالي المطلوبات + حقوق الملكية",               "total",   "=C41+C49",       "",    "يجب = إجمالي الأصول ✓"),
    ]

    for i, (code, name, row_type, value, ref, note) in enumerate(rows, 3):
        ws.cell(row=i, column=1, value=code).border = THIN_BORDER
        ws.cell(row=i, column=1).font = Font(name="Arial", size=9, color="808080")
        ws.cell(row=i, column=1).alignment = Alignment(horizontal="center")

        name_cell = ws.cell(row=i, column=2, value=name)
        name_cell.alignment = Alignment(horizontal="right")

        val_cell = ws.cell(row=i, column=3, value=value if value != "" else None)
        val_cell.alignment = Alignment(horizontal="right")

        ws.cell(row=i, column=4, value=ref).font = Font(name="Arial", size=9, color="808080")
        ws.cell(row=i, column=5, value=note).font = Font(name="Arial", size=9, color="808080")

        if row_type == "section":
            style_section(name_cell)
        elif row_type == "total":
            style_total(name_cell)
            style_total(val_cell)
            if value:
                style_formula(val_cell)
        elif row_type == "input":
            style_input(val_cell)
            if isinstance(value, (int, float)):
                number_format(val_cell)
        elif row_type == "link":
            style_link(val_cell)

    set_col_widths(ws, {"A": 8, "B": 42, "C": 22, "D": 22, "E": 38})

    # تجميد الرؤوس
    ws.freeze_panes = "A3"


# ====================== شيت 2: قائمة الدخل ======================
def build_income_statement(wb):
    ws = wb.create_sheet("قائمة الدخل")
    ws.sheet_view.rightToLeft = True

    ws.merge_cells("A1:D1")
    title = ws["A1"]
    title.value = "قائمة الدخل الشامل — مجموعة مدينتي (TMG)"
    title.font = Font(bold=True, size=14, color=COLORS["white"], name="Arial")
    title.fill = PatternFill(start_color=COLORS["header_bg"], end_color=COLORS["header_bg"], fill_type="solid")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    for col, h in enumerate(["البند", "القيمة (جنيه)", "% من الإيرادات", "ملاحظات"], 1):
        style_header(ws.cell(row=2, column=col), h)

    rows = [
        # (اسم البند, نوع, قيمة, % فورمولا, ملاحظة)
        ("الإيرادات",                                    "section", "",                  "",                   ""),
        ("  إيرادات بيع الوحدات السكنية",                "input",   0,                   "=IF(B$6>0,B3/B$6,0)", ""),
        ("  إيرادات بيع الوحدات التجارية",               "input",   0,                   "=IF(B$6>0,B4/B$6,0)", ""),
        ("  إيرادات تشغيل الفنادق والمرافق",             "input",   0,                   "=IF(B$6>0,B5/B$6,0)", ""),
        ("إجمالي الإيرادات",                             "total",   "=SUM(B3:B5)",         "100.0%",             ""),
        ("",                                             "blank",   "",                  "",                   ""),
        ("تكلفة الإيرادات",                              "section", "",                  "",                   ""),
        ("  تكلفة بيع الوحدات",                          "input",   0,                   "=IF(B$6>0,B8/B$6,0)", ""),
        ("  تكلفة تشغيل الفنادق والمرافق",               "input",   0,                   "=IF(B$6>0,B9/B$6,0)", ""),
        ("إجمالي تكلفة الإيرادات",                       "total",   "=SUM(B8:B9)",         "=IF(B$6>0,B10/B$6,0)", ""),
        ("",                                             "blank",   "",                  "",                   ""),
        ("مجمل الربح (Gross Profit)",                    "total",   "=B6-B10",            "=IF(B$6>0,B12/B$6,0)", ""),
        ("",                                             "blank",   "",                  "",                   ""),
        ("إيرادات أخرى",                                 "input",   0,                   "=IF(B$6>0,B14/B$6,0)", "فوائد + بيع أصول"),
        ("مصروفات بيع وتسويق",                           "input",   0,                   "=IF(B$6>0,B15/B$6,0)", ""),
        ("مصروفات عمومية وإدارية",                        "input",   0,                   "=IF(B$6>0,B16/B$6,0)", ""),
        ("مصروفات تمويلية — صافي",                        "input",   0,                   "=IF(B$6>0,B17/B$6,0)", "فوائد قروض - فوائد ودائع"),
        ("",                                             "blank",   "",                  "",                   ""),
        ("الربح قبل الضريبة (EBT)",                      "total",   "=B12+B14-B15-B16-B17", "=IF(B$6>0,B19/B$6,0)", ""),
        ("ضريبة الدخل",                                  "input",   0,                   "=IF(B$6>0,B20/B$6,0)", ""),
        ("",                                             "blank",   "",                  "",                   ""),
        ("صافي الربح للفترة",                             "total",   "=B19-B20",           "=IF(B$6>0,B22/B$6,0)", ""),
        ("",                                             "blank",   "",                  "",                   ""),
        ("توزيع صافي الربح:",                             "section", "",                  "",                   ""),
        ("  المخصص لمالكي الشركة الأم",                  "formula", "=B22*0.85",          "",                   "عدّل النسبة حسب هيكل الملكية"),
        ("  المخصص للمصالح غير المسيطرة (NCI)",           "formula", "=B22*0.15",          "",                   ""),
        ("التحقق: مجموع التوزيع",                         "total",   "=B25+B26",           "",                   "يجب = صافي الربح"),
    ]

    for i, (name, row_type, value, pct, note) in enumerate(rows, 3):
        if row_type == "blank":
            ws.row_dimensions[i].height = 6
            continue

        name_cell = ws.cell(row=i, column=1, value=name)
        name_cell.alignment = Alignment(horizontal="right")

        val_cell = ws.cell(row=i, column=2, value=value if value != "" else None)
        val_cell.alignment = Alignment(horizontal="right")
        if isinstance(value, (int, float)):
            number_format(val_cell)

        pct_cell = ws.cell(row=i, column=3, value=pct if pct != "" else None)
        pct_cell.alignment = Alignment(horizontal="right")
        if pct and pct != "100.0%":
            pct_cell.number_format = "0.0%;(0.0%);-"

        ws.cell(row=i, column=4, value=note).font = Font(name="Arial", size=9, color="808080")

        if row_type == "section":
            style_section(name_cell)
        elif row_type == "total":
            style_total(name_cell)
            style_total(val_cell)
            style_total(pct_cell)
            if isinstance(value, str):
                style_formula(val_cell)
        elif row_type == "input":
            style_input(val_cell)
        elif row_type == "formula":
            style_formula(val_cell)

        name_cell.border = THIN_BORDER
        val_cell.border = THIN_BORDER
        pct_cell.border = THIN_BORDER

    set_col_widths(ws, {"A": 42, "B": 22, "C": 18, "D": 32})
    ws.freeze_panes = "A3"


# ====================== شيت 3: قائمة التدفقات النقدية ======================
def build_cash_flow(wb):
    ws = wb.create_sheet("التدفقات النقدية")
    ws.sheet_view.rightToLeft = True

    ws.merge_cells("A1:C1")
    title = ws["A1"]
    title.value = "قائمة التدفقات النقدية — الطريقة غير المباشرة"
    title.font = Font(bold=True, size=14, color=COLORS["white"], name="Arial")
    title.fill = PatternFill(start_color=COLORS["header_bg"], end_color=COLORS["header_bg"], fill_type="solid")
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    for col, h in enumerate(["البند", "القيمة (جنيه)", "ملاحظات"], 1):
        style_header(ws.cell(row=2, column=col), h)

    rows = [
        # (اسم البند, نوع, قيمة, ملاحظة)
        ("أولاً: التدفقات من الأنشطة التشغيلية",           "section", "",                          ""),
        ("  الربح قبل الضريبة",                            "link",    "='قائمة الدخل'!B19",         "مربوط بقائمة الدخل"),
        ("  إضافة: إهلاك وإطفاء",                          "input",   0,                            ""),
        ("  إضافة: خسائر انخفاض قيمة",                     "input",   0,                            ""),
        ("  تغير في عقارات تحت التطوير",                   "input",   0,                            "زيادة = سالب"),
        ("  تغير في المدينون وأوراق القبض",                 "input",   0,                            ""),
        ("  تغير في مقدمات العملاء",                        "input",   0,                            "زيادة = موجب"),
        ("  تغير في الموردون والمقاولون",                   "input",   0,                            ""),
        ("  ضريبة دخل مدفوعة",                              "input",   0,                            "عادةً سالب"),
        ("صافي التدفق التشغيلي",                            "total",   "=SUM(B3:B11)",               ""),
        ("",                                               "blank",   "",                           ""),
        ("ثانياً: التدفقات من الأنشطة الاستثمارية",         "section", "",                          ""),
        ("  مشتريات أصول ثابتة وأصول تحت الإنشاء",         "input",   0,                            "سالب عادةً"),
        ("  متحصلات بيع أصول",                              "input",   0,                            ""),
        ("  مشتريات استثمارات مالية",                       "input",   0,                            ""),
        ("  ودائع زمنية (صافي)",                            "input",   0,                            ""),
        ("صافي التدفق الاستثماري",                          "total",   "=SUM(B13:B16)",              ""),
        ("",                                               "blank",   "",                           ""),
        ("ثالثاً: التدفقات من الأنشطة التمويلية",           "section", "",                          ""),
        ("  متحصلات قروض جديدة",                            "input",   0,                            ""),
        ("  سداد قروض",                                     "input",   0,                            "سالب"),
        ("  توزيعات أرباح مدفوعة",                          "input",   0,                            "سالب"),
        ("  متحصلات زيادة رأس المال",                       "input",   0,                            ""),
        ("صافي التدفق التمويلي",                            "total",   "=SUM(B19:B22)",              ""),
        ("",                                               "blank",   "",                           ""),
        ("صافي التغير في النقدية",                          "total",   "=B12+B17+B23",               ""),
        ("النقدية في بداية الفترة",                         "input",   0,                            "من الميزانية السابقة"),
        ("النقدية في نهاية الفترة",                         "total",   "=B25+B26",                   "تُغذي الميزانية العمومية ✓"),
    ]

    for i, (name, row_type, value, note) in enumerate(rows, 3):
        if row_type == "blank":
            ws.row_dimensions[i].height = 6
            continue

        name_cell = ws.cell(row=i, column=1, value=name)
        name_cell.alignment = Alignment(horizontal="right")
        name_cell.border = THIN_BORDER

        val_cell = ws.cell(row=i, column=2, value=value if value != "" else None)
        val_cell.alignment = Alignment(horizontal="right")
        val_cell.border = THIN_BORDER
        if isinstance(value, (int, float)):
            number_format(val_cell)

        note_cell = ws.cell(row=i, column=3, value=note)
        note_cell.font = Font(name="Arial", size=9, color="808080")
        note_cell.border = THIN_BORDER

        if row_type == "section":
            style_section(name_cell)
        elif row_type == "total":
            style_total(name_cell)
            style_total(val_cell)
            if isinstance(value, str):
                style_formula(val_cell)
        elif row_type == "input":
            style_input(val_cell)
        elif row_type == "link":
            style_link(val_cell)

    set_col_widths(ws, {"A": 45, "B": 22, "C": 35})
    ws.freeze_panes = "A3"


# ====================== شيت 4: دليل الألوان ======================
def build_legend(wb):
    ws = wb.create_sheet("دليل الاستخدام")
    ws.sheet_view.rightToLeft = True

    ws.merge_cells("A1:C1")
    ws["A1"].value = "دليل الألوان والاستخدام"
    ws["A1"].font = Font(bold=True, size=13, color=COLORS["white"], name="Arial")
    ws["A1"].fill = PatternFill(start_color=COLORS["header_bg"], end_color=COLORS["header_bg"], fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="center")

    legend_items = [
        ("اللون", "النوع", "الوصف"),
        ("أزرق (خط)", "إدخال يدوي", "أدخل القيمة الفعلية من التقارير المالية"),
        ("أسود (خط)", "معادلة", "محسوب تلقائياً — لا تعدّل"),
        ("أخضر (خط)", "رابط بين شيتات", "يجلب البيانات من شيت آخر تلقائياً"),
        ("خلفية زرقاء فاتحة", "قسم رئيسي", "عنوان قسم"),
        ("خلفية زرقاء متوسطة", "إجمالي", "مجموع محسوب"),
    ]

    for i, (col1, col2, col3) in enumerate(legend_items, 2):
        ws.cell(row=i, column=1, value=col1).font = Font(name="Arial", size=10)
        ws.cell(row=i, column=2, value=col2).font = Font(name="Arial", size=10, bold=(i == 2))
        ws.cell(row=i, column=3, value=col3).font = Font(name="Arial", size=10)
        for col in range(1, 4):
            ws.cell(row=i, column=col).border = THIN_BORDER
            ws.cell(row=i, column=col).alignment = Alignment(horizontal="right")
        if i == 2:
            style_header(ws.cell(row=i, column=1), col1)
            style_header(ws.cell(row=i, column=2), col2)
            style_header(ws.cell(row=i, column=3), col3)

    ws.append([])
    note_row = ws.max_row + 1
    ws.cell(row=note_row, column=1,
            value="تسلسل الإدخال: 1) قائمة الدخل → 2) التدفقات النقدية → 3) الميزانية العمومية")
    ws.cell(row=note_row, column=1).font = Font(bold=True, color="C00000", name="Arial")
    ws.merge_cells(f"A{note_row}:C{note_row}")

    set_col_widths(ws, {"A": 25, "B": 25, "C": 45})


# ====================== الدالة الرئيسية ======================
def create_financial_statements_excel(filename="قوائم_مدينتي_المالية.xlsx"):
    wb = Workbook()
    build_balance_sheet(wb)
    build_income_statement(wb)
    build_cash_flow(wb)
    build_legend(wb)

    # ترتيب الشيتات: الميزانية أولاً
    wb.move_sheet("الميزانية العمومية", offset=0)

    wb.save(filename)
    print(f"✅ تم إنشاء: {filename}")
    print("   📊 4 شيتات: الميزانية | قائمة الدخل | التدفقات النقدية | دليل الاستخدام")
    print("   🔗 روابط حية بين الشيتات")
    print("   🎨 كود ألوان محاسبي احترافي (أزرق=إدخال / أسود=معادلة / أخضر=رابط)")
    print("   📝 تسلسل الإدخال: قائمة الدخل → التدفقات → الميزانية")


if __name__ == "__main__":
    create_financial_statements_excel()
