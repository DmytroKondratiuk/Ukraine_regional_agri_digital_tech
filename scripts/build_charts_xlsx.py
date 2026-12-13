# -*- coding: utf-8 -*-
"""Step 3. Excel workbook: official inputs, every derived indicator as a live Excel formula, and the figures.

Input:  data/source/*.csv and data/results/ (the order of the oblasts and what Excel cannot compute: clusters,
        Mann-Whitney and Wilcoxon tests, partial correlations, Benjamini-Hochberg q-values)
Output: excel/regional_digital_tech_workbook.xlsx (English) and regional_digital_tech_workbook.uk.xlsx (Ukrainian)

    python scripts/build_charts_xlsx.py                # both languages
    python scripts/build_charts_xlsx.py --lang en      # or --lang uk

Blue font: official values and parameters; black: formulas; grey italics: values computed in Python.
The formulas mirror compute_regional.py; scripts/check_xlsx.py verifies that they give the same numbers.
Figures 1 and 3 of the paper are native Excel charts on the sheets Fig1 and Fig3. Figure 2 (heatmap) is a table with
a colour scale on the sheet Fig2_LQ; its image for the paper is drawn by compute_regional.py.
All texts are written in the code in Ukrainian and passed through tr(), which returns them unchanged for the Ukrainian
workbook and looks them up in translations.py for the English one.
"""
import json
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import Reference, ScatterChart, Series
from openpyxl.chart.label import DataLabel, DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.legend import Legend
from openpyxl.chart.marker import DataPoint, Marker
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText, Text
from openpyxl.chart.title import Title
from openpyxl.descriptors import Typed
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as DrawingFont, Paragraph, ParagraphProperties, RegularTextRun
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col_letter
from openpyxl.workbook.properties import CalcProperties

from translations import WORKBOOK_NAME, languages_from_args, translator

HERE = Path(__file__).resolve().parent
SOURCE_DIR = HERE.parent / "data" / "source"
RESULTS_DIR = HERE.parent / "data" / "results"
WORKBOOK_DIR = HERE.parent / "excel"
FONT = "Times New Roman"

TECH = ["ROBOTICS", "MAC_ROB_PPP", "BAND_SPRAY_PPP", "VAR_RATE_TECH", "PREC_MON_CROPS", "SOIL_ANALYSIS",
        "MON_ANIMALS", "AUTO_FEED_SYS", "AUTO_REG_CLIMATE", "MILK_ROBOTS"]
TECH_UK = ["Робототехніка для точного землеробства", "Роботи для засобів захисту рослин", "Стрічкове внесення ЗЗР",
           "Технологія змінних норм", "Моніторинг посівів", "Аналіз ґрунту", "Моніторинг здоров'я тварин",
           "Автоматичне годування", "Регулювання мікроклімату", "Доїльні роботи"]
N_CROP_TECH = 6                          # the first six technologies are crop technologies
SIZE = ["HA_5", "HA_5_10", "HA_10", "HA_10_20", "HA_20_50", "HA_50_100", "HA_100_500", "HA_500_1000",
        "HA_1000_5000", "HA_5000"]
SIZE_UK = ["< 5 га", "5–10 га", "до 10 га (перекривна група)", "10–20 га", "20–50 га", "50–100 га", "100–500 га",
           "500–1000 га", "1000–5000 га", "> 5000 га"]
CLUSTER_NAME = {1: "Кластер 1: тваринницько-прецизійне ядро", 2: "Кластер 2: змішаний профіль",
                3: "Кластер 3: степовий пояс, низькі частки"}
# marker colour and shape of each cluster in Figure 1
CLUSTER_STYLE = {1: ("1F4E79", "square"), 2: ("6FA8DC", "circle"), 3: ("C55A11", "triangle")}

# ------------------------------------------------------------------ data
tech_counts = pd.read_csv(SOURCE_DIR / "tech_counts_2025.csv")
land_by_size = pd.read_csv(SOURCE_DIR / "enterprises_with_land_by_size_2025.csv")
machinery = pd.read_csv(SOURCE_DIR / "machinery_end_2025.csv")
labour_productivity = pd.read_csv(SOURCE_DIR / "labour_productivity_2020_2025.csv")
capital_investment = pd.read_csv(SOURCE_DIR / "capital_investments_nace01_2018_2025.csv")
security = pd.read_csv(SOURCE_DIR / "regions_security.csv").set_index("region_uk")
clusters = pd.read_csv(RESULTS_DIR / "clusters.csv", index_col=0)
results = json.loads((RESULTS_DIR / "results.json").read_text(encoding="utf-8"))
table1 = pd.read_csv(RESULTS_DIR / "table1_shares_by_oblast.csv", index_col=0)

OBLASTS = list(table1.index)             # 23 oblasts in the order of the Python calculation
EXTRA_REGIONS = ["Київ", "Луганська"]    # only for the residual to the national total
FIRST_ROW = 5                            # first data row (on the sheets Рис1-Рис3 the data start in row 2)
LAST_ROW = FIRST_ROW + len(OBLASTS) - 1  # last row of the 23 oblasts (27)
TOTAL_ROW = LAST_ROW + 1                 # row "23 oblasts combined"
ROW_OF = {oblast: FIRST_ROW + i for i, oblast in enumerate(OBLASTS)}

# ------------------------------------------------------------------ styles
FONT_INPUT = Font(name=FONT, size=11, color="0000FF")
FONT_FORMULA = Font(name=FONT, size=11)
FONT_PYTHON = Font(name=FONT, size=11, italic=True, color="7F7F7F")
FONT_HEADER = Font(name=FONT, size=11, bold=True)
FONT_TITLE = Font(name=FONT, size=13, bold=True)
FONT_NOTE = Font(name=FONT, size=10, italic=True)
FONT_REFERENCE = Font(name=FONT, size=9, color="808080")
THIN_SIDE = Side(style="thin", color="BFBFBF")
BORDER_BOX = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
FILL_HEADER = PatternFill("solid", fgColor="D9E1F2")
FILL_TOTAL = PatternFill("solid", fgColor="F2F2F2")
LQ_COLOR_SCALE = dict(start_type="num", start_value=0, start_color="F7FBFF",
                      mid_type="num", mid_value=1, mid_color="9ECAE1",
                      end_type="num", end_value=3, end_color="08306B")


def sheet_ref(sheet):
    """Prefix for a reference to another sheet in a formula: 'Name'!"""
    return f"'{sheet.title}'!"


def write_cell(sheet, row, column, value, font=FONT_FORMULA, number_format=None, fill=None):
    target = sheet.cell(row, column, value)
    target.font, target.border = font, BORDER_BOX
    if number_format:
        target.number_format = number_format
    if fill:
        target.fill = fill
    return target


def write_header(sheet, row, labels, start=1, height=48):
    for column, label in enumerate(labels, start):
        target = sheet.cell(row, column, label)
        target.font, target.fill, target.border = FONT_HEADER, FILL_HEADER, BORDER_BOX
        target.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    sheet.row_dimensions[row].height = height


def write_title(sheet, text, note=None):
    sheet.cell(1, 1, text).font = FONT_TITLE
    if note:
        sheet.cell(2, 1, note).font = FONT_NOTE
    sheet.column_dimensions["A"].width = 22


def to_number(value):
    return None if pd.isna(value) else float(value)


def flag_or_none(flag):
    return None if pd.isna(flag) else flag


# ================================================================== figures: helper functions


CHART_NAVY = "1F4E79"
CHART_GREY = "808080"


def chart_font(size_pt, bold=False):
    """Text properties of a chart: Times New Roman of the given size."""
    props = CharacterProperties(latin=DrawingFont(typeface=FONT), sz=int(size_pt * 100), b=bold,
                                solidFill="000000")
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=props), endParaRPr=props)])


def axis_title(text, size_pt=11):
    """Axis title: Times New Roman, regular weight."""
    props = CharacterProperties(latin=DrawingFont(typeface=FONT), sz=int(size_pt * 100), b=False,
                                solidFill="000000")
    paragraph = Paragraph(pPr=ParagraphProperties(defRPr=props), r=[RegularTextRun(rPr=props, t=text)])
    return Title(tx=Text(rich=RichText(p=[paragraph])), overlay=False)


def style_chart(chart, x_title, y_title, x_axis, y_axis, x_format="0.0", y_format="0.0"):
    """Common look of Figures 1 and 3: no title, gridlines or frame, only the left and bottom axes.

    x_axis, y_axis: (minimum, maximum, tick step).
    """
    chart.title = None
    chart.style = 13
    chart.roundedCorners = False
    chart.width, chart.height = 19, 13.2                     # cm (7.5 x 5.2 inches)
    chart.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    chart.plot_area.graphicalProperties = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    for axis, title, (minimum, maximum, step), number_format in (
            (chart.x_axis, x_title, x_axis, x_format), (chart.y_axis, y_title, y_axis, y_format)):
        axis.title = axis_title(title)
        axis.delete = False
        axis.majorGridlines = None
        axis.scaling.min, axis.scaling.max, axis.majorUnit = minimum, maximum, step
        axis.number_format = number_format
        axis.majorTickMark = "out"
        axis.txPr = chart_font(10)
        axis.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill="000000", w=9525))


class TextDataLabel(DataLabel):
    """Data label with arbitrary text: the standard openpyxl DataLabel has no tx element."""
    tagname = "dLbl"
    tx = Typed(expected_type=Text, allow_none=True)
    # openpyxl collects fields only from the body of the class itself, so the inherited ones are declared again
    for _name in DataLabel.__elements__:
        locals()[_name] = getattr(DataLabel, _name)
    del _name
    __elements__ = ("idx", "tx") + DataLabel.__elements__[1:]

    def __init__(self, idx=0, tx=None, **kwargs):
        super().__init__(idx=idx, **kwargs)
        self.tx = tx


def point_label(idx, text, position):
    """Label of point idx (counted from 0 within the series): oblast name, 8 pt."""
    props = CharacterProperties(latin=DrawingFont(typeface=FONT), sz=800, b=False, solidFill="000000")
    paragraph = Paragraph(pPr=ParagraphProperties(defRPr=props), r=[RegularTextRun(rPr=props, t=text)])
    return TextDataLabel(idx=idx, tx=Text(rich=RichText(p=[paragraph])), dLblPos=position, showLegendKey=False,
                         showVal=True, showCatName=False, showSerName=False, showPercent=False, showBubbleSize=False)


def group_series(sheet, first_row, last_row, x_column, y_column, legend_label, color, shape, label_positions,
                 filled=True, n_line_points=0):
    """One group of oblasts (rows first_row..last_row) = one chart series: markers, oblast labels, legend entry.

    label_positions: where the label stands relative to the point ("r", "l", "t", "b"; default "r"). Chosen by hand to
    reduce overlaps; the rest can be moved with the mouse in Excel (until the workbook is generated again).
    filled: False = hollow marker (white with a coloured outline).
    n_line_points: how many rows right after last_row hold the ends of the dashed LQ = 1 lines (two per line).
    The lines are part of this series, not separate series, because Excel for Mac ignores hidden legend entries
    (legendEntry/delete) and would show them in the legend.
    """
    last_point_row = last_row + n_line_points
    series = Series(Reference(sheet, min_col=y_column, min_row=first_row, max_row=last_point_row),
                    Reference(sheet, min_col=x_column, min_row=first_row, max_row=last_point_row), title=legend_label)
    series.smooth = False                                    # otherwise Excel bends the dashed lines
    series.marker = Marker(symbol=shape, size=8)
    series.marker.graphicalProperties = GraphicalProperties(solidFill=color if filled else "FFFFFF")
    series.marker.graphicalProperties.line.solidFill = color
    series.marker.graphicalProperties.line.width = 15875     # 1.25 pt
    series.graphicalProperties = GraphicalProperties()
    series.graphicalProperties.line.noFill = True
    oblasts = [sheet.cell(row, 1).value for row in range(first_row, last_row + 1)]
    series.dLbls = DataLabelList(
        dLbl=[point_label(i, oblast, label_positions.get(oblast, "r")) for i, oblast in enumerate(oblasts)],
        showLegendKey=False, showVal=False, showCatName=False, showSerName=False, showPercent=False,
        showBubbleSize=False)
    for i in range(n_line_points):                           # the segment leads to the second point of each pair
        line = LineProperties(solidFill=CHART_GREY, prstDash="dash", w=9525) if i % 2 else LineProperties(noFill=True)
        series.dPt.append(DataPoint(idx=len(oblasts) + i, marker=Marker(symbol="none"),
                                    spPr=GraphicalProperties(ln=line)))
    return series


def add_legend(chart, x, y, width, height):
    """Legend inside the plot area: one entry per marker group."""
    chart.legend = Legend()
    chart.legend.overlay = True
    chart.legend.layout = Layout(manualLayout=ManualLayout(xMode="edge", yMode="edge", x=x, y=y, w=width, h=height))
    chart.legend.txPr = chart_font(11)


def write_reference_points(sheet, first_row, points):
    """Ends of the dashed LQ = 1 lines: rows (name, x, y) right below the oblasts, as they belong to the last group's range."""
    for offset, (label, x_value, y_value) in enumerate(points):
        sheet.cell(first_row + offset, 1, label).font = FONT_REFERENCE
        sheet.cell(first_row + offset, 2, x_value).font = FONT_REFERENCE
        sheet.cell(first_row + offset, 3, y_value).font = FONT_REFERENCE


def lookup_formula(source_sheet, column_letter, row):
    """Value from source_sheet for the oblast named in column A of the given row."""
    return (f"=INDEX({source_sheet}${column_letter}${FIRST_ROW}:${column_letter}${LAST_ROW},"
            f"MATCH($A{row},{source_sheet}$A${FIRST_ROW}:$A${LAST_ROW},0))")


NOTE_ROW = 30                  # row of the note below the chart (sheets Рис1 and Рис3)

# Position of the oblast labels (r: right, l: left, t: above the point, b: below the point)
FIG1_LABEL_POSITION = {"Чернівецька": "t", "Житомирська": "b", "Черкаська": "l", "Закарпатська": "t",
                       "Волинська": "l", "Сумська": "l", "Вінницька": "l", "Хмельницька": "b",
                       "Полтавська": "t", "Запорізька": "l", "Миколаївська": "b", "Дніпропетровська": "b"}
FIG3_LABEL_POSITION = {"Чернігівська": "t", "Херсонська": "l", "Івано-Франківська": "b", "Одеська": "t",
                       "Житомирська": "b", "Черкаська": "t", "Кіровоградська": "t", "Дніпропетровська": "l",
                       "Миколаївська": "b"}


def build_workbook(language):
    """Build and save the workbook in one language ("en" or "uk"); data, formulas and layout are the same in both."""
    tr = translator(language)
    tech_labels, size_labels = [tr(label) for label in TECH_UK], [tr(label) for label in SIZE_UK]
    fig1_label_position = {tr(oblast): position for oblast, position in FIG1_LABEL_POSITION.items()}
    fig3_label_position = {tr(oblast): position for oblast, position in FIG3_LABEL_POSITION.items()}
    wb = Workbook()
    wb.calculation = CalcProperties(fullCalcOnLoad=True)

    # ================================================================== sheet Параметри (parameters)
    ws_params = wb.active
    ws_params.title = tr("Параметри")
    write_title(ws_params, tr("Параметри розрахунку"),
                tr("Синім – значення, які можна змінювати; формули на інших аркушах посилаються на ці клітинки."))
    write_cell(ws_params, 4, 1, tr("Підстановка для прихованої («c») групи площі при оцінці знаменника Закарпатської області"),
               FONT_HEADER)
    write_cell(ws_params, 4, 2, 2, FONT_INPUT)
    ws_params.column_dimensions["A"].width = 90
    PARAM_CONFIDENTIAL = f"{sheet_ref(ws_params)}$B$4"

    # ================================================================== sheets Вх_користувачі / Вх_фермерські (input: users, all enterprises / private farms)
    FLAG_COLUMN_OFFSET = 11   # the "c" flags are 11 columns to the right of the values (B..K -> M..V)

    def users_input_sheet(name, farm_type, note):
        """Derzhstat input data: number of users by oblast and technology, with the "c" flags."""
        sheet = wb.create_sheet(name)
        write_title(sheet, note, tr("Держстат, DF_AGR_MACHINERY_AVAILABILITY, IFS_MAC_EQU_TEX_NR, 2025. "
                                 "Порожня клітинка з прапорцем «c» – значення приховано (конфіденційно)."))
        write_header(sheet, 4, [tr("Область")] + tech_labels + [""] + [tr("Прапорець: {}").format(label) for label in tech_labels])
        farm_rows = tech_counts[tech_counts.farm_type_code == farm_type]
        regions = OBLASTS + EXTRA_REGIONS
        for position, region in enumerate(regions):
            row = FIRST_ROW + position
            write_cell(sheet, row, 1, tr(region), FONT_HEADER)
            for tech_pos, tech in enumerate(TECH):
                match = farm_rows[(farm_rows.region_label_uk == region) & (farm_rows.technology_code == tech)]
                value = to_number(match.value.iloc[0]) if len(match) else None
                flag = match.obs_flag.iloc[0] if len(match) and not pd.isna(match.obs_flag.iloc[0]) else None
                write_cell(sheet, row, 2 + tech_pos, None if flag == "c" else value, FONT_INPUT, "0")
                write_cell(sheet, row, 2 + FLAG_COLUMN_OFFSET + tech_pos, flag, FONT_INPUT)
        last_region_row = FIRST_ROW + len(regions) - 1                                   # 29
        national_row, residual_row, hidden_count_row = last_region_row + 2, last_region_row + 3, last_region_row + 4
        write_cell(sheet, national_row, 1, tr("Україна (національне значення)"), FONT_HEADER, fill=FILL_TOTAL)
        write_cell(sheet, residual_row, 1, tr("Залишок = Україна − сума розкритих обласних"), FONT_HEADER, fill=FILL_TOTAL)
        write_cell(sheet, hidden_count_row, 1, tr("Кількість прихованих «c»"), FONT_HEADER, fill=FILL_TOTAL)
        national = farm_rows[farm_rows.region_level == "national"].set_index("technology_code").value
        for tech_pos, tech in enumerate(TECH):
            value_col = col_letter(2 + tech_pos)
            flag_col = col_letter(2 + FLAG_COLUMN_OFFSET + tech_pos)
            write_cell(sheet, national_row, 2 + tech_pos, float(national[tech]), FONT_INPUT, "0", FILL_TOTAL)
            write_cell(sheet, residual_row, 2 + tech_pos,
                       f"={value_col}{national_row}-SUM({value_col}{FIRST_ROW}:{value_col}{last_region_row})",
                       FONT_FORMULA, "0", FILL_TOTAL)
            write_cell(sheet, hidden_count_row, 2 + tech_pos,
                       f'=COUNTIF({flag_col}{FIRST_ROW}:{flag_col}{last_region_row},"c")', FONT_FORMULA, "0", FILL_TOTAL)
        sheet.cell(hidden_count_row + 2, 1, tr("Київ і Луганська область входять лише в залишок "
                                            "(у 23 області не включено: немає знаменника / даних).")).font = FONT_NOTE
        for column in range(2, 24):
            sheet.column_dimensions[col_letter(column)].width = 12
        sheet.freeze_panes = "B5"
        return sheet, residual_row, hidden_count_row

    ws_users_in, USERS_RESIDUAL_ROW, USERS_HIDDEN_ROW = users_input_sheet(
        tr("Вх_користувачі"), "ENTERPRISES",
        tr("Кількість підприємств (включно з фермерськими), що використовують технологію, од."))
    ws_farms_in, FARMS_RESIDUAL_ROW, FARMS_HIDDEN_ROW = users_input_sheet(
        tr("Вх_фермерські"), "PRIVATE", tr("Кількість фермерських господарств, що використовують технологію, од."))

    # ================================================================== sheet Вх_знаменники (input: denominators)
    ws_land_in = wb.create_sheet(tr("Вх_знаменники"))
    write_title(ws_land_in, tr("Підприємства, що мали с.-г. угіддя, 2025, од."),
                tr("Держстат, DF_AREA_HARVESTS_CROP_YIELD_A, NMBR_ENTERPRISE, LAND_AGRI. "
                "Група «до 10 га» перекриває «< 5 га» і «5–10 га» – у сумах не використовується."))
    write_header(ws_land_in, 4, [tr("Область"), tr("Підприємства, усього"), tr("Прапорець")] + size_labels
                 + [tr("Прапорець: {}").format(label) for label in size_labels] + [tr("Фермерські господарства, усього"), tr("Прапорець")])
    land_enterprises = land_by_size[land_by_size.farm_type_code == "ENTERPRISES"]
    land_farms = land_by_size[land_by_size.farm_type_code == "PRIVATE"]
    for oblast in OBLASTS:
        row = ROW_OF[oblast]
        write_cell(ws_land_in, row, 1, tr(oblast), FONT_HEADER)
        size_groups = land_enterprises[land_enterprises.region_uk == oblast].set_index("size_area")
        total_flag = size_groups.loc["_T", "obs_flag"]
        write_cell(ws_land_in, row, 2, None if total_flag == "c" else to_number(size_groups.loc["_T", "value"]),
                   FONT_INPUT, "0")
        write_cell(ws_land_in, row, 3, flag_or_none(total_flag), FONT_INPUT)
        for size_pos, size in enumerate(SIZE):
            flag = size_groups.loc[size, "obs_flag"] if size in size_groups.index else None
            value = to_number(size_groups.loc[size, "value"]) if size in size_groups.index else None
            write_cell(ws_land_in, row, 4 + size_pos, None if flag == "c" else value, FONT_INPUT, "0")
            write_cell(ws_land_in, row, 14 + size_pos, flag_or_none(flag), FONT_INPUT)
        farms_total = land_farms[(land_farms.region_uk == oblast) & (land_farms.size_area == "_T")]
        write_cell(ws_land_in, row, 24, to_number(farms_total.value.iloc[0]), FONT_INPUT, "0")
        write_cell(ws_land_in, row, 25, flag_or_none(farms_total.obs_flag.iloc[0]), FONT_INPUT)
    for column in range(2, 26):
        ws_land_in.column_dimensions[col_letter(column)].width = 11
    ws_land_in.freeze_panes = "B5"
    # size-group columns: D=HA_5, E=HA_5_10, F=HA_10, G=HA_10_20, H=HA_20_50, I..M = 50_100..5000; flags N..W

    # ================================================================== sheet Вх_чинники (input: factors)
    ws_factors_in = wb.create_sheet(tr("Вх_чинники"))
    write_title(ws_factors_in, tr("Структурні характеристики областей, 2025 (підприємства)"),
                tr("Техніка: DF_AGR_MACHINERY_AVAILABILITY (IFS_MAC_EQU_NR_END); продуктивність: "
                "DF_LABOR_PRODUCTIVITY_AGRICULTURAL_ENTERPRISES; інвестиції: DF_CAPITAL_INVESTMENTS_A (КВЕД 01). "
                "Безпека: Перелік територій бойових дій (наказ Мінрозвитку № 376 від 28.02.2025 зі змінами за наказом "
                "№ 1151 від 15.07.2025) і Кодифікатор КАТОТТГ (редакція 21.07.2025); розрахунок – "
                "scripts/build_security_groups.py."))
    write_header(ws_factors_in, 4, [tr("Область"), tr("Трактори, од."), tr("Трактори > 100 к. с., од."), tr("Роздавачі кормів, од."),
                                    tr("Продуктивність праці 2025, тис. грн / зайнятого"), tr("Кап. інвестиції 2023, тис. грн"),
                                    tr("Кап. інвестиції 2024, тис. грн"), tr("Кап. інвестиції 2025, тис. грн"), tr("Група безпеки"),
                                    tr("Громад в області"), tr("Громад з активними бойовими діями або окупацією у 2025 р.")],
                 height=75)
    machinery_enterprises = machinery[machinery.farm_type_code == "ENTERPRISES"]
    for oblast in OBLASTS:
        row = ROW_OF[oblast]
        write_cell(ws_factors_in, row, 1, tr(oblast), FONT_HEADER)
        for machine_pos, machine_code in enumerate(["TRACTORS", "TRACTORS_MORE100", "FEED_DISTRIBUTORS"]):
            match = machinery_enterprises[(machinery_enterprises.region_uk == oblast)
                                          & (machinery_enterprises.machinery_code == machine_code)]
            value = None if (not len(match) or match.obs_flag.iloc[0] == "c") else to_number(match.value.iloc[0])
            write_cell(ws_factors_in, row, 2 + machine_pos, value, FONT_INPUT, "0")
        productivity = labour_productivity[(labour_productivity.region_label_uk == oblast) & (labour_productivity.year == 2025)
                                           & (labour_productivity.production_type_code == "AGR_PROD")]
        write_cell(ws_factors_in, row, 5, to_number(productivity.value.iloc[0]) if len(productivity) else None,
                   FONT_INPUT, "0.0")
        for year_pos, year in enumerate([2023, 2024, 2025]):
            investment = capital_investment[(capital_investment.region_label_uk == oblast) & (capital_investment.year == year)
                                            & (capital_investment.region_level == "oblast")]
            value = (None if (not len(investment) or investment.obs_flag.iloc[0] == "c")
                     else to_number(investment.value_thousand_uah.iloc[0]))
            write_cell(ws_factors_in, row, 6 + year_pos, value, FONT_INPUT, "#,##0")
        write_cell(ws_factors_in, row, 9, security.loc[oblast, "security_group"], FONT_INPUT)
        write_cell(ws_factors_in, row, 10, int(security.loc[oblast, "hromadas_total"]), FONT_INPUT, "0")
        write_cell(ws_factors_in, row, 11, int(security.loc[oblast, "hromadas_active_or_occupied_2025"]), FONT_INPUT, "0")
    for column in range(2, 12):
        ws_factors_in.column_dimensions[col_letter(column)].width = 15
    ws_factors_in.freeze_panes = "B5"

    # ================================================================== sheets Користувачі / Ферм_користувачі (users with "c" restored)

    def restored_users_sheet(name, input_sheet, residual_row, hidden_count_row, note):
        """Users with the "c" cells restored: hidden cell = residual / number of hidden cells."""
        sheet = wb.create_sheet(name)
        write_title(sheet, note, tr("Формула: якщо прапорець «c» – залишок до національного підсумку / кількість «c»; "
                                 "інакше – значення Держстату."))
        write_header(sheet, 4, [tr("Область")] + tech_labels)
        src = sheet_ref(input_sheet)
        for oblast in OBLASTS:
            row = ROW_OF[oblast]
            write_cell(sheet, row, 1, tr(oblast), FONT_HEADER)
            for tech_pos in range(len(TECH)):
                value_col, flag_col = col_letter(2 + tech_pos), col_letter(2 + FLAG_COLUMN_OFFSET + tech_pos)
                write_cell(sheet, row, 2 + tech_pos,
                           f'=IF({src}{flag_col}{row}="c",{src}{value_col}${residual_row}/{src}{value_col}${hidden_count_row},'
                           f'{src}{value_col}{row})', FONT_FORMULA, "0.00")
        write_cell(sheet, TOTAL_ROW, 1, tr("Разом 23 області"), FONT_HEADER, fill=FILL_TOTAL)
        for tech_pos in range(len(TECH)):
            value_col = col_letter(2 + tech_pos)
            write_cell(sheet, TOTAL_ROW, 2 + tech_pos, f"=SUM({value_col}{FIRST_ROW}:{value_col}{LAST_ROW})",
                       FONT_FORMULA, "0", FILL_TOTAL)
        for column in range(2, 12):
            sheet.column_dimensions[col_letter(column)].width = 13
        sheet.freeze_panes = "B5"
        return sheet

    ws_users = restored_users_sheet(tr("Користувачі"), ws_users_in, USERS_RESIDUAL_ROW, USERS_HIDDEN_ROW,
                                    tr("Підприємства-користувачі з відновленими прихованими значеннями, од."))
    ws_farm_users = restored_users_sheet(tr("Ферм_користувачі"), ws_farms_in, FARMS_RESIDUAL_ROW, FARMS_HIDDEN_ROW,
                                         tr("Фермерські господарства-користувачі з відновленими прихованими значеннями, од."))
    USERS = sheet_ref(ws_users)
    FARM_USERS = sheet_ref(ws_farm_users)

    # ================================================================== sheet Знаменники (denominators, calculation)
    ws_denominators = wb.create_sheet(tr("Знаменники"))
    write_title(ws_denominators, tr("Знаменники і структура за площею"),
                tr("Закарпатська: підсумок прихований → сума груп без «до 10 га» + параметр × кількість прихованих груп."))
    write_header(ws_denominators, 4, [tr("Область"), tr("D: підприємства з угіддями"), tr("Фермерські господарства з угіддями"),
                                      tr("Частка підприємств ≥ 1000 га, %"), tr("Частка підприємств < 50 га, %"),
                                      tr("Частка фермерських, %")])
    LAND_IN = sheet_ref(ws_land_in)
    for oblast in OBLASTS:
        row = ROW_OF[oblast]
        write_cell(ws_denominators, row, 1, tr(oblast), FONT_HEADER)
        hidden_total_estimate = (
            f"SUM({LAND_IN}D{row}:{LAND_IN}E{row},{LAND_IN}G{row}:{LAND_IN}M{row})"
            f"+{PARAM_CONFIDENTIAL}*(COUNTIF({LAND_IN}N{row}:{LAND_IN}O{row},\"c\")+COUNTIF({LAND_IN}Q{row}:{LAND_IN}W{row},\"c\"))")
        write_cell(ws_denominators, row, 2, f'=IF({LAND_IN}C{row}="c",{hidden_total_estimate},{LAND_IN}B{row})',
                   FONT_FORMULA, "0")
        write_cell(ws_denominators, row, 3, f"={LAND_IN}X{row}", FONT_FORMULA, "0")
        write_cell(ws_denominators, row, 4, f"=({LAND_IN}L{row}+{LAND_IN}M{row})/B{row}*100", FONT_FORMULA, "0.00")
        write_cell(ws_denominators, row, 5,
                   f"=({LAND_IN}D{row}+{LAND_IN}E{row}+{LAND_IN}G{row}+{LAND_IN}H{row})/B{row}*100", FONT_FORMULA, "0.00")
        write_cell(ws_denominators, row, 6, f"=C{row}/B{row}*100", FONT_FORMULA, "0.0")
    write_cell(ws_denominators, TOTAL_ROW, 1, tr("Разом 23 області"), FONT_HEADER, fill=FILL_TOTAL)
    write_cell(ws_denominators, TOTAL_ROW, 2, f"=SUM(B{FIRST_ROW}:B{LAST_ROW})", FONT_FORMULA, "0", FILL_TOTAL)
    write_cell(ws_denominators, TOTAL_ROW, 3, f"=SUM(C{FIRST_ROW}:C{LAST_ROW})", FONT_FORMULA, "0", FILL_TOTAL)
    write_cell(ws_denominators, TOTAL_ROW, 6, f"=C{TOTAL_ROW}/B{TOTAL_ROW}*100", FONT_FORMULA, "0.0", FILL_TOTAL)
    for column in range(2, 7):
        ws_denominators.column_dimensions[col_letter(column)].width = 16
    DENOMINATORS = sheet_ref(ws_denominators)

    # ================================================================== sheet Частки (shares)
    ws_shares = wb.create_sheet(tr("Частки"))
    write_title(ws_shares, tr("Табл. 1. Оцінка частки підприємств-користувачів, %"),
                tr("s = користувачі / підприємства з угіддями × 100. ОЦІНКА: чисельник і знаменник – різні обстеження."))
    write_header(ws_shares, 4, [tr("Область")] + tech_labels + [tr("Кластер (Python)")])
    for oblast in OBLASTS:
        row = ROW_OF[oblast]
        write_cell(ws_shares, row, 1, tr(oblast), FONT_HEADER)
        for tech_pos in range(len(TECH)):
            tech_col = col_letter(2 + tech_pos)
            write_cell(ws_shares, row, 2 + tech_pos, f"={USERS}{tech_col}{row}/{DENOMINATORS}$B{row}*100",
                       FONT_FORMULA, "0.00")
        write_cell(ws_shares, row, 12, int(clusters.loc[oblast, "cluster"]), FONT_PYTHON)
    write_cell(ws_shares, TOTAL_ROW, 1, tr("23 області разом"), FONT_HEADER, fill=FILL_TOTAL)
    for tech_pos in range(len(TECH)):
        tech_col = col_letter(2 + tech_pos)
        write_cell(ws_shares, TOTAL_ROW, 2 + tech_pos,
                   f"=SUM({USERS}{tech_col}{FIRST_ROW}:{USERS}{tech_col}{LAST_ROW})"
                   f"/SUM({DENOMINATORS}$B${FIRST_ROW}:$B${LAST_ROW})*100", FONT_FORMULA, "0.00", FILL_TOTAL)
    for column in range(2, 13):
        ws_shares.column_dimensions[col_letter(column)].width = 13
    ws_shares.freeze_panes = "B5"
    SHARES = sheet_ref(ws_shares)

    # ================================================================== sheet LQ_індекси (location quotients and indices)
    ws_lq = wb.create_sheet(tr("LQ_індекси"))
    write_title(ws_lq, tr("Коефіцієнти локалізації та зведені індекси"),
                tr("LQ = частка в області / частка по 23 областях. Індекс рослинницьких = середній LQ шести рослинницьких; "
                "тваринницьких = середній LQ чотирьох тваринницьких."))
    write_header(ws_lq, 4, [tr("Область")] + tech_labels + [tr("Індекс рослинницьких технологій"), tr("Індекс тваринницьких технологій")])
    for oblast in OBLASTS:
        row = ROW_OF[oblast]
        write_cell(ws_lq, row, 1, tr(oblast), FONT_HEADER)
        for tech_pos in range(len(TECH)):
            tech_col = col_letter(2 + tech_pos)
            write_cell(ws_lq, row, 2 + tech_pos, f"={SHARES}{tech_col}{row}/{SHARES}{tech_col}${TOTAL_ROW}",
                       FONT_FORMULA, "0.00")
        write_cell(ws_lq, row, 12, f"=AVERAGE(B{row}:G{row})", FONT_FORMULA, "0.000")
        write_cell(ws_lq, row, 13, f"=AVERAGE(H{row}:K{row})", FONT_FORMULA, "0.000")
    ws_lq.conditional_formatting.add(f"B{FIRST_ROW}:K{LAST_ROW}", ColorScaleRule(**LQ_COLOR_SCALE))
    for column in range(2, 14):
        ws_lq.column_dimensions[col_letter(column)].width = 13
    ws_lq.freeze_panes = "B5"
    LQ_SHEET = sheet_ref(ws_lq)

    # ================================================================== sheet Ранги_Джині (ranks for the Gini coefficient)
    ws_ranks = wb.create_sheet(tr("Ранги_Джині"))
    write_title(ws_ranks, tr("Допоміжне: середні ранги часток (за зростанням) для коефіцієнта Джині"),
                tr("ранг = RANK(x; діапазон; 1) + (COUNTIF(діапазон; x) − 1) / 2 – середній ранг для однакових значень."))
    write_header(ws_ranks, 4, [tr("Область")] + tech_labels)
    for oblast in OBLASTS:
        row = ROW_OF[oblast]
        write_cell(ws_ranks, row, 1, tr(oblast), FONT_HEADER)
        for tech_pos in range(len(TECH)):
            tech_col = col_letter(2 + tech_pos)
            share_range = f"{SHARES}{tech_col}${FIRST_ROW}:{tech_col}${LAST_ROW}"
            write_cell(ws_ranks, row, 2 + tech_pos,
                       f"=RANK({SHARES}{tech_col}{row},{share_range},1)+(COUNTIF({share_range},{SHARES}{tech_col}{row})-1)/2",
                       FONT_FORMULA, "0.0")
    RANKS = sheet_ref(ws_ranks)

    # ================================================================== sheet Нерівномірність (inequality)
    ws_inequality = wb.create_sheet(tr("Нерівномірність"))
    write_title(ws_inequality, tr("Табл. 2. Показники міжобласної нерівномірності, 2025"),
                tr("CV = STDEV/AVERAGE; Джині = 2·Σ(ранг·s)/(n·Σs) − (n+1)/n; Гувер = ½·Σ|користувачі/Σкористувачів − D/ΣD|; "
                "HHI = Σ(частка області в користувачах)²; топ-5 = частка п'яти найбільших областей у користувачах."))
    write_header(ws_inequality, 4, [tr("Технологія"), tr("Користувачі, од."), tr("Частка, %"), tr("Мін., %"), tr("Макс., %"),
                                    tr("Область з максимумом"), "CV", tr("Джині"), tr("Індекс Гувера"), tr("HHI користувачів"),
                                    tr("Частка топ-5 у користувачах"), tr("Областей з < 4 користувачами")])
    n_oblasts = len(OBLASTS)
    denominator_range = f"{DENOMINATORS}$B${FIRST_ROW}:$B${LAST_ROW}"
    for tech_pos, tech in enumerate(TECH):
        row = FIRST_ROW + tech_pos
        tech_col = col_letter(2 + tech_pos)
        share_range = f"{SHARES}{tech_col}${FIRST_ROW}:{tech_col}${LAST_ROW}"
        users_range = f"{USERS}{tech_col}${FIRST_ROW}:{tech_col}${LAST_ROW}"
        write_cell(ws_inequality, row, 1, tech_labels[tech_pos], FONT_HEADER)
        write_cell(ws_inequality, row, 2, f"=SUM({users_range})", FONT_FORMULA, "0")
        write_cell(ws_inequality, row, 3, f"={SHARES}{tech_col}${TOTAL_ROW}", FONT_FORMULA, "0.00")
        write_cell(ws_inequality, row, 4, f"=MIN({share_range})", FONT_FORMULA, "0.00")
        write_cell(ws_inequality, row, 5, f"=MAX({share_range})", FONT_FORMULA, "0.00")
        write_cell(ws_inequality, row, 6, f"=INDEX({SHARES}$A${FIRST_ROW}:$A${LAST_ROW},MATCH(E{row},{share_range},0))",
                   FONT_FORMULA)
        write_cell(ws_inequality, row, 7, f"=STDEV({share_range})/AVERAGE({share_range})", FONT_FORMULA, "0.00")
        write_cell(ws_inequality, row, 8,
                   f"=2*SUMPRODUCT({RANKS}{tech_col}${FIRST_ROW}:{tech_col}${LAST_ROW},{share_range})"
                   f"/({n_oblasts}*SUM({share_range}))-({n_oblasts}+1)/{n_oblasts}", FONT_FORMULA, "0.000")
        write_cell(ws_inequality, row, 9,
                   f"=0.5*SUMPRODUCT(ABS({users_range}/SUM({users_range})-{denominator_range}/SUM({denominator_range})))",
                   FONT_FORMULA, "0.000")
        write_cell(ws_inequality, row, 10, f"=SUMPRODUCT(({users_range}/SUM({users_range}))^2)", FONT_FORMULA, "0.000")
        write_cell(ws_inequality, row, 11, f"=SUMPRODUCT(LARGE({users_range},{{1,2,3,4,5}}))/SUM({users_range})",
                   FONT_FORMULA, "0.0%")
        write_cell(ws_inequality, row, 12, f'=COUNTIF({users_range},"<4")', FONT_FORMULA, "0")
    comparison_row = FIRST_ROW + len(TECH) + 1
    write_cell(ws_inequality, comparison_row, 1, tr("Підприємства з угіддями (для порівняння)"), FONT_HEADER, fill=FILL_TOTAL)
    write_cell(ws_inequality, comparison_row, 10, f"=SUMPRODUCT(({denominator_range}/SUM({denominator_range}))^2)",
               FONT_FORMULA, "0.000", FILL_TOTAL)
    write_cell(ws_inequality, comparison_row, 11,
               f"=SUMPRODUCT(LARGE({denominator_range},{{1,2,3,4,5}}))/SUM({denominator_range})",
               FONT_FORMULA, "0.0%", FILL_TOTAL)
    for column, width in zip(range(1, 13), [34, 12, 10, 9, 9, 18, 8, 8, 10, 10, 12, 12]):
        ws_inequality.column_dimensions[col_letter(column)].width = width

    # ================================================================== sheet Фермерські_розрив (private farms vs other enterprises)
    ws_gap = wb.create_sheet(tr("Фермерські_розрив"))
    write_title(ws_gap, tr("Розрив «фермерські господарства – інші підприємства», рослинницькі технології"),
                tr("Інші підприємства = усі підприємства − фермерські (і в чисельнику, і в знаменнику; від'ємні різниці → 0)."))
    crop_labels = tech_labels[:N_CROP_TECH]
    write_header(ws_gap, 4, [tr("Область")] + [tr("Фермерські: {}, %").format(label) for label in crop_labels]
                 + [tr("Інші: {}, %").format(label) for label in crop_labels]
                 + [tr("Середня частка фермерських, %"), tr("Середня частка інших, %"), tr("Співвідношення інші / фермерські")]
                 + [tr("Інші користувачі: {}, од.").format(label) for label in crop_labels], height=75)
    for oblast in OBLASTS:
        row = ROW_OF[oblast]
        write_cell(ws_gap, row, 1, tr(oblast), FONT_HEADER)
        for tech_pos in range(N_CROP_TECH):
            tech_col = col_letter(2 + tech_pos)
            other_users_col = col_letter(17 + tech_pos)  # Q..V: number of other users
            write_cell(ws_gap, row, 17 + tech_pos, f"=MAX({USERS}{tech_col}{row}-{FARM_USERS}{tech_col}{row},0)",
                       FONT_FORMULA, "0.00")
            write_cell(ws_gap, row, 2 + tech_pos, f"={FARM_USERS}{tech_col}{row}/{DENOMINATORS}$C{row}*100",
                       FONT_FORMULA, "0.00")
            write_cell(ws_gap, row, 8 + tech_pos,
                       f"={other_users_col}{row}/({DENOMINATORS}$B{row}-{DENOMINATORS}$C{row})*100", FONT_FORMULA, "0.00")
        write_cell(ws_gap, row, 14, f"=AVERAGE(B{row}:G{row})", FONT_FORMULA, "0.00")
        write_cell(ws_gap, row, 15, f"=AVERAGE(H{row}:M{row})", FONT_FORMULA, "0.00")
        write_cell(ws_gap, row, 16, f"=O{row}/N{row}", FONT_FORMULA, "0.00")
    write_cell(ws_gap, TOTAL_ROW, 1, tr("23 області разом"), FONT_HEADER, fill=FILL_TOTAL)
    for tech_pos in range(N_CROP_TECH):
        tech_col, other_users_col = col_letter(2 + tech_pos), col_letter(17 + tech_pos)
        write_cell(ws_gap, TOTAL_ROW, 2 + tech_pos,
                   f"=SUM({FARM_USERS}{tech_col}{FIRST_ROW}:{tech_col}{LAST_ROW})"
                   f"/SUM({DENOMINATORS}$C${FIRST_ROW}:$C${LAST_ROW})*100", FONT_FORMULA, "0.00", FILL_TOTAL)
        write_cell(ws_gap, TOTAL_ROW, 8 + tech_pos,
                   f"=SUM({other_users_col}{FIRST_ROW}:{other_users_col}{LAST_ROW})"
                   f"/(SUM({DENOMINATORS}$B${FIRST_ROW}:$B${LAST_ROW})-SUM({DENOMINATORS}$C${FIRST_ROW}:$C${LAST_ROW}))*100",
                   FONT_FORMULA, "0.00", FILL_TOTAL)
    summary_first_row = TOTAL_ROW + 2
    gap_summary = [
        (tr("Співвідношення інші / фермерські за технологіями (23 області разом): див. рядок вище, H/B … M/G"), None, None),
        (tr("Медіана співвідношення за областями"), f"=MEDIAN(P{FIRST_ROW}:P{LAST_ROW})", "0.00"),
        (tr("Областей зі співвідношенням > 1"), f'=COUNTIF(P{FIRST_ROW}:P{LAST_ROW},">1")', "0"),
        (tr("Мінімум співвідношення"), f"=MIN(P{FIRST_ROW}:P{LAST_ROW})", "0.00"),
        (tr("Максимум співвідношення"), f"=MAX(P{FIRST_ROW}:P{LAST_ROW})", "0.00"),
        (tr("Критерій Вілкоксона, p (Python)"), results["farm_gap_wilcoxon"]["p"], "0.0000")]
    for offset, (label, content, number_format) in enumerate(gap_summary):
        ws_gap.cell(summary_first_row + offset, 1, label).font = FONT_HEADER
        if content is not None:
            font = FONT_PYTHON if isinstance(content, float) else FONT_FORMULA
            write_cell(ws_gap, summary_first_row + offset, 2, content, font, number_format)
    for column in range(2, 23):
        ws_gap.column_dimensions[col_letter(column)].width = 12

    # ================================================================== sheet Чинники (factors)
    ws_factors = wb.create_sheet(tr("Чинники"))
    write_title(ws_factors, tr("Чинники за областями (розрахунок)"),
                tr("Порожньо – значення приховано Держстатом. Кап. інвестиції – середнє 2023–2025 на 1 підприємство."))
    FACTOR_LABELS = [tr("Частка ≥ 1000 га, %"), tr("Частка < 50 га, %"), tr("Тракторів на 1 підприємство"),
                     tr("Частка тракторів > 100 к. с., %"), tr("Роздавачів кормів на 100 тракторів"), tr("Частка фермерських, %"),
                     tr("Продуктивність праці 2025"), tr("Кап. інвестиції на 1 підприємство, тис. грн"),
                     tr("Інтенсивність бойових дій (частка громад)")]
    FACTOR_KEYS = ["large_1000ha_pct", "small_lt50ha_pct", "tractors_per_ent", "tractors_100hp_pct",
                   "feed_distr_per_100_tractors", "farms_pct", "labour_prod_2025", "capinv_per_ent_2023_25", "war_intensity"]
    write_header(ws_factors, 4, [tr("Область")] + FACTOR_LABELS + [tr("Індекс рослинницьких"), tr("Індекс тваринницьких"),
                                                               tr("Рослинницький, якщо прифронтова"), tr("Рослинницький, якщо інша"),
                                                               tr("Тваринницький, якщо прифронтова"), tr("Тваринницький, якщо інша")],
                 height=60)
    FACTORS_IN = sheet_ref(ws_factors_in)
    for oblast in OBLASTS:
        row = ROW_OF[oblast]
        write_cell(ws_factors, row, 1, tr(oblast), FONT_HEADER)
        write_cell(ws_factors, row, 2, f"={DENOMINATORS}D{row}", FONT_FORMULA, "0.00")
        write_cell(ws_factors, row, 3, f"={DENOMINATORS}E{row}", FONT_FORMULA, "0.00")
        write_cell(ws_factors, row, 4, f"={FACTORS_IN}B{row}/{DENOMINATORS}B{row}", FONT_FORMULA, "0.00")
        write_cell(ws_factors, row, 5, f"={FACTORS_IN}C{row}/{FACTORS_IN}B{row}*100", FONT_FORMULA, "0.00")
        write_cell(ws_factors, row, 6, f'=IF(ISNUMBER({FACTORS_IN}D{row}),{FACTORS_IN}D{row}/{FACTORS_IN}B{row}*100,"")',
                   FONT_FORMULA, "0.00")
        write_cell(ws_factors, row, 7, f"={DENOMINATORS}F{row}", FONT_FORMULA, "0.00")
        write_cell(ws_factors, row, 8, f"={FACTORS_IN}E{row}", FONT_FORMULA, "0.0")
        write_cell(ws_factors, row, 9,
                   f'=IF(COUNT({FACTORS_IN}F{row}:{FACTORS_IN}H{row})=0,"",'
                   f'AVERAGE({FACTORS_IN}F{row}:{FACTORS_IN}H{row})/{DENOMINATORS}B{row})', FONT_FORMULA, "#,##0.0")
        write_cell(ws_factors, row, 10, f"={FACTORS_IN}K{row}/{FACTORS_IN}J{row}", FONT_FORMULA, "0.000")
        write_cell(ws_factors, row, 11, f"={LQ_SHEET}L{row}", FONT_FORMULA, "0.000")
        write_cell(ws_factors, row, 12, f"={LQ_SHEET}M{row}", FONT_FORMULA, "0.000")
        # frontline = at least one hromada on the official list (Вх_чинники, column I)
        is_frontline = f'{FACTORS_IN}I{row}="frontline"'
        write_cell(ws_factors, row, 13, f'=IF({is_frontline},K{row},"")', FONT_FORMULA, "0.000")
        write_cell(ws_factors, row, 14, f'=IF({is_frontline},"",K{row})', FONT_FORMULA, "0.000")
        write_cell(ws_factors, row, 15, f'=IF({is_frontline},L{row},"")', FONT_FORMULA, "0.000")
        write_cell(ws_factors, row, 16, f'=IF({is_frontline},"",L{row})', FONT_FORMULA, "0.000")
    median_row = LAST_ROW + 2
    ws_factors.cell(median_row, 1, tr("Медіана")).font = FONT_HEADER
    for column in range(13, 17):
        write_cell(ws_factors, median_row, column,
                   f"=MEDIAN({col_letter(column)}{FIRST_ROW}:{col_letter(column)}{LAST_ROW})", FONT_FORMULA, "0.00",
                   FILL_TOTAL)
    frontline_test = results["frontline_test"]
    ws_factors.cell(median_row + 1, 1, tr("Манн – Вітні, p (Python)")).font = FONT_HEADER
    write_cell(ws_factors, median_row + 1, 13, frontline_test["crop_index"]["p"], FONT_PYTHON, "0.0000")
    write_cell(ws_factors, median_row + 1, 15, frontline_test["live_index"]["p"], FONT_PYTHON, "0.0000")
    for column in range(2, 17):
        ws_factors.column_dimensions[col_letter(column)].width = 13
    ws_factors.freeze_panes = "B5"
    FACTORS = sheet_ref(ws_factors)

    # ================================================================== sheets Кореляції_ранги / Кореляції (ranks + CORREL)
    ws_corr_ranks = wb.create_sheet(tr("Кореляції_ранги"))
    write_title(ws_corr_ranks, tr("Допоміжне: ранги для кореляції Спірмена (попарне вилучення пропусків)"),
                tr("Для кожної пари: y і x лишаються, лише якщо обидва числа; середній ранг серед наявних."))
    ws_corr = wb.create_sheet(tr("Кореляції"))
    write_title(ws_corr, tr("Рангова кореляція Спірмена"),
                tr("rho = CORREL(рангів); t = rho·√((n−2)/(1−rho²)); p = TDIST(|t|; n−2; 2). "
                "q (Бенджаміні – Гохберг) – з Python."))
    write_header(ws_corr, 4, [tr("Залежна змінна"), tr("Чинник"), "n", "rho", "t", "p", "q (Python)"])
    CORR_RANKS = sheet_ref(ws_corr_ranks)
    python_q = {(pair["y"], pair["x"]): pair["q_bh"] for pair in results["correlations"]}
    block_first_col = 2       # each pair takes 4 columns on the sheet Кореляції_ранги: y, x, rank of y, rank of x
    corr_row = FIRST_ROW
    for index_col, index_label, index_key in [("K", tr("Індекс рослинницьких"), "crop_index"),
                                              ("L", tr("Індекс тваринницьких"), "live_index")]:
        for factor_pos, factor_label in enumerate(FACTOR_LABELS):
            factor_col = col_letter(2 + factor_pos)
            y_col, x_col = col_letter(block_first_col), col_letter(block_first_col + 1)
            y_rank_col, x_rank_col = col_letter(block_first_col + 2), col_letter(block_first_col + 3)
            write_header(ws_corr_ranks, 4, [f"{index_label} | {factor_label}: y", "x", tr("ранг y"), tr("ранг x")],
                         start=block_first_col, height=75)
            for oblast in OBLASTS:
                row = ROW_OF[oblast]
                both_present = f"AND(ISNUMBER({FACTORS}{index_col}{row}),ISNUMBER({FACTORS}{factor_col}{row}))"
                write_cell(ws_corr_ranks, row, block_first_col, f'=IF({both_present},{FACTORS}{index_col}{row},"")',
                           FONT_FORMULA, "0.000")
                write_cell(ws_corr_ranks, row, block_first_col + 1, f'=IF({both_present},{FACTORS}{factor_col}{row},"")',
                           FONT_FORMULA, "0.000")
                for value_col, rank_column in ((y_col, block_first_col + 2), (x_col, block_first_col + 3)):
                    value_range = f"{value_col}${FIRST_ROW}:{value_col}${LAST_ROW}"
                    write_cell(ws_corr_ranks, row, rank_column,
                               f'=IF({value_col}{row}="","",RANK({value_col}{row},{value_range},1)'
                               f'+(COUNTIF({value_range},{value_col}{row})-1)/2)', FONT_FORMULA, "0.0")
            y_ranks = f"{CORR_RANKS}{y_rank_col}${FIRST_ROW}:{y_rank_col}${LAST_ROW}"
            x_ranks = f"{CORR_RANKS}{x_rank_col}${FIRST_ROW}:{x_rank_col}${LAST_ROW}"
            write_cell(ws_corr, corr_row, 1, index_label, FONT_HEADER)
            write_cell(ws_corr, corr_row, 2, factor_label, FONT_HEADER)
            write_cell(ws_corr, corr_row, 3, f"=COUNT({y_ranks})", FONT_FORMULA, "0")
            write_cell(ws_corr, corr_row, 4, f"=CORREL({y_ranks},{x_ranks})", FONT_FORMULA, "0.000")
            write_cell(ws_corr, corr_row, 5, f"=D{corr_row}*SQRT((C{corr_row}-2)/(1-D{corr_row}^2))", FONT_FORMULA, "0.000")
            write_cell(ws_corr, corr_row, 6, f"=TDIST(ABS(E{corr_row}),C{corr_row}-2,2)", FONT_FORMULA, "0.0000")
            write_cell(ws_corr, corr_row, 7, python_q[(index_key, FACTOR_KEYS[factor_pos])], FONT_PYTHON, "0.0000")
            corr_row += 1
            block_first_col += 4
    for column, width in zip(range(1, 8), [24, 40, 6, 9, 9, 10, 10]):
        ws_corr.column_dimensions[col_letter(column)].width = width
    ws_corr.cell(corr_row + 1, 1, tr("Часткові кореляції (Python, ранги):")).font = FONT_HEADER
    for offset, (key, partial_result) in enumerate(results["partial"].items()):
        ws_corr.cell(corr_row + 2 + offset, 1, key).font = FONT_PYTHON
        ws_corr.cell(corr_row + 2 + offset, 2, json.dumps(partial_result, ensure_ascii=False)).font = FONT_PYTHON

    # ================================================================== sheet Кластери_Python (clusters, from Python)
    ws_clusters = wb.create_sheet(tr("Кластери_Python"))
    write_title(ws_clusters, tr("Кластери (метод Ворда, k = 3) – результат Python, не формули"),
                tr("scripts/compute_regional.py; стійкість – частка спільних потраплянь у бутстрепі. "
                "Табл. 3 – медіанні профілі."))
    write_header(ws_clusters, 4, [tr("Область"), tr("Кластер"), tr("k-середніх"), tr("Стійкість членства"), tr("Група безпеки")])
    for position, oblast in enumerate(clusters.sort_values(["cluster"]).index):
        row = FIRST_ROW + position
        write_cell(ws_clusters, row, 1, tr(oblast), FONT_HEADER)
        write_cell(ws_clusters, row, 2, int(clusters.loc[oblast, "cluster"]), FONT_PYTHON)
        write_cell(ws_clusters, row, 3, int(clusters.loc[oblast, "kmeans"]), FONT_PYTHON)
        write_cell(ws_clusters, row, 4, float(clusters.loc[oblast, "stability"]), FONT_PYTHON, "0.00")
        write_cell(ws_clusters, row, 5, clusters.loc[oblast, "security_group"], FONT_PYTHON)

    # --- Figure 1: chart, one series per cluster
    ws_fig1 = wb.create_sheet(tr("Рис1"))
    cluster_order = list(clusters.sort_values(["cluster", "crop_index"], ascending=[True, False]).index)
    write_header(ws_fig1, 1, [tr("Область"), tr("Індекс рослинницьких технологій"), tr("Індекс тваринницьких технологій"),
                              tr("Кластер (Python)")])
    for row, oblast in enumerate(cluster_order, 2):
        write_cell(ws_fig1, row, 1, tr(oblast), FONT_HEADER)
        write_cell(ws_fig1, row, 2, lookup_formula(LQ_SHEET, "L", row), FONT_FORMULA, "0.00")
        write_cell(ws_fig1, row, 3, lookup_formula(LQ_SHEET, "M", row), FONT_FORMULA, "0.00")
        write_cell(ws_fig1, row, 4, int(clusters.loc[oblast, "cluster"]), FONT_PYTHON)
    fig1_lines = [(tr("LQ = 1, вертикаль"), 1.0, 0.0), ("", 1.0, 7.0), (tr("LQ = 1, горизонталь"), 0.4, 1.0), ("", 2.4, 1.0)]
    write_reference_points(ws_fig1, len(cluster_order) + 2, fig1_lines)     # right below the oblasts of the last cluster
    fig1_chart = ScatterChart()
    style_chart(fig1_chart, tr("Індекс рослинницьких технологій (середній LQ)"), tr("Індекс тваринницьких технологій (середній LQ)"),
                x_axis=(0.4, 2.4, 0.2), y_axis=(0, 7, 1))
    # oblasts are sorted by cluster, so the rows of a cluster are adjacent; the LQ = 1 lines go with the last cluster
    for cluster, (color, shape) in CLUSTER_STYLE.items():
        cluster_rows = [row for row, oblast in enumerate(cluster_order, 2) if clusters.loc[oblast, "cluster"] == cluster]
        fig1_chart.series.append(group_series(ws_fig1, cluster_rows[0], cluster_rows[-1], 2, 3,
                                              tr(CLUSTER_NAME[cluster]), color, shape, fig1_label_position,
                                              n_line_points=len(fig1_lines) if cluster_rows[-1] == len(cluster_order) + 1
                                              else 0))
    add_legend(fig1_chart, x=0.1, y=0.03, width=0.5, height=0.17)
    ws_fig1.cell(1, 6, tr("Рис. 1. Області за індексами рослинницьких і тваринницьких технологій, 2025")).font = FONT_HEADER
    ws_fig1.add_chart(fig1_chart, "F2")
    ws_fig1.cell(NOTE_ROW, 6, tr("Пунктир – LQ = 1. Колір точок задано за кластерами Python (не оновлюється формулами); "
                              "підпис області можна перетягнути мишею.")).font = FONT_NOTE
    ws_fig1.column_dimensions["A"].width = 20
    for column in "BCD":
        ws_fig1.column_dimensions[column].width = 14

    # --- Figure 2: table with a colour scale (the image for the paper is drawn by compute_regional.py)
    ws_fig2 = wb.create_sheet(tr("Рис2_LQ"))
    write_header(ws_fig2, 1, [tr("Область"), tr("Кластер (Python)")] + tech_labels, height=60)
    for row, oblast in enumerate(cluster_order, 2):
        write_cell(ws_fig2, row, 1, tr(oblast), FONT_HEADER)
        write_cell(ws_fig2, row, 2, int(clusters.loc[oblast, "cluster"]), FONT_PYTHON)
        for tech_pos in range(len(TECH)):
            write_cell(ws_fig2, row, 3 + tech_pos, lookup_formula(LQ_SHEET, col_letter(2 + tech_pos), row),
                       FONT_FORMULA, "0.0")
            ws_fig2.cell(row, 3 + tech_pos).alignment = Alignment(horizontal="center")
    fig2_last_row = len(cluster_order) + 1
    ws_fig2.conditional_formatting.add(f"C2:L{fig2_last_row}", ColorScaleRule(**LQ_COLOR_SCALE))
    ws_fig2.cell(fig2_last_row + 2, 1, tr("Рис. 2. Коефіцієнти локалізації цифрових технологій за областями і кластерами, "
                                       "2025")).font = FONT_HEADER
    ws_fig2.cell(fig2_last_row + 3, 1, tr("Шкала: 0 – світлий, 1 – середній, ≥ 3 – темний. "
                                       "Значення – формули з аркуша LQ_індекси.")).font = FONT_NOTE
    ws_fig2.column_dimensions["A"].width = 20
    for column in range(2, 13):
        ws_fig2.column_dimensions[col_letter(column)].width = 12
    ws_fig2.freeze_panes = "C2"

    # --- Figure 3: chart, two series (other and frontline oblasts)
    ws_fig3 = wb.create_sheet(tr("Рис3"))
    is_frontline_oblast = security.security_group.reindex(table1.index) == "frontline"
    fig3_order = [oblast for oblast in table1.index if not is_frontline_oblast[oblast]] \
        + [oblast for oblast in table1.index if is_frontline_oblast[oblast]]          # other oblasts first, then frontline
    write_header(ws_fig3, 1, [tr("Область"), tr("Частка підприємств ≥ 1000 га, %"), tr("Індекс рослинницьких технологій"),
                              tr("Прифронтова (1/0)")])
    for row, oblast in enumerate(fig3_order, 2):
        write_cell(ws_fig3, row, 1, tr(oblast), FONT_HEADER)
        write_cell(ws_fig3, row, 2, lookup_formula(FACTORS, "B", row), FONT_FORMULA, "0.00")
        write_cell(ws_fig3, row, 3, lookup_formula(FACTORS, "K", row), FONT_FORMULA, "0.00")
        write_cell(ws_fig3, row, 4, f'=IF({lookup_formula(FACTORS_IN, "I", row)[1:]}="frontline",1,0)', FONT_FORMULA, "0")
    fig3_lines = [("LQ = 1", 5.0, 1.0), ("", 33.0, 1.0)]
    write_reference_points(ws_fig3, len(fig3_order) + 2, fig3_lines)        # right below the frontline oblasts
    fig3_chart = ScatterChart()
    style_chart(fig3_chart, tr("Частка підприємств із площею угідь ≥ 1000 га, %"), tr("Індекс рослинницьких технологій (середній LQ)"),
                x_axis=(5, 33, 5), y_axis=(0.4, 2.4, 0.2), x_format="0")
    # other oblasts: filled circles, frontline: hollow triangles; the LQ = 1 line goes with the frontline series
    n_rear = int((~is_frontline_oblast).sum())
    fig3_chart.series.append(group_series(ws_fig3, 2, 1 + n_rear, 2, 3, tr("інші"), CHART_NAVY, "circle",
                                          fig3_label_position))
    fig3_chart.series.append(group_series(ws_fig3, 2 + n_rear, 1 + len(fig3_order), 2, 3, tr("прифронтові"), CHART_NAVY,
                                          "triangle", fig3_label_position, filled=False, n_line_points=len(fig3_lines)))
    # narrow enough for Excel to stack the two entries
    add_legend(fig3_chart, x=0.81, y=0.03, width=0.16 if language == "uk" else 0.12, height=0.12)
    ws_fig3.cell(1, 6, tr("Рис. 3. Частка великих підприємств і рослинницький індекс за областями, 2025")).font = FONT_HEADER
    ws_fig3.add_chart(fig3_chart, "F2")
    ws_fig3.cell(NOTE_ROW, 6, tr("Пунктир – LQ = 1. Прифронтові області – за аркушем Вх_чинники, стовпець I; "
                              "підпис області можна перетягнути мишею.")).font = FONT_NOTE
    ws_fig3.column_dimensions["A"].width = 20
    for column in "BCD":
        ws_fig3.column_dimensions[column].width = 14

    # ================================================================== sheet Примітки (notes; becomes the first sheet of the workbook)
    ws_notes = wb.create_sheet(tr("Примітки"))
    notes = [
        tr("Регіональна диференціація цифрових технологій у с.-г. підприємствах України, 2025: вихідні дані, розрахунки і діаграми. Книгу генерує scripts/build_charts_xlsx.py – ручні зміни буде перезаписано."),
        tr("Джерело даних: Державна служба статистики України, банк даних stat.gov.ua (SDMX API), вивантаження 09.10.2026."),
        tr("Кольори: синій шрифт – вхідні дані Держстату і параметри; чорний – формули; сірий курсив – значення, пораховані в Python "
        "(кластери, тести Манна – Вітні і Вілкоксона, часткові кореляції, поправка Бенджаміні – Гохберга)."),
        tr("Порядок розрахунку: Вх_користувачі / Вх_фермерські → Користувачі / Ферм_користувачі (відновлення «c») → "
        "Знаменники → Частки → LQ_індекси → Нерівномірність, Фермерські_розрив, Чинники → Кореляції → Рис1–Рис3."),
        tr("Частки – оцінки: чисельник і знаменник з різних обстежень (див. README.uk.md)."),
        tr("Безпека (Вх_чинники, стовпці I–K): прифронтова область має хоча б одну громаду з активними бойовими діями або окупацією у 2025 р. за Переліком (наказ Мінрозвитку № 376 зі змінами № 1151); інтенсивність = частка таких громад серед усіх громад області (Кодифікатор КАТОТТГ)."),
        tr("Діаграми: кожна група маркерів (кластер / прифронтові та інші) – окремий ряд, його назва стоїть у легенді; "
        "перекриття підписів можна виправити перетягуванням. "
        "Колір точок задано під час генерації (кластер Python / група безпеки) і формулами не оновлюється."),
        tr("Формули перераховуються під час відкриття файлу в Excel (fullCalcOnLoad)."),
    ]
    for row, note in enumerate(notes, 1):
        note_cell = ws_notes.cell(row, 1, note)
        note_cell.font = FONT_FORMULA
        note_cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws_notes.column_dimensions["A"].width = 130
    wb.move_sheet(tr("Примітки"), offset=-(len(wb.sheetnames) - 1))

    workbook_path = WORKBOOK_DIR / WORKBOOK_NAME[language]
    workbook_path.parent.mkdir(exist_ok=True)
    wb.save(workbook_path)
    print(workbook_path)


for language in languages_from_args():
    build_workbook(language)
