# -*- coding: utf-8 -*-
"""Languages of the Excel workbook and of Figure 2: command-line option, file names and English translations.

Not a step of the pipeline; imported by compute_regional.py, build_charts_xlsx.py, check_xlsx.py and run_all.py.
The scripts write all texts in Ukrainian and pass them through tr = translator(language). For "uk" the text is returned
unchanged; for "en" it is looked up in ENGLISH, and a missing translation raises an error.
"""
import argparse

LANGUAGES = ["en", "uk"]
WORKBOOK_NAME = {"en": "regional_digital_tech_workbook.xlsx", "uk": "regional_digital_tech_workbook.uk.xlsx"}
HEATMAP_NAME = {"en": "fig2_lq_heatmap.png", "uk": "fig2_lq_heatmap.uk.png"}


def languages_from_args():
    """Languages requested with --lang en | uk | all (default: all)."""
    parser = argparse.ArgumentParser()
    parser.add_argument("--lang", choices=[*LANGUAGES, "all"], default="all",
                        help="language of the Excel workbook and of Figure 2 (default: all)")
    language = parser.parse_args().lang
    return LANGUAGES if language == "all" else [language]


def translator(language):
    """Function that turns a Ukrainian text of the scripts into the given language."""
    if language == "uk":
        return lambda text: text
    return lambda text: ENGLISH[text]


ENGLISH = {
    # --- oblasts
    "Івано-Франківська": "Ivano-Frankivsk", "Волинська": "Volyn", "Вінницька": "Vinnytsia",
    "Дніпропетровська": "Dnipropetrovsk", "Донецька": "Donetsk", "Житомирська": "Zhytomyr",
    "Закарпатська": "Zakarpattia", "Запорізька": "Zaporizhzhia", "Київська": "Kyiv oblast",
    "Кіровоградська": "Kirovohrad", "Львівська": "Lviv", "Миколаївська": "Mykolaiv", "Одеська": "Odesa",
    "Полтавська": "Poltava", "Рівненська": "Rivne", "Сумська": "Sumy", "Тернопільська": "Ternopil",
    "Харківська": "Kharkiv", "Херсонська": "Kherson", "Хмельницька": "Khmelnytskyi", "Черкаська": "Cherkasy",
    "Чернівецька": "Chernivtsi", "Чернігівська": "Chernihiv", "Київ": "Kyiv city", "Луганська": "Luhansk",
    # --- technologies
    "Робототехніка для точного землеробства": "Robotics for precision farming",
    "Робототехніка для засобів захисту рослин": "Robotics for plant protection products",
    "Стрічкове розпилення засобів захисту рослин": "Band spraying of plant protection products",
    "Технологія змінних норм": "Variable rate technology",
    "Моніторинг посівів": "Crop monitoring",
    "Аналіз ґрунту": "Soil analysis",
    "Моніторинг здоров'я тварин": "Animal health monitoring",
    "Автоматичне годування": "Automatic feeding",
    "Регулювання мікроклімату": "Barn climate control",
    "Доїльна робототехніка": "Milking robots",
    # --- land-size groups
    "< 5 га": "< 5 ha", "5–10 га": "5–10 ha", "до 10 га (перекривна група)": "up to 10 ha (overlapping group)",
    "10–20 га": "10–20 ha", "20–50 га": "20–50 ha", "50–100 га": "50–100 ha", "100–500 га": "100–500 ha",
    "500–1000 га": "500–1000 ha", "1000–5000 га": "1000–5000 ha", "> 5000 га": "> 5000 ha",
    # --- clusters and groups of oblasts
    "Кластер 1: тваринницько-прецизійне ядро": "Cluster 1: livestock and precision core",
    "Кластер 2: змішаний профіль": "Cluster 2: mixed profile",
    "Кластер 3: степовий пояс, низькі частки": "Cluster 3: steppe belt, low shares",
    "інші": "other", "прифронтові": "frontline",
    # --- sheet names
    "Примітки": "Notes", "Параметри": "Parameters", "Вх_користувачі": "In_users", "Вх_фермерські": "In_private_farms",
    "Вх_знаменники": "In_denominators", "Вх_чинники": "In_factors", "Користувачі": "Users",
    "Ферм_користувачі": "Farm_users", "Знаменники": "Denominators", "Частки": "Shares", "LQ_індекси": "LQ_indices",
    "Ранги_Джині": "Gini_ranks", "Нерівномірність": "Inequality", "Фермерські_розрив": "Farm_gap",
    "Чинники": "Factors", "Кореляції_ранги": "Correlation_ranks", "Кореляції": "Correlations",
    "Кластери_Python": "Clusters_Python", "Рис1": "Fig1", "Рис2_LQ": "Fig2_LQ", "Рис3": "Fig3",
    # --- labels used on several sheets
    "Область": "Oblast", "Прапорець": "Flag", "Прапорець: {}": "Flag: {}", "Кластер (Python)": "Cluster (Python)",
    "Разом 23 області": "Total, 23 oblasts", "23 області разом": "23 oblasts combined",
    "Індекс рослинницьких технологій": "Crop technology index",
    "Індекс тваринницьких технологій": "Livestock technology index",
    "Група безпеки": "Security group",
    # --- Parameters
    "Параметри розрахунку": "Calculation parameters",
    "Синім – значення, які можна змінювати; формули на інших аркушах посилаються на ці клітинки.":
        "Blue: values that can be changed; formulas on other sheets refer to these cells.",
    "Підприємства з угіддями в Закарпатській області (підсумок прихований; відновлено з національного підсумку, межі 152–154)":
        "Enterprises with agricultural land in Zakarpattia oblast (total confidential; restored from the national total, "
        "bounds 152–154)",
    # --- In_users, In_private_farms
    "Кількість підприємств (включно з фермерськими), що використовують технологію, од.":
        "Number of enterprises (including private farms) using the technology",
    "Кількість фермерських господарств, що використовують технологію, од.":
        "Number of private farms using the technology",
    "Держстат, DF_AGR_MACHINERY_AVAILABILITY, IFS_MAC_EQU_TEX_NR, 2025. Порожня клітинка з прапорцем «c» – значення "
    "приховано (конфіденційно).":
        "Derzhstat, DF_AGR_MACHINERY_AVAILABILITY, IFS_MAC_EQU_TEX_NR, 2025. An empty cell with the flag “c” is "
        "a confidential value.",
    "Україна (національне значення)": "Ukraine (national value)",
    "Залишок = Україна − сума розкритих обласних": "Residual = Ukraine − sum of disclosed oblast values",
    "Кількість прихованих «c»": "Number of confidential “c” cells",
    "Київ і Луганська область входять лише в залишок (у 23 області не включено: немає знаменника / даних).":
        "Kyiv city and Luhansk oblast enter only the residual (not among the 23 oblasts: no denominator / data).",
    # --- In_denominators
    "Підприємства, що мали с.-г. угіддя, 2025, од.": "Enterprises with agricultural land, 2025",
    "Держстат, DF_AREA_HARVESTS_CROP_YIELD_A, NMBR_ENTERPRISE, LAND_AGRI. Група «до 10 га» перекриває «< 5 га» і "
    "«5–10 га» – у сумах не використовується.":
        "Derzhstat, DF_AREA_HARVESTS_CROP_YIELD_A, NMBR_ENTERPRISE, LAND_AGRI. The group “up to 10 ha” overlaps "
        "“< 5 ha” and “5–10 ha” and is not used in sums.",
    "Підприємства, усього": "Enterprises, total", "Фермерські господарства, усього": "Private farms, total",
    # --- In_factors
    "Структурні характеристики областей, 2025 (підприємства)":
        "Structural characteristics of the oblasts, 2025 (enterprises)",
    "Техніка: DF_AGR_MACHINERY_AVAILABILITY (IFS_MAC_EQU_NR_END); продуктивність: "
    "DF_LABOR_PRODUCTIVITY_AGRICULTURAL_ENTERPRISES; інвестиції: DF_CAPITAL_INVESTMENTS_A (КВЕД 01). "
    "Безпека: Перелік територій бойових дій (наказ Мінрозвитку № 376 від 28.02.2025 зі змінами за наказом "
    "№ 1151 від 15.07.2025) і Кодифікатор КАТОТТГ (редакція 21.07.2025); розрахунок – "
    "scripts/build_security_groups.py.":
        "Machinery: DF_AGR_MACHINERY_AVAILABILITY (IFS_MAC_EQU_NR_END); productivity: "
        "DF_LABOR_PRODUCTIVITY_AGRICULTURAL_ENTERPRISES; investment: DF_CAPITAL_INVESTMENTS_A (NACE 01). "
        "Security: List of territories of hostilities (Ministry for Development Order No. 376 of 28.02.2025 as amended "
        "by Order No. 1151 of 15.07.2025) and the KATOTTG codifier (version of 21.07.2025); calculated by "
        "scripts/build_security_groups.py.",
    "Трактори, од.": "Tractors", "Трактори > 100 к. с., од.": "Tractors > 100 hp",
    "Роздавачі кормів, од.": "Feed distributors",
    "Продуктивність праці 2025, тис. грн / зайнятого": "Labour productivity 2025, thousand UAH per employed",
    "Кап. інвестиції 2023, тис. грн": "Capital investment 2023, thousand UAH",
    "Кап. інвестиції 2024, тис. грн": "Capital investment 2024, thousand UAH",
    "Кап. інвестиції 2025, тис. грн": "Capital investment 2025, thousand UAH",
    "Громад в області": "Hromadas in the oblast",
    "Громад з активними бойовими діями або окупацією у 2025 р.":
        "Hromadas with active hostilities or occupation in 2025",
    # --- Users, Farm_users
    "Підприємства-користувачі з відновленими прихованими значеннями, од.":
        "Enterprises using the technology, confidential values restored",
    "Фермерські господарства-користувачі з відновленими прихованими значеннями, од.":
        "Private farms using the technology, confidential values restored",
    "Формула: якщо прапорець «c» – залишок до національного підсумку / кількість «c»; інакше – значення Держстату.":
        "Formula: if the flag is “c”, the residual to the national total / number of “c” cells; otherwise the "
        "Derzhstat value.",
    # --- Denominators
    "Знаменники і структура за площею": "Denominators and land-size structure",
    "Закарпатська: підсумок прихований → значення з аркуша «Параметри». Приховані групи за площею відновлено в Python (сірий курсив): національний підсумок і фермерські господарства як нижня межа.":
        "Zakarpattia: the total is confidential → value from the “Parameters” sheet. Confidential land-size groups are "
        "restored in Python (grey italics): national total, with private farms as the lower bound.",
    "Відновлено в прихованих групах ≥ 1000 га (Python)": "Restored in confidential groups ≥ 1000 ha (Python)",
    "Відновлено в прихованих групах < 50 га (Python)": "Restored in confidential groups < 50 ha (Python)",
    "D: підприємства з угіддями": "D: enterprises with agricultural land",
    "Фермерські господарства з угіддями": "Private farms with agricultural land",
    "Частка підприємств ≥ 1000 га, %": "Share of enterprises ≥ 1000 ha, %",
    "Частка підприємств < 50 га, %": "Share of enterprises < 50 ha, %",
    "Частка фермерських, %": "Share of private farms, %",
    # --- Shares, LQ_indices
    "Табл. 1. Оцінка частки підприємств-користувачів, %":
        "Table 1. Estimated share of enterprises using the technology, %",
    "s = користувачі / підприємства з угіддями × 100. ОЦІНКА: чисельник і знаменник – різні обстеження.":
        "s = users / enterprises with agricultural land × 100. ESTIMATE: the numerator and the denominator come from "
        "different surveys.",
    "Коефіцієнти локалізації та зведені індекси": "Location quotients and composite indices",
    "LQ = частка в області / частка по 23 областях. Індекс рослинницьких = середній LQ шести рослинницьких; "
    "тваринницьких = середній LQ трьох тваринницьких (без доїльних роботів: приховано в 13 із 23 областей).":
        "LQ = share in the oblast / share over the 23 oblasts. Crop index = mean LQ of the six crop technologies; "
        "livestock index = mean LQ of three livestock technologies (without milking robots: confidential in 13 of 23 oblasts).",
    # --- Gini_ranks, Inequality
    "Допоміжне: середні ранги часток (за зростанням) для коефіцієнта Джині":
        "Auxiliary: mean ranks of the shares (ascending) for the Gini coefficient",
    "ранг = RANK(x; діапазон; 1) + (COUNTIF(діапазон; x) − 1) / 2 – середній ранг для однакових значень.":
        "rank = RANK(x, range, 1) + (COUNTIF(range, x) − 1) / 2, i.e. the mean rank for equal values.",
    "Табл. 2. Показники міжобласної нерівномірності, 2025": "Table 2. Measures of inequality between oblasts, 2025",
    "CV = STDEV/AVERAGE; Джині = 2·Σ(ранг·s)/(n·Σs) − (n+1)/n; Гувер = ½·Σ|користувачі/Σкористувачів − D/ΣD|; "
    "HHI = Σ(частка області в користувачах)²; топ-5 = частка п'яти найбільших областей у користувачах.":
        "CV = STDEV/AVERAGE; Gini = 2·Σ(rank·s)/(n·Σs) − (n+1)/n; Hoover = ½·Σ|users/Σusers − D/ΣD|; "
        "HHI = Σ(share of the oblast in users)²; top 5 = share of the five largest oblasts in users.",
    "Технологія": "Technology", "Користувачі, од.": "Users", "Частка, %": "Share, %", "Мін., %": "Min, %",
    "Макс., %": "Max, %", "Область з максимумом": "Oblast with the maximum", "Джині": "Gini",
    "Індекс Гувера": "Hoover index", "HHI користувачів": "HHI of users",
    "Частка топ-5 у користувачах": "Share of the top 5 in users",
    "Областей з < 4 користувачами": "Oblasts with < 4 users",
    "Підприємства з угіддями (для порівняння)": "Enterprises with agricultural land (for comparison)",
    # --- Farm_gap
    "Розрив «фермерські господарства – інші підприємства», рослинницькі технології":
        "Gap between private farms and other enterprises, crop technologies",
    "Інші підприємства = усі підприємства − фермерські (і в чисельнику, і в знаменнику; від'ємні різниці → 0).":
        "Other enterprises = all enterprises − private farms (both in the numerator and in the denominator; negative "
        "differences → 0).",
    "Фермерські: {}, %": "Private farms: {}, %", "Інші: {}, %": "Other: {}, %",
    "Інші користувачі: {}, од.": "Other users: {}",
    "Середня частка фермерських, %": "Mean share, private farms, %",
    "Середня частка інших, %": "Mean share, other enterprises, %",
    "Співвідношення інші / фермерські": "Ratio other / private farms",
    "Співвідношення інші / фермерські за технологіями (23 області разом): див. рядок вище, H/B … M/G":
        "Ratio other / private farms by technology (23 oblasts combined): see the row above, H/B … M/G",
    "Медіана співвідношення за областями": "Median ratio across oblasts",
    "Областей зі співвідношенням > 1": "Oblasts with a ratio > 1",
    "Мінімум співвідношення": "Minimum ratio", "Максимум співвідношення": "Maximum ratio",
    "Критерій Вілкоксона, p (Python)": "Wilcoxon test, p (Python)",
    # --- Factors
    "Чинники за областями (розрахунок)": "Factors by oblast (calculation)",
    "Порожньо – значення приховано Держстатом. Кап. інвестиції – середнє 2023–2025 на 1 підприємство.":
        "Empty: the value is kept confidential by Derzhstat. Capital investment: mean of 2023–2025 per enterprise.",
    "Частка ≥ 1000 га, %": "Share ≥ 1000 ha, %", "Частка < 50 га, %": "Share < 50 ha, %",
    "Тракторів на 1 підприємство": "Tractors per enterprise",
    "Частка тракторів > 100 к. с., %": "Share of tractors > 100 hp, %",
    "Роздавачів кормів на 100 тракторів": "Feed distributors per 100 tractors",
    "Продуктивність праці 2025": "Labour productivity 2025",
    "Кап. інвестиції на 1 підприємство, тис. грн": "Capital investment per enterprise, thousand UAH",
    "Інтенсивність бойових дій (частка громад)": "War intensity (share of hromadas)",
    "Індекс рослинницьких": "Crop index", "Індекс тваринницьких": "Livestock index",
    "Рослинницький, якщо прифронтова": "Crop index if frontline", "Рослинницький, якщо інша": "Crop index if other",
    "Тваринницький, якщо прифронтова": "Livestock index if frontline",
    "Тваринницький, якщо інша": "Livestock index if other",
    "Медіана": "Median", "Манн – Вітні, p (Python)": "Mann–Whitney, p (Python)",
    # --- Correlation_ranks, Correlations
    "Допоміжне: ранги для кореляції Спірмена (попарне вилучення пропусків)":
        "Auxiliary: ranks for the Spearman correlation (pairwise deletion of missing values)",
    "Для кожної пари: y і x лишаються, лише якщо обидва числа; середній ранг серед наявних.":
        "For each pair, y and x are kept only if both are numbers; mean rank among the available values.",
    "Рангова кореляція Спірмена": "Spearman rank correlation",
    "rho = CORREL(рангів); t = rho·√((n−2)/(1−rho²)); p = TDIST(|t|; n−2; 2). q (Бенджаміні – Гохберг) – з Python.":
        "rho = CORREL(ranks); t = rho·√((n−2)/(1−rho²)); p = TDIST(|t|, n−2, 2). q (Benjamini–Hochberg) comes from "
        "Python.",
    "Залежна змінна": "Dependent variable", "Чинник": "Factor", "ранг x": "rank of x", "ранг y": "rank of y",
    "Часткові кореляції (Python, ранги):": "Partial correlations (Python, ranks):",
    # --- Clusters_Python
    "Кластери (метод Ворда, k = 3) – результат Python, не формули":
        "Clusters (Ward's method, k = 3): Python results, not formulas",
    "scripts/compute_regional.py; стійкість – частка спільних потраплянь у бутстрепі. Табл. 3 – медіанні профілі.":
        "scripts/compute_regional.py; stability = share of bootstrap runs in which the members fall together. "
        "Table 3 gives the median profiles.",
    "Кластер": "Cluster", "k-середніх": "k-means", "Стійкість членства": "Membership stability",
    # --- Fig1, Fig2_LQ, Fig3 and the image of Figure 2
    "LQ = 1, вертикаль": "LQ = 1, vertical", "LQ = 1, горизонталь": "LQ = 1, horizontal",
    "Індекс рослинницьких технологій (середній LQ)": "Crop technology index (mean LQ)",
    "Індекс тваринницьких технологій (середній LQ)": "Livestock technology index (mean LQ)",
    "Рис. 1. Області за індексами рослинницьких і тваринницьких технологій, 2025":
        "Figure 1. Oblasts by crop and livestock technology indices, 2025",
    "Пунктир – LQ = 1. Колір точок задано за кластерами Python (не оновлюється формулами); підпис області можна "
    "перетягнути мишею.":
        "Dashed lines: LQ = 1. Point colours follow the Python clusters (not updated by formulas); oblast labels can be "
        "moved with the mouse.",
    "Рис. 2. Коефіцієнти локалізації цифрових технологій за областями і кластерами, 2025":
        "Figure 2. Location quotients of digital technologies by oblast and cluster, 2025",
    "Шкала: 0 – світлий, 1 – середній, ≥ 3 – темний. Значення – формули з аркуша LQ_індекси.":
        "Scale: 0 light, 1 medium, ≥ 3 dark. The values are formulas referring to the sheet LQ_indices.",
    "Коефіцієнт локалізації (обрізано на 3,0)": "Location quotient (capped at 3.0)",
    "Прифронтова (1/0)": "Frontline (1/0)",
    "Частка підприємств із площею угідь ≥ 1000 га, %": "Share of enterprises with ≥ 1000 ha of agricultural land, %",
    "Рис. 3. Частка великих підприємств і рослинницький індекс за областями, 2025":
        "Figure 3. Share of large enterprises and crop technology index by oblast, 2025",
    "Пунктир – LQ = 1. Прифронтові області – за аркушем Вх_чинники, стовпець I; підпис області можна перетягнути "
    "мишею.":
        "Dashed line: LQ = 1. Frontline oblasts: sheet In_factors, column I; oblast labels can be moved with the mouse.",
    # --- Notes
    "Регіональна диференціація цифрових технологій у с.-г. підприємствах України, 2025: вихідні дані, розрахунки і "
    "діаграми. Книгу генерує scripts/build_charts_xlsx.py – ручні зміни буде перезаписано.":
        "Regional differentiation of digital technologies in Ukrainian agricultural enterprises, 2025: input data, "
        "calculations and charts. The workbook is generated by scripts/build_charts_xlsx.py; manual changes will be "
        "overwritten.",
    "Джерело даних: Державна служба статистики України, банк даних stat.gov.ua (SDMX API), вивантаження 09.10.2026.":
        "Data source: State Statistics Service of Ukraine (Derzhstat), data bank stat.gov.ua (SDMX API), downloaded "
        "09.10.2026.",
    "Кольори: синій шрифт – вхідні дані Держстату і параметри; чорний – формули; сірий курсив – значення, пораховані в "
    "Python (кластери, тести Манна – Вітні і Вілкоксона, часткові кореляції, поправка Бенджаміні – Гохберга).":
        "Colours: blue font for Derzhstat input data and parameters; black for formulas; grey italics for values "
        "computed in Python (clusters, Mann–Whitney and Wilcoxon tests, partial correlations, Benjamini–Hochberg "
        "correction).",
    "Порядок розрахунку: Вх_користувачі / Вх_фермерські → Користувачі / Ферм_користувачі (відновлення «c») → "
    "Знаменники → Частки → LQ_індекси → Нерівномірність, Фермерські_розрив, Чинники → Кореляції → Рис1–Рис3.":
        "Order of calculation: In_users / In_private_farms → Users / Farm_users (“c” cells restored) → Denominators → "
        "Shares → LQ_indices → Inequality, Farm_gap, Factors → Correlations → Fig1–Fig3.",
    "Частки – оцінки: чисельник і знаменник з різних обстежень (див. README.uk.md).":
        "Shares are estimates: the numerator and the denominator come from different surveys (see README.md).",
    "Безпека (Вх_чинники, стовпці I–K): прифронтова область має хоча б одну громаду з активними бойовими діями або "
    "окупацією у 2025 р. за Переліком (наказ Мінрозвитку № 376 зі змінами № 1151); інтенсивність = частка таких громад "
    "серед усіх громад області (Кодифікатор КАТОТТГ).":
        "Security (In_factors, columns I–K): a frontline oblast has at least one hromada (territorial community) with "
        "active hostilities or occupation in 2025 according to the official List (Ministry for Development Order "
        "No. 376 as amended by No. 1151); intensity = share of such hromadas among all hromadas of the oblast (KATOTTG "
        "codifier).",
    "Діаграми: кожна група маркерів (кластер / прифронтові та інші) – окремий ряд, його назва стоїть у легенді; "
    "перекриття підписів можна виправити перетягуванням. Колір точок задано під час генерації (кластер Python / група "
    "безпеки) і формулами не оновлюється.":
        "Charts: each group of markers (cluster / frontline and other) is a separate series named in the legend; "
        "overlapping labels can be moved by dragging. Point colours are set when the workbook is generated (Python "
        "cluster / security group) and are not updated by formulas.",
    "Формули перераховуються під час відкриття файлу в Excel (fullCalcOnLoad).":
        "Formulas are recalculated when the file is opened in Excel (fullCalcOnLoad).",
}
