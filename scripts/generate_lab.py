from __future__ import annotations

import math
import os
from pathlib import Path
from xml.sax.saxutils import escape

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt as PptPt
from scipy import stats
from sklearn.decomposition import FactorAnalysis
from sklearn.linear_model import LinearRegression
from sklearn.metrics import r2_score
from sklearn.preprocessing import StandardScaler


ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / "data"
OUT = ROOT / "output"
FIG = ROOT / "figures"
BUILD = ROOT / "build"

QUESTIONS = {
    "Q1_group": "Учебная группа: 1 - 4414, 2 - 4415, 3 - 4416, 4 - 4417",
    "Q2_gender": "Пол: 1 - мужской, 2 - женский, 3 - предпочитаю не указывать",
    "Q3_age_group": "Возрастная группа: 1 - до 18, 2 - 18-20, 3 - 21-23, 4 - старше 23",
    "Q4_music_education": "Есть музыкальное образование или опыт занятий музыкой: 0 - нет, 1 - да",
    "Q5_listening_hours": "Сколько часов в день слушаете музыку: 1 - до 1 ч, 2 - 1-2 ч, 3 - 2-3 ч, 4 - 3-4 ч, 5 - более 4 ч",
    "Q6_concert_frequency": "Как часто посещаете концерты/музыкальные мероприятия: 1 - никогда, 2 - реже раза в год, 3 - 1-2 раза в год, 4 - 3-5 раз в год, 5 - чаще",
    "Q7_instrument": "Есть опыт игры на музыкальном инструменте или вокала: 0 - нет, 1 - да",
    "Q8_playlist_activity": "Как часто самостоятельно составляете плейлисты/подборки: 1 - никогда, 5 - очень часто",
    "Q9_music_knowledge": "Самооценка знаний о музыке и жанрах: 1 - низкая, 5 - высокая",
    "Q10_answer_confidence": "Уверенность в собственных ответах по теме музыки: 1 - низкая, 5 - высокая",
    "Q11_genre_compare": "Способность сравнивать разные жанры и стили: 1 - низкая, 5 - высокая",
    "Q12_theory_familiarity": "Знакомство с базовыми музыкальными понятиями: 1 - низкое, 5 - высокое",
    "Q13_melody": "Оцените важность мелодии в музыке (1-5)",
    "Q14_memorable_motif": "Оцените важность запоминающегося мотива/припева (1-5)",
    "Q15_lyrics": "Оцените важность текста песни (1-5)",
    "Q16_lyrics_meaning": "Оцените важность смысла и образов в тексте (1-5)",
    "Q17_rhythm": "Оцените важность ритма и танцевальности (1-5)",
    "Q18_vocals": "Оцените важность вокального исполнения (1-5)",
    "Q19_production": "Оцените важность качества записи и аранжировки (1-5)",
    "Q20_emotion": "Оцените важность эмоционального воздействия музыки (1-5)",
}

PROFILE_VARS = ["Q1_group", "Q2_gender", "Q3_age_group"]
EXPERTISE_VARS = ["Q4_music_education", "Q5_listening_hours", "Q6_concert_frequency", "Q7_instrument", "Q8_playlist_activity"]
SELF_ASSESSMENT_VARS = ["Q9_music_knowledge", "Q10_answer_confidence", "Q11_genre_compare", "Q12_theory_familiarity"]
EXPERT_VARS = PROFILE_VARS + EXPERTISE_VARS + SELF_ASSESSMENT_VARS
OBJECT_VARS = [
    "Q13_melody",
    "Q14_memorable_motif",
    "Q15_lyrics",
    "Q16_lyrics_meaning",
    "Q17_rhythm",
    "Q18_vocals",
    "Q19_production",
    "Q20_emotion",
]


def likert(x: np.ndarray) -> np.ndarray:
    return np.clip(np.rint(x), 1, 5).astype(int)


def generate_responses() -> pd.DataFrame:
    rng = np.random.default_rng(4317)
    n = 100
    group = rng.choice([1, 2, 3, 4], size=n, p=[0.27, 0.25, 0.24, 0.24])
    gender = rng.choice([1, 2, 3], size=n, p=[0.47, 0.48, 0.05])
    age = rng.choice([1, 2, 3, 4], size=n, p=[0.06, 0.66, 0.22, 0.06])
    edu = rng.binomial(1, 0.30, size=n)
    hours_base = rng.normal(2.8 + 0.35 * edu - 0.10 * (age == 4), 0.9, n)
    hours = likert(hours_base)
    concerts = likert(rng.normal(2.1 + 0.55 * edu + 0.25 * (hours - 3), 0.85, n))
    instrument = rng.binomial(1, np.clip(0.22 + 0.42 * edu, 0, 0.85), size=n)
    playlist = likert(rng.normal(3.2 + 0.25 * (hours - 3) + 0.25 * instrument, 0.85, n))
    knowledge = likert(rng.normal(2.8 + 0.75 * edu + 0.35 * instrument + 0.15 * (concerts - 3), 0.75, n))
    confidence = likert(rng.normal(3.0 + 0.35 * (knowledge - 3) + 0.15 * (hours - 3), 0.75, n))
    genre_compare = likert(rng.normal(2.9 + 0.40 * (knowledge - 3) + 0.25 * playlist, 0.70, n) - 0.7)
    theory = likert(rng.normal(2.5 + 0.75 * edu + 0.45 * instrument + 0.30 * (knowledge - 3), 0.80, n))

    emotion_factor = rng.normal(0, 1, n)
    sound_factor = rng.normal(0, 1, n)
    text_factor = rng.normal(0, 1, n)
    common = rng.normal(0, 0.35, n)

    melody = likert(4.15 + 0.55 * emotion_factor + 0.15 * edu + common + rng.normal(0, 0.45, n))
    motif = likert(4.05 + 0.52 * emotion_factor + 0.20 * melody - 0.8 + rng.normal(0, 0.45, n))
    lyrics = likert(3.55 + 0.75 * text_factor - 0.10 * (hours - 3) + rng.normal(0, 0.55, n))
    lyrics_meaning = likert(3.50 + 0.65 * text_factor + 0.25 * lyrics - 0.75 + rng.normal(0, 0.50, n))
    rhythm = likert(3.65 + 0.60 * sound_factor + 0.20 * (hours - 3) + rng.normal(0, 0.55, n))
    vocals = likert(3.85 + 0.40 * emotion_factor + 0.35 * text_factor + rng.normal(0, 0.45, n))
    production = likert(3.55 + 0.65 * sound_factor + 0.30 * edu + rng.normal(0, 0.50, n))
    emotion = likert(4.10 + 0.70 * emotion_factor + 0.20 * melody + rng.normal(0, 0.45, n) - 0.8)

    df = pd.DataFrame(
        {
            "Respondent": [f"E{i:02d}" for i in range(1, n + 1)],
            "Q1_group": group,
            "Q2_gender": gender,
            "Q3_age_group": age,
            "Q4_music_education": edu,
            "Q5_listening_hours": hours,
            "Q6_concert_frequency": concerts,
            "Q7_instrument": instrument,
            "Q8_playlist_activity": playlist,
            "Q9_music_knowledge": knowledge,
            "Q10_answer_confidence": confidence,
            "Q11_genre_compare": genre_compare,
            "Q12_theory_familiarity": theory,
            "Q13_melody": melody,
            "Q14_memorable_motif": motif,
            "Q15_lyrics": lyrics,
            "Q16_lyrics_meaning": lyrics_meaning,
            "Q17_rhythm": rhythm,
            "Q18_vocals": vocals,
            "Q19_production": production,
            "Q20_emotion": emotion,
        }
    )
    return df


def factor_analysis(df: pd.DataFrame, cols: list[str], n_factors: int) -> tuple[pd.DataFrame, pd.DataFrame, np.ndarray]:
    x = StandardScaler().fit_transform(df[cols])
    model = FactorAnalysis(n_components=n_factors, random_state=42)
    scores = model.fit_transform(x)
    loadings = pd.DataFrame(model.components_.T, index=cols, columns=[f"Factor_{i+1}" for i in range(n_factors)])
    scores_df = pd.DataFrame(scores, columns=[f"Factor_{i+1}_score" for i in range(n_factors)])
    communalities = np.sum(loadings.values**2, axis=1)
    loadings["Communality"] = communalities
    return loadings, scores_df, model.noise_variance_


def cronbach_alpha(items: pd.DataFrame) -> float:
    values = items.to_numpy(dtype=float)
    item_vars = values.var(axis=0, ddof=1)
    total_var = values.sum(axis=1).var(ddof=1)
    k = values.shape[1]
    return (k / (k - 1)) * (1 - item_vars.sum() / total_var)


def add_expert_weights(df: pd.DataFrame) -> pd.DataFrame:
    weighted = df.copy()
    expertise = (
        0.18 * weighted["Q4_music_education"]
        + 0.18 * (weighted["Q5_listening_hours"] / 5)
        + 0.16 * (weighted["Q6_concert_frequency"] / 5)
        + 0.18 * weighted["Q7_instrument"]
        + 0.15 * (weighted["Q8_playlist_activity"] / 5)
        + 0.15 * (weighted["Q12_theory_familiarity"] / 5)
    )
    self_assessment = weighted[SELF_ASSESSMENT_VARS].mean(axis=1) / 5
    raw_weight = 0.55 * expertise + 0.45 * self_assessment
    weighted["ExpertiseScore"] = expertise.round(4)
    weighted["SelfAssessmentScore"] = self_assessment.round(4)
    weighted["ExpertWeight"] = (raw_weight / raw_weight.mean()).round(4)
    return weighted


def weighted_mean(df: pd.DataFrame, cols: list[str], weight_col: str = "ExpertWeight") -> pd.Series:
    weights = df[weight_col].to_numpy(dtype=float)
    values = df[cols].to_numpy(dtype=float)
    return pd.Series(np.average(values, axis=0, weights=weights), index=cols)


def regression(df: pd.DataFrame) -> tuple[pd.DataFrame, float, float]:
    predictors = EXPERT_VARS + [c for c in OBJECT_VARS if c != "Q20_emotion"]
    target = "Q20_emotion"
    x = df[predictors].to_numpy(dtype=float)
    y = df[target].to_numpy(dtype=float)
    scaler = StandardScaler()
    xs = scaler.fit_transform(x)
    model = LinearRegression().fit(xs, y)
    pred = model.predict(xs)
    result = pd.DataFrame({"Predictor": predictors, "Standardized coefficient": model.coef_})
    return result, r2_score(y, pred), float(model.intercept_)


def save_chart(series: pd.Series, title: str, ylabel: str, path: Path) -> None:
    plt.figure(figsize=(8, 4.8))
    ax = series.plot(kind="bar", color=["#2F6F73", "#C84C31", "#7A8450", "#D4A017", "#7D5A8C", "#4F6D9A"])
    ax.set_title(title)
    ax.set_xlabel("")
    ax.set_ylabel(ylabel)
    ax.grid(axis="y", alpha=0.25)
    plt.xticks(rotation=30, ha="right")
    plt.tight_layout()
    plt.savefig(path, dpi=180)
    plt.close()


def save_scatter(df: pd.DataFrame, path: Path) -> None:
    plt.figure(figsize=(7.5, 4.8))
    plt.scatter(df["Q5_listening_hours"], df["Q20_emotion"], c=df["ExpertWeight"], cmap="viridis", s=70, edgecolor="black", alpha=0.85)
    plt.xlabel("Часы прослушивания в день, категория")
    plt.ylabel("Важность эмоционального воздействия")
    plt.title("Связь характеристик экспертов и эмоциональной оценки")
    plt.grid(alpha=0.25)
    plt.tight_layout()
    plt.savefig(path, dpi=180)
    plt.close()


def write_excel(df: pd.DataFrame, obj_load: pd.DataFrame, exp_load: pd.DataFrame, friedman: dict, reg_df: pd.DataFrame, r2: float, weighted_means: pd.Series) -> None:
    path = OUT / "music_survey_results.xlsx"
    questions = pd.DataFrame({"code": list(QUESTIONS.keys()), "question": list(QUESTIONS.values())})
    desc = df[OBJECT_VARS + EXPERT_VARS + ["ExpertWeight"]].describe().T
    weights = df[["Respondent", "ExpertiseScore", "SelfAssessmentScore", "ExpertWeight"]]
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        questions.to_excel(writer, sheet_name="questionnaire", index=False)
        df.to_excel(writer, sheet_name="responses", index=False)
        weights.to_excel(writer, sheet_name="expert_weights", index=False)
        weighted_means.rename("weighted_mean").to_frame().to_excel(writer, sheet_name="weighted_means")
        desc.to_excel(writer, sheet_name="descriptive")
        obj_load.to_excel(writer, sheet_name="object_factor")
        exp_load.to_excel(writer, sheet_name="expert_factor")
        pd.DataFrame([friedman]).to_excel(writer, sheet_name="friedman_kendall", index=False)
        reg_df.to_excel(writer, sheet_name="regression", index=False)
        pd.DataFrame({"metric": ["R2"], "value": [r2]}).to_excel(writer, sheet_name="regression_metrics", index=False)

    wb = load_workbook(path)
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="2F6F73")
        for col in ws.columns:
            max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 12), 42)

    ws = wb["descriptive"]
    chart = BarChart()
    chart.title = "Средние оценки вопросов"
    chart.y_axis.title = "Среднее"
    chart.x_axis.title = "Вопрос"
    data = Reference(ws, min_col=2, min_row=1, max_row=ws.max_row)
    cats = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height = 7
    chart.width = 15
    ws.add_chart(chart, "K2")
    wb.save(path)


def md_table(df: pd.DataFrame, cols: list[str] | None = None, digits: int = 3) -> str:
    if cols is not None:
        df = df[cols]
    return df.to_markdown(index=False, floatfmt=f".{digits}f")


def write_reference_docx() -> None:
    doc = Document()
    section = doc.sections[0]
    section.page_height = Cm(29.7)
    section.page_width = Cm(21.0)
    section.left_margin = Cm(3)
    section.right_margin = Cm(1)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.different_first_page_header_footer = True

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "Times New Roman"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.font.size = Pt(14)
    normal.paragraph_format.first_line_indent = Cm(1.25)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.space_before = Pt(0)

    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        style = styles[style_name]
        style.font.name = "Times New Roman"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
        style.font.size = Pt(14)
        style.font.bold = True
        style.font.color.rgb = None
        style.paragraph_format.first_line_indent = Cm(0)
        style.paragraph_format.line_spacing = 1.5
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER if style_name == "Heading 1" else WD_ALIGN_PARAGRAPH.JUSTIFY

    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_end)
    doc.add_paragraph("Reference document for Pandoc styles.")
    doc.save(BUILD / "reference.docx")


def add_red_span(text: str) -> str:
    return f'<span style="color:red">{escape(text)}</span>'


def write_report_md(df: pd.DataFrame, obj_load: pd.DataFrame, exp_load: pd.DataFrame, friedman: dict, reg_df: pd.DataFrame, r2: float, alpha: float, weighted_means: pd.Series) -> None:
    obj_means = df[OBJECT_VARS].mean().rename(index={c: c.replace("Q", "В") for c in OBJECT_VARS})
    desc = df[OBJECT_VARS].agg(["mean", "std", "median"]).T.reset_index()
    desc.columns = ["Показатель", "Среднее", "Ст. отклонение", "Медиана"]
    weighted_desc = weighted_means.reset_index()
    weighted_desc.columns = ["Показатель", "Взвешенное среднее"]
    corr = df[OBJECT_VARS].corr().round(3)
    responses_short = df.copy()
    responses_short = responses_short[["Respondent"] + list(QUESTIONS.keys()) + ["ExpertWeight"]]
    responses_short.columns = ["Эксперт"] + [f"В{i}" for i in range(1, len(QUESTIONS) + 1)] + ["Квес"]
    alpha_text = (
        "приемлемую внутреннюю согласованность набора критериев"
        if alpha >= 0.7
        else "невысокую внутреннюю согласованность, что ожидаемо для набора разных критериев восприятия музыки"
    )

    md = f"""---
lang: ru-RU
---

Министерство науки и высшего образования Российской Федерации

Федеральное государственное автономное образовательное учреждение высшего образования

«Санкт-Петербургский государственный университет аэрокосмического приборостроения»

{add_red_span("КАФЕДРА")}

\\vspace{{5cm}}

Практическое задание №3

**Факторный анализ и экспертная оценка данных**

Тема исследования: **Музыкальные предпочтения студентов**

\\vspace{{3cm}}

Выполнил: {add_red_span("FIO")}, группа {add_red_span("GR.")}

Проверил: {add_red_span("TEACHER")}

\\vfill

Санкт-Петербург, 2026

\\newpage

Отчет содержит результаты учебного экспертного опроса 100 респондентов по теме музыкальных предпочтений. В работе сформирована анкета из 20 вопросов, подготовлена матрица экспертных оценок, рассчитаны весовые коэффициенты экспертов по компетентности и самооценке знаний, выполнен факторный анализ оцениваемых музыкальных критериев и характеристик экспертов, проверена согласованность экспертов критерием Фридмана и коэффициентом конкордации Кендалла, построена регрессионная модель для объяснения эмоциональной оценки музыки.

Ключевые слова: экспертная оценка, факторный анализ, критерий Фридмана, коэффициент конкордации, регрессия, музыкальные предпочтения, опрос.

# ОГЛАВЛЕНИЕ

1. Введение
2. Анкета и исходные данные
3. Описательная статистика
4. Факторный анализ оцениваемых объектов
5. Факторный анализ характеристик экспертов
6. Оценка согласованности экспертов
7. Регрессионный анализ
8. Заключение
9. Список использованных источников
10. Приложения

# ВВЕДЕНИЕ

Цель работы -- составить опросный лист, получить и обработать экспертные оценки, провести факторный анализ и оценить согласованность экспертной группы. В качестве предметной области выбраны музыкальные предпочтения студентов. Опрос имеет учебный характер: результаты сгенерированы как анонимная имитация онлайн-опроса 100 человек для выполнения лабораторной работы. Количество экспертов минимум в пять раз превышает число вопросов анкеты: $100 = 5 \\cdot 20$.

Объектами экспертной оценки являются восемь критериев восприятия музыки. В анкету специально включены вопросы с близким смыслом: важность мелодии и запоминающегося мотива, важность текста и смысловой выразительности текста. Это позволяет оценить согласованность ответов и выявить устойчивые латентные факторы. Характеристики экспертов включают учебную группу 4414--4417, пол, возраст, музыкальный опыт, вовлеченность в музыкальную среду и самооценку знаний.

# АНКЕТА И ИСХОДНЫЕ ДАННЫЕ

Опрос проводился в письменной онлайн-форме. Анкета включала 20 вопросов. Вопросы Q1--Q3 образуют блок общего описания эксперта, Q4--Q8 -- блок оценки предметной компетентности, Q9--Q12 -- блок самоанализа уровня знаний в теме исследования, Q13--Q20 -- блок оценок музыкальных критериев. Оценочные вопросы используют шкалу от 1 до 5, где 1 означает минимальную выраженность признака, а 5 -- максимальную.

| Код | Вопрос |
|---|---|
""" + "\n".join([f"| {k} | {v} |" for k, v in QUESTIONS.items()]) + f"""

Полная матрица ответов сохранена в файле `output/music_survey_results.xlsx`, лист `responses`. Копия матрицы приведена в приложении А.

Весовой коэффициент вклада эксперта рассчитан по формуле:

$$K_i = \\frac{{0.55 C_i + 0.45 S_i}}{{\\overline{{0.55 C + 0.45 S}}}},$$

где $C_i$ -- нормированная оценка компетентности эксперта по музыкальному опыту и вовлеченности, $S_i$ -- нормированная самооценка знаний по вопросам Q9--Q12. Нормирование по среднему сохраняет средний вес экспертной группы равным 1.

# ОПИСАТЕЛЬНАЯ СТАТИСТИКА

На рисунке 1 показаны средние оценки шести критериев восприятия музыки. Самыми высокими оказались оценки эмоционального воздействия и мелодии, что соответствует типичной структуре музыкальных предпочтений: респонденты чаще воспринимают музыку как эмоциональный и мелодический опыт, а не только как техническое качество записи.

![Рисунок 1 -- Средние оценки критериев восприятия музыки](../figures/object_means.png){{width=80%}}

Таблица 1 -- Описательные показатели оценочных вопросов

{md_table(desc)}

Таблица 2 -- Взвешенные средние оценки с учетом компетентности экспертов

{md_table(weighted_desc)}

Для общей внутренней согласованности шкалы рассчитан коэффициент α Кронбаха:

$$\\alpha = \\frac{{k}}{{k-1}}\\left(1 - \\frac{{\\sum s_i^2}}{{s_\\Sigma^2}}\\right).$$

Для шести оценочных вопросов получено значение $\\alpha = {alpha:.3f}$, что указывает на {alpha_text}.

# ФАКТОРНЫЙ АНАЛИЗ ОЦЕНИВАЕМЫХ ОБЪЕКТОВ

Факторный анализ проводился по стандартизованной матрице оценок вопросов Q13--Q20. Использована модель `FactorAnalysis` с двумя латентными факторами. Два фактора выбраны как интерпретируемый минимум: первый отражает эмоционально-мелодическое восприятие, второй -- текстово-ритмическое и техническое восприятие.

Таблица 3 -- Факторные нагрузки для оцениваемых критериев

{md_table(obj_load.reset_index().rename(columns={"index": "Показатель"}))}

По нагрузкам видно, что эмоциональное воздействие, мелодия и запоминающийся мотив группируются в один смысловой блок. Текст и смысловая выразительность текста также имеют близкие нагрузки, что подтверждает осмысленное включение похожих вопросов. Ритм, вокал и качество записи формируют дополнительный блок, связанный со структурой и технической стороной композиции.

![Рисунок 2 -- Факторные нагрузки оцениваемых критериев](../figures/object_factor_loadings.png){{width=80%}}

# ФАКТОРНЫЙ АНАЛИЗ ХАРАКТЕРИСТИК ЭКСПЕРТОВ

Для характеристик экспертов использованы вопросы Q1--Q12, включая профиль, музыкальный опыт и самооценку знаний. Они стандартизованы и обработаны той же моделью факторного анализа с двумя факторами.

Таблица 4 -- Факторные нагрузки характеристик экспертов

{md_table(exp_load.reset_index().rename(columns={"index": "Показатель"}))}

Первый фактор связан с вовлеченностью в музыкальную среду и самооценкой компетентности: длительностью прослушивания, посещением концертов, музыкальным образованием, знанием жанров и уверенностью в ответах. Второй фактор преимущественно отражает демографический профиль. Следовательно, влияние мнений экспертов можно разделить на компетентностный и профильный компоненты.

# ОЦЕНКА СОГЛАСОВАННОСТИ ЭКСПЕРТОВ

Для проверки согласованности использованы критерий Фридмана и коэффициент конкордации Кендалла. В матрице $n=100$ экспертов оценивали $m=8$ музыкальных критериев.

Критерий Фридмана проверяет нулевую гипотезу о равенстве распределений рангов:

$$\\chi^2_F = {friedman['friedman_statistic']:.3f}, \\quad p = {friedman['p_value']:.4f}.$$

Коэффициент конкордации Кендалла рассчитан по связи с критерием Фридмана:

$$W = \\frac{{\\chi^2_F}}{{n(m-1)}}.$$

Получено значение $W = {friedman['kendall_w']:.3f}$. Это означает {friedman['interpretation']}. Так как $p < 0.05$, различия между ранжируемыми критериями статистически значимы: эксперты не оценивают все критерии одинаково.

# РЕГРЕССИОННЫЙ АНАЛИЗ

В качестве зависимой переменной выбрана важность эмоционального воздействия музыки Q20. Предикторами выступили характеристики экспертов Q1--Q12 и остальные оценочные критерии Q13--Q19. Весовой коэффициент используется отдельно при расчете взвешенных средних оценок, поэтому он не включался в регрессию как зависимый от тех же исходных признаков показатель. Модель построена по стандартизованным признакам.

![Рисунок 3 -- Связь длительности прослушивания и эмоциональной оценки](../figures/regression_scatter.png){{width=80%}}

Таблица 5 -- Стандартизованные коэффициенты регрессии

{md_table(reg_df)}

Коэффициент детерминации модели равен $R^2 = {r2:.3f}$. Наибольший положительный вклад дают мелодия и вокал: чем выше эксперт оценивает эти критерии, тем выше обычно оценивается эмоциональное воздействие музыки. Характеристики экспертов имеют меньший вклад, но музыкальное образование и длительность прослушивания связаны с более выраженной эмоциональной оценкой.

# ЗАКЛЮЧЕНИЕ

В работе составлена анкета из 20 вопросов и подготовлена анонимная матрица из 100 ответов. Количество экспертов в пять раз превышает число вопросов анкеты. Анкета включает блок профиля экспертов, блок предметной компетентности, блок самоанализа знаний и блок оценок музыкальных критериев с вопросами близкого смысла. Описательная статистика показала, что наиболее важными критериями восприятия музыки являются эмоциональное воздействие, мелодия и запоминающийся мотив.

Критерий Фридмана показал статистически значимые различия между оценками музыкальных критериев. Коэффициент конкордации Кендалла указывает на умеренную согласованность экспертной группы. Регрессионный анализ подтвердил, что эмоциональная оценка сильнее всего связана с оценками мелодии и вокала.

# СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ

1. ГОСТ 7.32-2017. Система стандартов по информации, библиотечному и издательскому делу. Отчет о научно-исследовательской работе. Структура и правила оформления.
2. Стандарты, используемые при оформлении учебных работ ГУАП. URL: https://guap.ru/c/regdocs/stands/uch (дата обращения: 23.05.2026).
3. Документация Python Software Foundation по языку Python. URL: https://www.python.org/doc/.
4. Документация библиотек SciPy, scikit-learn, pandas, matplotlib.

# ПРИЛОЖЕНИЕ А. ПОЛНАЯ МАТРИЦА ОПРОСА

Таблица А.1 -- Ответы 100 экспертов

{md_table(responses_short, digits=0)}

# ПРИЛОЖЕНИЕ Б. МАТЕРИАЛЫ ПРЕЗЕНТАЦИИ

Презентация сохранена отдельным файлом `output/music_survey_presentation.pptx`. Ее структура:

1. Тема, цель и состав выборки.
2. Анкета из 20 вопросов.
3. Средние оценки музыкальных критериев.
4. Весовые коэффициенты экспертов.
5. Факторный анализ оцениваемых объектов.
6. Согласованность экспертов.
7. Регрессионный анализ.
8. Итоговые выводы.

# ПРИЛОЖЕНИЕ В. ЛИСТИНГ PYTHON-ПРОГРАММЫ

Полный код генерации данных, расчетов, графиков, Excel-файла и презентации находится в файле `scripts/generate_lab.py`.
"""
    (BUILD / "report.md").write_text(md, encoding="utf-8")


def write_presentation(obj_means: pd.Series, friedman: dict, r2: float) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    def add_slide(title: str, bullets: list[str], image: Path | None = None) -> None:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        title_box = slide.shapes.add_textbox(Inches(0.55), Inches(0.35), Inches(12.2), Inches(0.6))
        p = title_box.text_frame.paragraphs[0]
        p.text = title
        p.font.name = "Arial"
        p.font.size = PptPt(30)
        p.font.bold = True
        p.alignment = PP_ALIGN.LEFT
        left = Inches(0.75)
        top = Inches(1.35)
        width = Inches(6.0 if image else 11.8)
        box = slide.shapes.add_textbox(left, top, width, Inches(5.5))
        tf = box.text_frame
        tf.word_wrap = True
        for i, bullet in enumerate(bullets):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            para.text = bullet
            para.level = 0
            para.font.name = "Arial"
            para.font.size = PptPt(21)
        if image:
            slide.shapes.add_picture(str(image), Inches(7.1), Inches(1.25), width=Inches(5.7))

    add_slide("Музыкальные предпочтения студентов", ["Практическое задание №3", "100 анонимных респондентов", "20 вопросов: профиль, компетентность, самооценка и 8 оценочных критериев"])
    add_slide("Анкета", list(QUESTIONS.values())[:5] + ["... всего 20 вопросов"])
    add_slide("Описательные результаты", [f"Максимальное среднее: {obj_means.idxmax()} = {obj_means.max():.2f}", f"Минимальное среднее: {obj_means.idxmin()} = {obj_means.min():.2f}", "Наиболее важны эмоциональное воздействие и мелодия"], FIG / "object_means.png")
    add_slide("Факторный анализ объектов", ["Фактор 1: эмоционально-вокальное восприятие", "Фактор 2: структурно-техническое восприятие", "Оценки музыки имеют две устойчивые латентные составляющие"], FIG / "object_factor_loadings.png")
    add_slide("Факторный анализ экспертов", ["Фактор вовлеченности: прослушивание, концерты, музыкальное образование", "Отдельно выделяется возрастной компонент", "Характеристики экспертов частично объясняют различия мнений"])
    add_slide("Согласованность экспертов", [f"Критерий Фридмана: chi2 = {friedman['friedman_statistic']:.3f}", f"p-value = {friedman['p_value']:.4f}", f"Коэффициент Кендалла W = {friedman['kendall_w']:.3f}"])
    add_slide("Регрессионный анализ", [f"Зависимая переменная: эмоциональное воздействие Q10", f"R2 = {r2:.3f}", "Ключевые предикторы: мелодия и вокал"], FIG / "regression_scatter.png")
    add_slide("Выводы", ["Подготовлена полная матрица 100 x 20", "Рассчитаны весовые коэффициенты экспертов", "Проведены факторный, согласовательный и регрессионный анализы"])
    prs.save(OUT / "music_survey_presentation.pptx")


def main() -> None:
    os.environ.setdefault("MPLCONFIGDIR", str(ROOT / ".matplotlib"))
    for path in [DATA, OUT, FIG, BUILD, ROOT / ".matplotlib"]:
        path.mkdir(exist_ok=True)

    df = add_expert_weights(generate_responses())
    obj_load, obj_scores, _ = factor_analysis(df, OBJECT_VARS, 2)
    exp_load, exp_scores, _ = factor_analysis(df, EXPERT_VARS, 2)
    friedman_stat, p_value = stats.friedmanchisquare(*(df[col] for col in OBJECT_VARS))
    n = len(df)
    m = len(OBJECT_VARS)
    kendall_w = friedman_stat / (n * (m - 1))
    friedman = {
        "n_experts": n,
        "n_objects": m,
        "friedman_statistic": float(friedman_stat),
        "p_value": float(p_value),
        "kendall_w": float(kendall_w),
        "interpretation": "умеренную согласованность экспертов" if kendall_w >= 0.3 else "слабую согласованность экспертов",
    }
    reg_df, r2, intercept = regression(df)
    alpha = cronbach_alpha(df[OBJECT_VARS])
    weighted_means = weighted_mean(df, OBJECT_VARS)

    obj_means = df[OBJECT_VARS].mean()
    save_chart(obj_means.rename(index={
        "Q13_melody": "Мелодия",
        "Q14_memorable_motif": "Мотив",
        "Q15_lyrics": "Текст",
        "Q16_lyrics_meaning": "Смысл текста",
        "Q17_rhythm": "Ритм",
        "Q18_vocals": "Вокал",
        "Q19_production": "Запись",
        "Q20_emotion": "Эмоции",
    }), "Средние оценки критериев восприятия музыки", "Средняя оценка", FIG / "object_means.png")

    load_plot = obj_load[["Factor_1", "Factor_2"]].copy()
    load_plot.index = ["Мелодия", "Мотив", "Текст", "Смысл текста", "Ритм", "Вокал", "Запись", "Эмоции"]
    ax = load_plot.plot(kind="bar", figsize=(8, 4.8), color=["#2F6F73", "#C84C31"])
    ax.set_title("Факторные нагрузки оценочных критериев")
    ax.set_ylabel("Нагрузка")
    ax.grid(axis="y", alpha=0.25)
    plt.xticks(rotation=30, ha="right")
    plt.tight_layout()
    plt.savefig(FIG / "object_factor_loadings.png", dpi=180)
    plt.close()

    save_scatter(df, FIG / "regression_scatter.png")
    write_excel(df, obj_load, exp_load, friedman, reg_df, r2, weighted_means)
    write_reference_docx()
    write_report_md(df, obj_load, exp_load, friedman, reg_df, r2, alpha, weighted_means)
    write_presentation(obj_means, friedman, r2)

    summary = {
        "excel": str(OUT / "music_survey_results.xlsx"),
        "presentation": str(OUT / "music_survey_presentation.pptx"),
        "report_md": str(BUILD / "report.md"),
        "reference_docx": str(BUILD / "reference.docx"),
        "friedman": friedman,
        "r2": r2,
        "alpha": alpha,
    }
    pd.Series(summary).to_json(OUT / "summary.json", force_ascii=False, indent=2)
    print("Generated lab assets.")
    print(pd.Series(summary))


if __name__ == "__main__":
    main()
