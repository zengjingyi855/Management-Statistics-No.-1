import os
import pandas as pd
import numpy as np
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


file_path = r"D:\个人项目\管理统计第一节作业\data.xlsx"

df = pd.read_excel(file_path)

df.columns = df.columns.astype(str).str.strip()

rename_map = {
    "用户编号": "User_ID",
    "月访问次数": "Monthly_Visits",
    "月浏览时长": "Browsing_Time_Min",
    "月浏览时长（分钟）": "Browsing_Time_Min",
    "月消费金额": "Monthly_Spending",
    "月消费金额（元）": "Monthly_Spending",
    "满意度评分": "Satisfaction_Score"
}

df = df.rename(columns=rename_map)

cols = [
    "Monthly_Visits",
    "Browsing_Time_Min",
    "Monthly_Spending",
    "Satisfaction_Score"
]

missing_cols = [c for c in cols if c not in df.columns]

if missing_cols:
    raise ValueError(f"缺少以下列名：{missing_cols}。请检查 Excel 第一行表头是否正确。")

cn = {
    "Monthly_Visits": "月访问次数",
    "Browsing_Time_Min": "月浏览时长（分钟）",
    "Monthly_Spending": "月消费金额（元）",
    "Satisfaction_Score": "满意度评分"
}


def calculate_stats(s):
    x = pd.to_numeric(s, errors="coerce").dropna()
    n = len(x)

    if n < 2:
        raise ValueError("有效样本量不足，无法计算描述性统计指标。")

    mean = x.mean()
    median = x.median()
    mode_values = x.mode()
    mode = mode_values.iloc[0] if len(mode_values) > 0 else np.nan
    q1 = x.quantile(0.25)
    q3 = x.quantile(0.75)

    m2 = ((x - mean) ** 2).mean()
    m3 = ((x - mean) ** 3).mean()
    m4 = ((x - mean) ** 4).mean()

    sample_var = ((x - mean) ** 2).sum() / (n - 1)
    sample_std = np.sqrt(sample_var)

    value_counts = x.value_counts()
    fm = value_counts.max()

    skewness = m3 / (m2 ** 1.5) if m2 > 0 else np.nan
    kurtosis = m4 / (m2 ** 2) if m2 > 0 else np.nan
    excess_kurtosis = kurtosis - 3 if m2 > 0 else np.nan

    geometric_mean = np.exp(np.log(x).mean()) if (x > 0).all() else np.nan

    return {
        "样本量": n,
        "算术平均数": mean,
        "中位数": median,
        "众数": mode,
        "第一四分位数Q1": q1,
        "第三四分位数Q3": q3,
        "几何平均数": geometric_mean,
        "极差": x.max() - x.min(),
        "内距IQR": q3 - q1,
        "样本方差": sample_var,
        "样本标准差": sample_std,
        "平均差": np.abs(x - mean).mean(),
        "异众比率": 1 - fm / n,
        "变异系数": sample_std / mean if mean != 0 else np.nan,
        "偏态系数": skewness,
        "峰度系数": kurtosis,
        "超额峰度": excess_kurtosis
    }


result = pd.DataFrame({cn[c]: calculate_stats(df[c]) for c in cols}).T

result_display = result.copy()
result_display = result_display.round(4)

weighted_mean = np.average(
    pd.to_numeric(df["Monthly_Spending"], errors="coerce"),
    weights=pd.to_numeric(df["Monthly_Visits"], errors="coerce")
)


def set_font(run, font_name="宋体", size=11, bold=False, color=None):
    run.font.name = "Times New Roman"
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, bold=False, size=8, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(str(text))
    set_font(run, size=size, bold=bold, color=color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_paragraph(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(22)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    set_font(run, size=11)
    return p


def add_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run(text)
    set_font(run, font_name="黑体", size=14, bold=True, color=RGBColor(31, 78, 121))
    return p


def skew_text(v):
    if pd.isna(v):
        return "无法判断偏态特征"
    if v > 1:
        return "呈明显正偏态，说明右侧尾部较长，少数较高值对均值有明显拉动作用"
    if v > 0.5:
        return "呈中等程度正偏态，说明数据右侧尾部较长"
    if v > 0:
        return "呈轻微正偏态，说明数据略向右侧偏斜"
    if v < -1:
        return "呈明显负偏态，说明左侧尾部较长，较低值对均值有明显影响"
    if v < -0.5:
        return "呈中等程度负偏态，说明数据左侧尾部较长"
    if v < 0:
        return "呈轻微负偏态，说明数据略向左侧偏斜"
    return "接近对称分布"


def kurt_text(v):
    if pd.isna(v):
        return "无法判断峰度特征"
    if v > 1:
        return "超额峰度明显大于0，说明分布比正态分布更尖，尾部更厚，极端值影响较明显"
    if v > 0.5:
        return "超额峰度大于0，说明分布相对较尖，尾部相对较厚"
    if v > -0.5:
        return "超额峰度接近0，说明峰度与正态分布较为接近"
    return "超额峰度小于0，说明分布比正态分布更平缓，极端值影响相对较弱"


doc = Document()

section = doc.sections[0]
section.top_margin = Cm(2.2)
section.bottom_margin = Cm(2.2)
section.left_margin = Cm(2.2)
section.right_margin = Cm(2.2)

style = doc.styles["Normal"]
style.font.name = "Times New Roman"
style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
style.font.size = Pt(11)

title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run("模拟电商用户数据的描述性统计分析")
set_font(run, font_name="黑体", size=18, bold=True)

subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run("基于集中趋势、离散趋势与分布形态的统计描述")
set_font(run, font_name="宋体", size=11, color=RGBColor(90, 90, 90))

add_heading(doc, "一、数据说明")
add_paragraph(
    doc,
    "本文使用50名电商平台用户的月度消费行为模拟数据，变量包括月访问次数、月浏览时长、月消费金额和满意度评分。用户编号仅用于区分个体，不参与统计描述。本文主要从集中趋势、离散趋势和分布形态三个方面对数据进行分析。"
)

add_heading(doc, "二、统计指标的含义")
add_paragraph(
    doc,
    "集中趋势用于说明数据的一般水平，常用指标包括算术平均数、加权算术平均数、几何平均数、中位数、四分位数和众数。算术平均数利用全部数据信息，能够反映总体平均水平，但容易受到极端值影响；中位数是位置代表值，在偏态分布或存在极端值时更加稳健；众数反映出现次数最多的取值，更适合分类数据或等级数据。"
)
add_paragraph(
    doc,
    "离散趋势用于说明数据之间的差异程度，常用指标包括极差、内距、方差、标准差、平均差、异众比率和变异系数。极差反映最大值与最小值之间的跨度，但容易受到极端值影响；内距反映中间50%数据的波动；标准差反映数据围绕均值的平均偏离程度；变异系数消除了量纲影响，适合比较不同变量的相对离散程度。"
)
add_paragraph(
    doc,
    "分布形态主要通过偏态和峰度描述。偏态系数反映分布是否对称以及偏斜方向，偏态系数大于0表示右偏，小于0表示左偏。峰度系数反映分布的尖峭程度和尾部厚度。本文同时报告超额峰度，即峰度系数减去3，用于和正态分布进行比较。"
)

add_heading(doc, "三、描述性统计结果")

table = doc.add_table(rows=1, cols=len(result_display.columns) + 1)
table.alignment = WD_TABLE_ALIGNMENT.CENTER
table.style = "Table Grid"

headers = ["变量"] + list(result_display.columns)

for i, h in enumerate(headers):
    set_cell_shading(table.rows[0].cells[i], "1F4E79")
    set_cell_text(table.rows[0].cells[i], h, bold=True, size=7, color=RGBColor(255, 255, 255))

for idx, row in result_display.iterrows():
    cells = table.add_row().cells
    set_cell_text(cells[0], idx, bold=True, size=7)
    for j, value in enumerate(row):
        set_cell_text(cells[j + 1], value, size=7)

add_paragraph(
    doc,
    f"在本数据中，以月访问次数作为权重计算得到的月消费金额加权平均数为{weighted_mean:.2f}元。该指标表示访问更频繁的用户在计算平均消费水平时被赋予更高权重，因此可以从用户活跃程度的角度重新衡量平台消费水平。"
)

add_heading(doc, "四、集中趋势分析")

add_paragraph(
    doc,
    "集中趋势用于描述数据的一般水平。本部分主要结合算术平均数、中位数、众数、四分位数、几何平均数和加权平均数，对四个变量的中心位置进行分析。不同集中趋势指标反映的中心含义并不完全相同。算术平均数体现总体平均水平，中位数体现排序后的中间水平，众数体现最常出现的水平，四分位数则可以进一步观察数据在不同位置上的分布情况。"
)

add_paragraph(
    doc,
    f"从算术平均数来看，月访问次数的平均数为{result.loc['月访问次数', '算术平均数']:.2f}次，"
    f"月浏览时长的平均数为{result.loc['月浏览时长（分钟）', '算术平均数']:.2f}分钟，"
    f"月消费金额的平均数为{result.loc['月消费金额（元）', '算术平均数']:.2f}元，"
    f"满意度评分的平均数为{result.loc['满意度评分', '算术平均数']:.2f}分。"
    f"这些均值可以初步反映样本用户在访问、浏览、消费和满意度方面的一般水平。"
)

add_paragraph(
    doc,
    f"从中位数来看，月访问次数的中位数为{result.loc['月访问次数', '中位数']:.2f}次，"
    f"月浏览时长的中位数为{result.loc['月浏览时长（分钟）', '中位数']:.2f}分钟，"
    f"月消费金额的中位数为{result.loc['月消费金额（元）', '中位数']:.2f}元，"
    f"满意度评分的中位数为{result.loc['满意度评分', '中位数']:.2f}分。"
    f"中位数不容易受到极端值影响，因此在存在高消费用户或高浏览时长用户时，中位数比均值更能反映普通用户的典型水平。"
)

add_paragraph(
    doc,
    f"比较均值和中位数可以发现，月消费金额的均值为{result.loc['月消费金额（元）', '算术平均数']:.2f}元，"
    f"中位数为{result.loc['月消费金额（元）', '中位数']:.2f}元，均值明显高于中位数。"
    f"这说明少数高消费用户拉高了整体平均消费水平。如果只用均值描述用户消费水平，容易高估普通用户的实际消费情况。"
    f"因此，对于月消费金额这类容易出现极端值的变量，应同时报告均值和中位数。"
)

add_paragraph(
    doc,
    f"从众数来看，月访问次数的众数为{result.loc['月访问次数', '众数']:.2f}，"
    f"月浏览时长的众数为{result.loc['月浏览时长（分钟）', '众数']:.2f}，"
    f"月消费金额的众数为{result.loc['月消费金额（元）', '众数']:.2f}，"
    f"满意度评分的众数为{result.loc['满意度评分', '众数']:.2f}。"
    f"众数反映的是出现次数最多的取值。对于满意度评分这类等级变量，众数尤其具有解释意义，因为它可以说明用户最常给出的评价水平。"
)

add_paragraph(
    doc,
    f"从四分位数来看，月消费金额的第一四分位数为{result.loc['月消费金额（元）', '第一四分位数Q1']:.2f}元，"
    f"第三四分位数为{result.loc['月消费金额（元）', '第三四分位数Q3']:.2f}元。"
    f"这说明中间50%的用户消费金额主要分布在这一区间内。"
    f"相比单独观察均值，四分位数能够更清楚地展示用户消费水平的层次结构。"
)

add_paragraph(
    doc,
    f"从几何平均数来看，月消费金额的几何平均数为{result.loc['月消费金额（元）', '几何平均数']:.2f}元，"
    f"低于其算术平均数{result.loc['月消费金额（元）', '算术平均数']:.2f}元。"
    f"这进一步说明月消费金额受到高值影响较明显。几何平均数对极端高值的敏感程度低于算术平均数，因此在右偏分布中可以作为辅助参考。"
)

add_paragraph(
    doc,
    f"此外，以月访问次数作为权重计算得到的月消费金额加权平均数为{weighted_mean:.2f}元。"
    f"该指标并不是简单地平均所有用户消费金额，而是让访问次数更多的用户在计算中占更高权重。"
    f"因此，加权平均数更强调活跃用户的消费贡献，适合从平台运营角度分析用户价值。"
)

add_paragraph(
    doc,
    "综合来看，集中趋势分析说明，不同指标对同一组数据的描述重点不同。均值适合反映总体平均水平，但在存在极端值时容易被拉动；中位数更加稳健，适合描述典型用户水平；众数适合反映最常出现的取值；四分位数可以展示数据在不同位置上的分布层次；加权平均数则适合在不同个体重要性不同时使用。因此，在本次数据分析中，不能只依赖算术平均数，而应结合多个集中趋势指标进行判断。"
)
add_heading(doc, "五、离散趋势分析")

range_max_var = result["极差"].idxmax()
std_max_var = result["样本标准差"].idxmax()
cv_max_var = result["变异系数"].idxmax()
cv_min_var = result["变异系数"].idxmin()

add_paragraph(
    doc,
    "离散趋势反映数据之间的差异程度。仅看平均数只能说明变量的一般水平，但不能判断不同用户之间的差异是否明显。因此，本部分结合极差、内距、样本标准差、平均差、异众比率和变异系数，对四个变量的波动情况进行比较。"
)

add_paragraph(
    doc,
    f"从极差来看，{range_max_var}的极差最大，为{result.loc[range_max_var, '极差']:.2f}，说明该变量中最大值与最小值之间的跨度最明显。具体来看，月消费金额的极差为{result.loc['月消费金额（元）', '极差']:.2f}元，月浏览时长的极差为{result.loc['月浏览时长（分钟）', '极差']:.2f}分钟，月访问次数的极差为{result.loc['月访问次数', '极差']:.2f}次，满意度评分的极差为{result.loc['满意度评分', '极差']:.2f}分。这说明用户在消费金额和浏览时长上的差异更明显，而满意度评分由于取值范围较窄，整体变化空间较小。"
)

add_paragraph(
    doc,
    f"从内距来看，月消费金额的内距为{result.loc['月消费金额（元）', '内距IQR']:.2f}，说明中间50%用户的消费金额仍然存在较明显差异。月浏览时长的内距为{result.loc['月浏览时长（分钟）', '内距IQR']:.2f}，说明普通用户之间的浏览行为并不完全一致。月访问次数的内距为{result.loc['月访问次数', '内距IQR']:.2f}，说明多数用户的访问次数集中在相对稳定的区间内。满意度评分的内距为{result.loc['满意度评分', '内距IQR']:.2f}，说明多数用户评分比较集中，整体满意度水平较稳定。"
)

add_paragraph(
    doc,
    f"从样本标准差来看，{std_max_var}的标准差最大，为{result.loc[std_max_var, '样本标准差']:.2f}，说明该变量的绝对波动最强。月消费金额的样本标准差为{result.loc['月消费金额（元）', '样本标准差']:.2f}元，明显高于其他变量，说明用户消费金额存在较强分化。月浏览时长的样本标准差为{result.loc['月浏览时长（分钟）', '样本标准差']:.2f}分钟，说明不同用户使用平台的时间差异也比较明显。月访问次数的样本标准差为{result.loc['月访问次数', '样本标准差']:.2f}次，满意度评分的样本标准差为{result.loc['满意度评分', '样本标准差']:.2f}，说明满意度评分相对集中。"
)

add_paragraph(
    doc,
    f"从变异系数来看，{cv_max_var}的变异系数最高，为{result.loc[cv_max_var, '变异系数']:.4f}，说明该变量相对于自身平均水平的波动最强。{cv_min_var}的变异系数最低，为{result.loc[cv_min_var, '变异系数']:.4f}，说明该变量相对最稳定。由于变异系数消除了量纲影响，因此它比标准差更适合比较不同变量之间的相对离散程度。"
)

add_paragraph(
    doc,
    "综合来看，四个变量中，月消费金额的离散程度最值得关注。它不仅绝对波动较大，而且相对波动也较强，说明不同用户之间的消费能力或消费意愿存在明显差异。月浏览时长次之，说明用户在平台上的停留时间存在一定分化。月访问次数虽然也有差异，但整体波动相对可控。满意度评分的离散程度最低，说明多数用户对平台的评价较为集中。"
)

add_heading(doc, "六、分布形态分析")

add_paragraph(
    doc,
    "分布形态主要通过偏态和峰度进行描述。偏态系数反映数据分布是否对称以及偏斜方向。偏态系数大于0表示正偏态，即右侧尾部较长；偏态系数小于0表示负偏态，即左侧尾部较长。峰度系数反映分布的尖峭程度和尾部厚度。本文同时报告超额峰度，超额峰度等于峰度系数减去3，可以用来和正态分布进行比较。"
)

for name in result.index:
    mean_value = result.loc[name, "算术平均数"]
    median_value = result.loc[name, "中位数"]
    skew_value = result.loc[name, "偏态系数"]
    excess_value = result.loc[name, "超额峰度"]

    if mean_value > median_value:
        center_judgement = "均值高于中位数，说明较高数值对平均水平存在拉动作用"
    elif mean_value < median_value:
        center_judgement = "均值低于中位数，说明较低数值对平均水平存在影响"
    else:
        center_judgement = "均值与中位数基本一致，说明中心位置较稳定"

    add_paragraph(
        doc,
        f"{name}的偏态系数为{skew_value:.4f}，{skew_text(skew_value)}。该变量的算术平均数为{mean_value:.2f}，中位数为{median_value:.2f}，{center_judgement}。其超额峰度为{excess_value:.4f}，{kurt_text(excess_value)}。"
    )

add_paragraph(
    doc,
    "综合来看，月消费金额是最需要重点关注的变量。它不仅离散程度较大，而且偏态和峰度通常也更明显，说明用户消费行为存在较强分化。少数高消费用户会明显影响均值、标准差和整体消费判断。相比之下，满意度评分由于取值范围较窄，整体分布更集中，极端值影响也相对较弱。因此，在描述用户行为时，不能只报告均值，还需要结合中位数、标准差、变异系数、偏态和峰度进行综合判断。"
)

add_heading(doc, "七、不同统计指标在描述现象时的差别")

add_paragraph(
    doc,
    "不同统计指标并不是对同一现象的简单重复，而是从不同角度揭示数据特征。集中趋势指标说明数据一般处在什么水平，但无法说明个体之间差异有多大；离散趋势指标可以弥补这一不足，进一步反映数据是否稳定以及波动是否明显。"
)

add_paragraph(
    doc,
    "平均数适合概括总体水平，但在存在极端值或偏态分布时可能产生误导。中位数不容易受到极端值影响，更适合反映典型水平。标准差能够说明数据围绕均值的波动程度，但当不同变量单位不同或均值水平不同的时候，应进一步使用变异系数比较相对离散程度。"
)

add_paragraph(
    doc,
    "偏态和峰度则进一步说明数据分布的结构。偏态可以判断平均数是否被高值或低值拉动，峰度可以提示是否存在较多极端值。由此可见，完整的描述性统计分析不能只依赖单个指标，而应结合均值、中位数、标准差、变异系数、偏态和峰度进行综合判断。"
)

output_path = r"D:\个人项目\管理统计第一节作业\统计描述作业.docx"
doc.save(output_path)

print(f"已生成：{output_path}")