#!/usr/bin/env python3
"""Generate CT tube failure database Excel workbook."""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUTPUT = "CT_Tube_Failure_Database_v1.xlsx"

HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
SUBHEADER_FILL = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def style_header_row(ws, row=1, max_col=None):
    max_col = max_col or ws.max_column
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def auto_width(ws, min_width=10, max_width=40):
    for col in ws.columns:
        length = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                length = max(length, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = min(max(length + 2, min_width), max_width)


def build_failure_records(wb):
    ws = wb.active
    ws.title = "Failure_Records"
    headers = [
        "record_id", "data_source", "ct_brand", "ct_model", "tube_model", "is_lmb",
        "tube_sn_masked", "install_date", "failure_date", "service_life_days",
        "service_life_months", "scan_count", "scan_seconds", "avg_daily_usage",
        "hospital_type", "region", "failure_symptom", "error_code",
        "failure_mode_l1", "failure_mode_l2", "is_lmb_related", "root_cause",
        "teardown_result", "replaced_parts", "repair_type", "repair_cost",
        "downtime_days", "preventive_maintenance", "cooling_condition",
        "power_protocol", "evidence_photo", "zhibond_test_ref", "case_study_flag",
        "data_quality", "notes", "recorder", "record_date",
    ]
    ws.append(headers)
    style_header_row(ws)

    examples = [
        [
            "F2023-001", "售后公司", "GE", "Revolution CT", "Tube-A***", "是", "T***1234",
            "2021-03-15", "2024-08-20", 1254, 41.2, 850000, 1200000, 680, "三甲", "浙江",
            "图像伪影、焦点漂移", "ERR-0231", "轴承/润滑相关", "振动/稳定性异常", "是",
            "轴承区长期高负荷导致振动增大", "拆机见轴承区异常磨损痕迹", "整管", "现场更换",
            280000, 5, "否", "机房空调正常", "频繁", "是", "", "是", "A",
            "典型案例-待补充照片", "张三", "2026-08-30",
        ],
        [
            "F2023-002", "售后公司", "Siemens", "SOMATOM Force", "Tube-B***", "是", "T***5678",
            "2020-06-01", "2023-11-10", 1258, 41.3, 920000, "", 750, "三甲", "江苏",
            "报错停机、噪声增大", "ERR-1102", "轴承/润滑相关", "轴承区过热", "是",
            "高功率连续扫描导致轴承区过热", "返厂检测确认温升异常", "整管", "返厂维修",
            320000, 12, "是", "", "频繁", "是", "", "是", "A", "", "张三", "2026-08-30",
        ],
        [
            "F2024-003", "智束科技", "UIH", "uCT 960+", "Tube-C***", "是", "T***9012",
            "2022-01-20", "2025-03-05", 1140, 37.5, 600000, 900000, 520, "二甲", "浙江",
            "真空度下降、间歇打火", "ERR-0456", "真空/绝缘相关", "真空泄漏", "否",
            "真空系统密封老化", "真空测试不合格", "真空组件", "返厂维修",
            150000, 8, "否", "", "一般", "是", "ZB-TR-2024-08", "否", "B",
            "非LMB主导失效", "李四", "2026-08-30",
        ],
    ]
    for row in examples:
        ws.append(row)

    ws.freeze_panes = "A2"
    auto_width(ws)


def build_failure_mode_dict(wb):
    ws = wb.create_sheet("Failure_Mode_Dictionary")

    ws.append(["一级失效模式（L1）"])
    ws.merge_cells("A1:D1")
    ws["A1"].font = Font(bold=True, size=12)
    ws.append(["code", "failure_mode_l1", "说明", ""])
    style_header_row(ws, row=2, max_col=3)

    l1_data = [
        ["F01", "轴承/润滑相关", "LMB、轴承区、润滑、振动相关"],
        ["F02", "阳极/靶面相关", "靶面烧损、焦点异常"],
        ["F03", "阴极/电子枪相关", "发射下降、灯丝、栅极"],
        ["F04", "真空/绝缘相关", "真空下降、打火、绝缘击穿"],
        ["F05", "高压/电源相关", "高压模块、电缆、放电"],
        ["F06", "冷却/热管理相关", "冷却失效、过热保护"],
        ["F07", "机械结构/密封相关", "密封、支撑、结构件"],
        ["F08", "控制系统/传感相关", "传感器、控制板、通讯"],
        ["F09", "未知/待确认", "信息不足"],
    ]
    for row in l1_data:
        ws.append(row)

    ws.append([])
    ws.append(["二级失效模式（L2，LMB 重点）"])
    ws.merge_cells(f"A{ws.max_row}:D{ws.max_row}")
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=12)
    ws.append(["L1", "failure_mode_l2", "典型表征", "is_lmb_related建议"])
    style_header_row(ws, row=ws.max_row, max_col=4)

    l2_data = [
        ["F01", "LMB 润滑失效", "轴承区异常温升、润滑不足", "是"],
        ["F01", "轴承区过热", "热保护、局部高温", "是"],
        ["F01", "振动/稳定性异常", "噪声、焦点漂移", "是"],
        ["F01", "启停/热循环损伤", "频繁启停后性能下降", "是"],
        ["F01", "材料相容性/腐蚀", "润湿不良、表面损伤", "是"],
        ["F02", "阳极烧蚀/熔融", "焦点变大、图像质量下降", "否"],
        ["F04", "真空泄漏", "真空度下降、放电", "否"],
        ["F06", "冷却系统故障", "流量不足、散热异常", "视根因而定"],
    ]
    for row in l2_data:
        ws.append(row)

    ws.append([])
    ws.append(["is_lmb_related 判定规则"])
    ws.merge_cells(f"A{ws.max_row}:D{ws.max_row}")
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=11)
    rules = [
        ["是", "L1=F01，或根因明确指向轴承/润滑/振动"],
        ["否", "明确为 F02/F03/F04/F05 且与轴承无关"],
        ["待确认", "信息不足，后续案例研究再定"],
    ]
    for row in rules:
        ws.append(row)

    auto_width(ws)


def build_field_dictionary(wb):
    ws = wb.create_sheet("Field_Dictionary")
    ws.append(["字段名", "类型", "填写规则", "是否必填"])
    style_header_row(ws, max_col=4)

    fields = [
        ["record_id", "文本", "唯一编号，如 F2023-001", "是"],
        ["data_source", "枚举", "售后公司 / 智束科技", "是"],
        ["ct_brand", "文本", "GE / Siemens / UIH / Philips 等", "是"],
        ["ct_model", "文本", "脱敏型号", "是"],
        ["tube_model", "文本", "脱敏球管型号", "是"],
        ["is_lmb", "枚举", "是 / 否 / 未知", "是"],
        ["install_date", "日期", "YYYY-MM-DD", "是"],
        ["failure_date", "日期", "YYYY-MM-DD，须晚于 install_date", "是"],
        ["service_life_days", "数值", "failure_date - install_date", "是"],
        ["scan_count", "数值", "扫描次数，无则留空", "否"],
        ["failure_symptom", "文本", "故障现象描述", "是"],
        ["failure_mode_l1", "枚举", "见 Failure_Mode_Dictionary", "是"],
        ["failure_mode_l2", "枚举", "见 Failure_Mode_Dictionary", "是"],
        ["is_lmb_related", "枚举", "是 / 否 / 待确认", "是"],
        ["root_cause", "文本", "根因判断", "是"],
        ["data_quality", "枚举", "A=完整；B=缺1-2项；C=仅基本字段", "是"],
        ["case_study_flag", "枚举", "典型、信息完整者优先选「是」", "否"],
        ["脱敏要求", "规则", "不含医院名、完整SN、客户联系方式", "—"],
    ]
    for row in fields:
        ws.append(row)
    auto_width(ws)


def build_qc_checklist(wb):
    ws = wb.create_sheet("QC_Checklist")
    ws.append(["数据质量检查清单"])
    ws.merge_cells("A1:C1")
    ws["A1"].font = Font(bold=True, size=12)

    ws.append(["检查项", "标准", "当前状态（请填写）"])
    style_header_row(ws, row=2, max_col=3)

    checks = [
        ["有效记录数", "≥100（试点），≥300（中期），≥500（定稿）", ""],
        ["必填字段完整率", "≥90%", ""],
        ["is_lmb 未知占比", "逐步从 <30% 降到 <10%", ""],
        ["日期逻辑错误", "install_date < failure_date，应为 0", ""],
        ["重复 record_id", "应为 0", ""],
        ["LMB 相关样本数", "至少 30 条以上", ""],
        ["典型案例数", "至少 5 个 deep case", ""],
        ["智束科技数据占比", "建议 ≥10% 用于交叉验证", ""],
    ]
    for row in checks:
        ws.append(row)

    ws.append([])
    ws.append(["里程碑目标"])
    ws.merge_cells(f"A{ws.max_row}:C{ws.max_row}")
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=11)
    ws.append(["时间节点", "目标", ""])
    style_header_row(ws, row=ws.max_row, max_col=2)

    milestones = [
        ["2026.12", "100+ 条记录，第一版失效统计"],
        ["2027.06", "300+ 条记录，中期检查"],
        ["2028.06", "500+ 条记录，实验完成"],
        ["2029.06", "论文答辩"],
    ]
    for row in milestones:
        ws.append(row)

    auto_width(ws)


def main():
    wb = Workbook()
    build_failure_records(wb)
    build_failure_mode_dict(wb)
    build_field_dictionary(wb)
    build_qc_checklist(wb)
    wb.save(OUTPUT)
    print(f"Created {OUTPUT}")


if __name__ == "__main__":
    main()
