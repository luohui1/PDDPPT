"""Tests for full 12-archetype compilation, auto-splitting, XLSX charts, and critic checks."""
from __future__ import annotations

import io
from pathlib import Path
import zipfile

from openppt.engines.composer import build_deck
from openppt.ooxml.package import Package


def _make_full_12_archetype_brief(mode: str, palette: str) -> dict:
    return {
        "topic": "面向复杂系统的智能架构与验证研究",
        "subtitle": "双模原生自适应幻灯片编译器验证",
        "presenter": "张教授团队",
        "institution": "前沿智能实验室",
        "mode": mode,
        "palette": palette,
        "chapters": ["背景挑战", "核心架构", "实验验证", "实施计划"],
        "slides": [
            {
                "archetype": "cover",
                "title": "智能系统架构研究",
                "subtitle": "高精度建模、低功耗硬件与临床级实验验证",
                "kicker": "2026 年度重点课题答辩",
                "meta": [
                    {"label": "负责人", "value": "张明 教授"},
                    {"label": "依托单位", "value": "智能交叉研究院"},
                    {"label": "周期", "value": "2026 - 2029"},
                ],
            },
            {
                "archetype": "toc",
                "title": "汇报提纲与核心脉络",
                "units": [
                    {"badge": "01", "title": "背景与科学痛点", "body": "梳理传统系统在穿透效率与功耗上的核心瓶颈"},
                    {"badge": "02", "title": "多层级技术架构", "body": "提出面向高通量实时调控的协同架构方案"},
                    {"badge": "03", "title": "定量实验与对比", "body": "多维度消融实验与 SOTA 基线客观指标验证"},
                    {"badge": "04", "title": "研究计划与基础", "body": "分阶段里程碑节点与前期工作条件支撑"},
                ],
            },
            {
                "archetype": "section",
                "chapter_index": 0,
                "kicker": "PART 01",
                "title": "研究背景与关键科学问题",
                "subtitle": "剖析现有系统在复杂非线性边界下的性能衰减机理",
            },
            {
                "archetype": "bento_cards",
                "chapter_index": 0,
                "kicker": "PAIN POINTS",
                "title": "现有技术体系面临的三大瓶颈",
                "takeaway": "亟需构建兼顾 **高通量** 与 **超低能耗** 的新一代协同范式",
                "units": [
                    {"badge": "01", "tag": "瓶颈一", "title": "能效比受限", "metric": "38%", "body": "传统总线互连在高频负载下动态损耗占比过高"},
                    {"badge": "02", "tag": "瓶颈二", "title": "长尾误差累积", "metric": "4.2x", "body": "缺乏闭环反馈导致多层传递过程中噪声持续放大"},
                    {"badge": "03", "tag": "瓶颈三", "title": "跨尺度解耦难", "metric": "12ms", "body": "异构模块协同延迟难以满足毫秒级实时响应要求"},
                ],
            },
            {
                "archetype": "versus_comparison",
                "chapter_index": 1,
                "kicker": "PARADIGM SHIFT",
                "title": "传统方案与本架构核心维度对比",
                "takeaway": "实现端到端能效提升 **3.8倍** 与延迟下降 **72%**",
                "versus": {
                    "left": {
                        "heading": "传统分离式架构",
                        "tag": "现存痛点",
                        "points": ["长距离电互连损耗高达 **15 pJ/bit**", "开环前馈控制，抗扰动能力弱", "静态网格调度，算力利用率不足 45%"],
                        "is_recommended": False,
                    },
                    "right": {
                        "heading": "本方案协同架构",
                        "tag": "核心突破",
                        "points": ["紧耦合片上互连降至 **2.1 pJ/bit**", "双闭环自适应校准，误差收敛 < 1%", "动态负载均衡调度，吞吐提升 **3.8倍**"],
                        "is_recommended": True,
                    },
                },
            },
            {
                "archetype": "roadmap_diagram",
                "chapter_index": 1,
                "kicker": "TECH ROADMAP",
                "title": "四层协同技术路线与研究框架",
                "takeaway": "打通物理层机制建模到系统级鲁棒交付的全链条",
                "roadmap": {
                    "tiers": [
                        {"label": "理论与机理层", "nodes": [{"title": "耦合动力学建模", "body": "建立多物理场边界方程"}, {"title": "稳定性判据", "body": "证明全局指数收敛条件"}]},
                        {"label": "核心器件与算法", "nodes": [{"title": "低损谐振单元", "body": "Q值突破 **1.2e6**"}, {"title": "自适应控制器", "body": "响应时延 **< 1.5 ms**"}, {"title": "稀疏特征压缩", "body": "带宽占用降低 **60%**"}]},
                        {"label": "系统集成验证", "nodes": [{"title": "原型样机流片", "body": "完成 16 通道集成"}, {"title": "极端工况压测", "body": "连续运行 1000 小时零漂移"}]},
                    ],
                    "side_pillar": "关键科学问题与全周期质量监控",
                    "bottom_bar": "预期产出：高水平期刊论文 6 篇 | 发明专利 4 项 | 原型验证系统 1 套",
                },
            },
            {
                "archetype": "evidence_split",
                "chapter_index": 1,
                "kicker": "MECHANISM",
                "title": "跨尺度闭环调控机制与原理图解",
                "takeaway": "通过微腔反馈锁相环彻底抑制热漂移与环境干扰",
                "units": [
                    {"badge": "01", "title": "多模态传感采集", "body": "实时捕捉温度与相位漂移信号，采样率达 **10 MHz**"},
                    {"badge": "02", "title": "自适应前馈补偿", "body": "在线更新权重矩阵，消除 **92%** 线性串扰"},
                    {"badge": "03", "title": "稳态输出锁定", "body": "输出抖动控制在 **0.08 ps** 以内，保障长稳运行"},
                ],
                "schematic": {
                    "kind": "cycle_loop",
                    "title": "闭环反馈控制机制示意图",
                    "caption": "Fig. 1 自适应多物理场耦合闭环调控回路",
                    "center_label": "协同调控核心",
                    "nodes": [
                        {"badge": "A", "title": "状态感知", "body": "高信噪比采样"},
                        {"badge": "B", "title": "误差估计", "body": "卡尔曼滤波融合"},
                        {"badge": "C", "title": "微调执行", "body": "纳秒级相位补偿"},
                        {"badge": "D", "title": "稳态输出", "body": "零漂移长期锁定"},
                    ],
                },
            },
            {
                "archetype": "data_chart",
                "chapter_index": 2,
                "kicker": "EMPIRICAL DATA",
                "title": "实测吞吐密度与能效对比验证",
                "takeaway": "在 64 通道满载条件下综合能效优于 SOTA 基线 **2.9倍**",
                "units": [
                    {"metric": "3.8x", "title": "互连带宽密度", "body": "达到 **1.6 Tbps/mm** 实测水平"},
                    {"metric": "2.1 pJ", "title": "单比特传输能耗", "body": "较传统电互连降低 **86%**"},
                    {"metric": "99.4%", "title": "长期运行可靠率", "body": "连续 720h 误码率 < 1e-12"},
                ],
                "chart": {
                    "chart_type": "column_3d",
                    "title": "不同架构吞吐密度对比",
                    "unit": "Gbps/mm",
                    "categories": ["传统铜互连", "常规硅光", "国际SOTA", "本文方案"],
                    "series": [
                        {"name": "设计指标", "values": [280.0, 620.0, 980.0, 1450.0]},
                        {"name": "实测均值", "values": [260.0, 590.0, 940.0, 1600.0]},
                    ],
                },
            },
            {
                "archetype": "comparison_table",
                "chapter_index": 2,
                "kicker": "BENCHMARK",
                "title": "国内外主流同类方案关键指标对比",
                "takeaway": "全部核心指标均达到国际领先水平且具备国产工艺兼容性",
                "table": {
                    "style": "auto",
                    "caption": "Table 1 关键技术性能指标横向对比",
                    "headers": ["评估维度", "传统基线 A", "公开文献 B (2025)", "本方案实测"],
                    "rows": [
                        ["单通道速率", "25 Gbps", "56 Gbps", "112 Gbps"],
                        ["综合能效 (pJ/bit)", "14.8", "5.4", "2.1"],
                        ["温漂鲁棒范围", "15 K", "35 K", "65 K"],
                        ["良率与工艺节点", "成熟 CMOS", "需定制工艺", "兼容标准流片"],
                    ],
                    "highlight_col": 3,
                },
            },
            {
                "archetype": "process_flow",
                "chapter_index": 3,
                "kicker": "WORKFLOW",
                "title": "工程化落地与四步实施路径",
                "takeaway": "分阶段实现从实验室样机到规模化量产交付",
                "units": [
                    {"badge": "STEP 01", "title": "器件仿真定型", "bullets": ["完成 PDK 参数库校准", "锁定核心插损指标"]},
                    {"badge": "STEP 02", "title": "MPW 多项目流片", "bullets": ["完成首轮晶圆流片", "开展探针台光电测试"]},
                    {"badge": "STEP 03", "title": "系统级封装联调", "bullets": ["2.5D 高密度封装", "整机系统 720h 拷机"]},
                    {"badge": "STEP 04", "title": "行业示范应用", "bullets": ["交付头部算力中心", "形成行业测试标准"]},
                ],
            },
            {
                "archetype": "timeline",
                "chapter_index": 3,
                "kicker": "MILESTONES",
                "title": "三年期研究进度规划与考核节点",
                "units": [
                    {"badge": "2026 Q1-Q4", "title": "基础机理与建模", "bullets": ["发表论文 2 篇", "完成全部理论仿真"]},
                    {"badge": "2027 Q1-Q4", "title": "核心器件流片", "bullets": ["申请专利 3 项", "单芯片测试指标达标"]},
                    {"badge": "2028 Q1-Q4", "title": "系统集成与验收", "bullets": ["交付 1 套原型系统", "完成项目结题验收"]},
                ],
            },
            {
                "archetype": "closing",
                "title": "感谢各位专家审阅与指导",
                "subtitle": "敬请批评指正  |  欢迎交流合作",
                "kicker": "THANK YOU  |  Q & A",
                "units": [
                    {"title": "汇报人", "body": "张明 教授"},
                    {"title": "依托单位", "body": "前沿智能实验室"},
                ],
            },
        ],
    }


def test_dual_flagship_12_archetypes_clean_build(tmp_path: Path) -> None:
    for mode, palette in (("scientific", "nsfc_navy"), ("flagship_3d", "neon_blue")):
        out_pptx = tmp_path / f"{mode}.pptx"
        raw_bytes, report = build_deck(_make_full_12_archetype_brief(mode, palette), out_path=out_pptx, use_templates=False)
        assert out_pptx.is_file()
        assert report["slide_count"] == 12
        assert report["audit"]["hard_issues"] == 0, f"{mode} hard issues: {report['audit']}"
        assert report["audit"]["ooxml_validation_errors"] == []
        assert report["audit"]["leaks"] == []
        assert report["audit"]["middle_dots_remaining"] == 0
        assert report["audit"]["craft_metrics"]["media_part_count"] >= 6

        pkg = Package(raw_bytes)
        assert len(pkg.slides()) == 12
        assert pkg.validate() == []
        assert "ppt/tableStyles.xml" in pkg.parts
        for sp in pkg.slides():
            for pg in pkg.xml(sp).findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}prstGeom[@prst='round2SameRect']"):
                names = {gd.get("name") for gd in pg.findall("./{http://schemas.openxmlformats.org/drawingml/2006/main}avLst/{http://schemas.openxmlformats.org/drawingml/2006/main}gd")}
                assert names == {"adj1", "adj2"}

        # Verify chart embedded .xlsx is a real readable workbook
        xlsx_parts = [p for p in pkg.parts if p.endswith(".xlsx")]
        assert len(xlsx_parts) == 1
        with zipfile.ZipFile(io.BytesIO(pkg.parts[xlsx_parts[0]])) as zf:
            assert "xl/worksheets/sheet1.xml" in zf.namelist()
            sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
            assert "本文方案" in sheet_xml


def test_auto_split_overflowing_bento_slide() -> None:
    brief = {
        "topic": "高密度自动拆页测试",
        "mode": "scientific",
        "palette": "academic_emerald",
        "slides": [
            {
                "archetype": "bento_cards",
                "title": "八大核心功能模块",
                "units": [{"badge": f"{i:02d}", "title": f"模块 {i}", "body": f"支持高并发处理与自动化协同监控功能模块 {i}"} for i in range(1, 9)],
            }
        ],
    }
    _, report = build_deck(brief, use_templates=False)
    assert report["slide_count"] == 2
    assert report["audit"]["hard_issues"] == 0


def test_auditor_handles_empty_rpr_sz_without_crash() -> None:
    """Shapes with <a:rPr> lacking numeric sz must not crash audit_and_repair_package."""
    from lxml import etree as ET
    from openppt.critic.auditor import audit_and_repair_package
    from openppt.ooxml.package import A_NS, P_NS, xml_bytes
    from openppt.palettes import get_palette

    raw, _ = build_deck(
        {
            "topic": "Empty Sz Audit Safety",
            "mode": "flagship_3d",
            "palette": "neon_blue",
            "slides": [{"archetype": "cover", "title": "Empty Sz Cover"}],
        },
        use_templates=False,
    )
    pkg = Package(raw)
    s1 = pkg.slides()[0]
    root = pkg.xml(s1)
    sp_tree = root.find(f".//{{{P_NS}}}spTree")
    assert sp_tree is not None
    sp = ET.SubElement(sp_tree, f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id="999", name="sz_less_shape")
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x="914400", y="914400")
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx="1828800", cy="457200")
    ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    tx = ET.SubElement(sp, f"{{{P_NS}}}txBody")
    ET.SubElement(tx, f"{{{A_NS}}}bodyPr")
    ET.SubElement(tx, f"{{{A_NS}}}lstStyle")
    p = ET.SubElement(tx, f"{{{A_NS}}}p")
    r = ET.SubElement(p, f"{{{A_NS}}}r")
    ET.SubElement(r, f"{{{A_NS}}}rPr", lang="en-US")  # deliberately omits sz!
    t = ET.SubElement(r, f"{{{A_NS}}}t")
    t.text = "Inherit sz"
    pkg = Package(pkg.write({s1: xml_bytes(root)}))

    repaired_pkg, report = audit_and_repair_package(pkg, get_palette("neon_blue", mode="flagship_3d"))
    assert report["hard_issues"] == 0, report
    assert repaired_pkg.validate() == []
