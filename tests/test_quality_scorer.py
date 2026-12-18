"""Tests for the standardized 10.0-point 5-dimension quality scorer and 3 hard-cap redlines."""
from __future__ import annotations

from pathlib import Path
import pytest

from openppt.critic.quality_scorer import score_presentation


def test_quality_scorer_clean_direct_ship():
    res = score_presentation(
        rewrite_result={
            "audit": {"hard_issues": 0, "leaks": [], "contrast_issues": [], "overflow_issues": [], "layout_warnings": []},
            "visual_audit": {"visual_issues": 0, "issues": []},
            "rendered_visual_qa": {"rendered_slides": 8, "flagged_slides": [], "visual_qa_warnings": []},
        }
    )
    assert res["score"] == 10.0
    assert res["tier"] == "direct_ship"
    assert res["pass_gate"] is True
    assert res["triggered_caps"] == []
    assert res["repair_actions"] == []


def test_quality_scorer_redline_cap_6_5_on_polarity_bomb_or_occlusion():
    res = score_presentation(
        rewrite_result={
            "audit": {"hard_issues": 0, "leaks": [], "layout_warnings": []},
            "visual_audit": {"visual_issues": 0, "issues": []},
            "rendered_visual_qa": {
                "rendered_slides": 7,
                "flagged_slides": [6],
                "visual_qa_warnings": [
                    {
                        "slide": 6,
                        "type": "rendered_polarity_outlier",
                        "detail": "第 6 页暗场混入纯白底页",
                    }
                ],
            },
        }
    )
    assert res["raw_score_before_caps"] == 8.5
    assert res["score"] == 6.5
    assert res["tier"] == "rejected"
    assert res["pass_gate"] is False
    assert any(c["cap"] == 6.5 for c in res["triggered_caps"])
    assert any("swap-slide" in a for a in res["repair_actions"])


def test_quality_scorer_redline_cap_8_5_on_nonzero_hard_issues():
    res = score_presentation(
        rewrite_result={
            "audit": {
                "hard_issues": 1,
                "leaks": [],
                "contrast_issues": [],
                "overflow_issues": [{"slide": 3, "overflow_in": 0.25, "text_preview": "溢出测试文本"}],
                "layout_warnings": [],
            },
            "visual_audit": {"visual_issues": 0, "issues": []},
            "rendered_visual_qa": {"rendered_slides": 6, "flagged_slides": [], "visual_qa_warnings": []},
        }
    )
    assert res["raw_score_before_caps"] == 9.8
    assert res["score"] == 8.5
    assert res["pass_gate"] is False
    assert any(c["cap"] == 8.5 for c in res["triggered_caps"])


def test_quality_scorer_real_benchmark_discrimination():
    root = Path(__file__).resolve().parents[2] / "outputs"
    nsfc_pptx = root / "custom_tpl_subagent_eval" / "case3_user_edrive_nsfc" / "final.pptx"
    nsfc_renders = root / "custom_tpl_subagent_eval" / "case3_user_edrive_nsfc" / "renders"
    nsfc_contract = root / "custom_tpl_subagent_eval" / "case3_user_edrive_nsfc" / "contract.json"
    deepsea_pptx = root / "hy_wild_swarm_10x" / "13_deepsea_mining_auv_8p" / "final.pptx"
    deepsea_renders = root / "hy_wild_swarm_10x" / "13_deepsea_mining_auv_8p" / "renders"

    if not (nsfc_pptx.is_file() and deepsea_pptx.is_file()):
        pytest.skip("Local benchmark outputs directory not present")

    import json
    c_nsfc = json.loads(nsfc_contract.read_text(encoding="utf-8")) if nsfc_contract.is_file() else None
    s_good = score_presentation(nsfc_pptx, contract=c_nsfc, render_dir=nsfc_renders, mode="scientific")
    assert s_good["score"] >= 9.4
    assert s_good["tier"] == "direct_ship"
    assert s_good["pass_gate"] is True
    assert s_good["triggered_caps"] == []

    s_bad = score_presentation(deepsea_pptx, render_dir=deepsea_renders, mode="flagship_3d")
    assert s_bad["score"] <= 6.5
    assert s_bad["tier"] == "rejected"
    assert s_bad["pass_gate"] is False
