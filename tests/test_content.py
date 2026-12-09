# -*- coding: utf-8 -*-
"""内容层测试：字数、必备要素、路径一致性、凭据与阻断项口径。"""

import os
import re
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "src"))

import content as C
sys.path.insert(0, os.path.join(ROOT, "scripts"))
import check_app_json as route_audit


def nlen(text: str) -> int:
    return len(re.sub(r"\s", "", text))


def test_concise_within_200_and_has_required_elements():
    n = nlen(C.CONCISE)
    assert 160 <= n <= 200, f"精简版 {n} 字，应在 160–200 字区间"
    for kw in ("会员企业", "无需登录", "需登录", "测试账号", "先审后发", "举报"):
        assert kw in C.CONCISE, f"精简版缺少要素：{kw}"
    assert ("Test" + "@") not in C.CONCISE
    assert not re.search(r"1[3-9][0-9]{9}", C.CONCISE)


def test_ugc_declaration_within_256_and_has_mechanism():
    n = nlen(C.UGC_DESC)
    assert n <= 256, f"UGC audit_desc {n} 字，超过 256"
    for kw in ("先审后发", "内容安全接口", "人工复核", "举报", "6个月"):
        assert kw in C.UGC_DESC, f"UGC 声明缺少要素：{kw}"


def test_feedback_is_rework_only_and_has_no_credentials():
    assert nlen(C.FEEDBACK) <= 200
    assert "本次为复审" in C.FEEDBACK
    assert "首次提审" not in C.FEEDBACK
    assert ("Test" + "@") not in C.FEEDBACK
    assert not re.search(r"1[3-9][0-9]{9}", C.FEEDBACK)


def test_detail_has_all_required_sections():
    headings = " ".join(payload for kind, payload in C.BLOCKS if kind in ("h1", "h2"))
    for kw in ("服务对象", "主要功能", "需要登录的页面与原因", "会员认证流程",
               "用户发布内容审核机制", "测试账号", "访问路径", "UGC",
               "提审前事实核验"):
        assert kw in headings, f"详细版缺少章节：{kw}"


def test_access_paths_exist_in_page_inventory():
    pages = {p[2] for p in C.PAGES}
    for _, _, landing in C.ACCESS:
        for path in re.split(r"\s*→\s*", landing):
            assert path in pages, f"访问路径未在页面清单中：{path}"


def test_page_inventory_unique_and_function_pages_at_most_five():
    assert len(C.PAGES) == 16
    assert len({p[2] for p in C.PAGES}) == 16
    assert 1 <= len(C.FUNCTION_PAGES) <= 5
    provisional = [p for p in C.PAGES if p[5] == "初核待复现"]
    pending = [p for p in C.PAGES if p[5] == "待核对"]
    assert len(provisional) == 6, f"初核待复现页面应为 6 个，实际 {len(provisional)}"
    assert len(pending) == 10, f"待核对页面应为 10 个，实际 {len(pending)}"


def test_demand_paths_match_documented_routes():
    paths = {p[2] for p in C.PAGES}
    for p in ("pages/demand/publish", "pages/demand/auditing", "pages/demand/mine"):
        assert p in paths, f"文档路径清单缺少候选路径：{p}"
        assert p + "/index" not in paths, f"不应保留旧 /index 路径：{p}/index"


def test_app_json_audit_combines_root_and_subpackage_routes():
    app = {
        "pages": ["pages/index/index", "pages/auth/guide/index"],
        "subPackages": [
            {"root": "pages/demand", "pages": ["publish", "auditing", "mine"]},
            {"root": "/pages/podcast", "pages": [{"path": "episode"}]},
        ],
    }
    assert route_audit.collect_routes(app) == {
        "pages/index/index", "pages/auth/guide/index",
        "pages/demand/publish", "pages/demand/auditing", "pages/demand/mine",
        "pages/podcast/episode",
    }


def test_app_json_route_comparison_reports_missing_pages():
    expected = {"pages/index/index", "pages/activity/list/index"}
    missing, extra = route_audit.compare_routes({"pages/index/index", "pages/extra"}, expected)
    assert missing == {"pages/activity/list/index"}
    assert extra == {"pages/extra"}


def test_function_group_map_covers_all_pages():
    covered = set()
    groups = {}
    for group_id, _, nums, _ in C.GROUP_MAP:
        page_nums = {int(x) for x in re.findall(r"\d+", nums)}
        groups[group_id] = page_nums
        covered.update(page_nums)
    assert covered == set(range(1, 17)), f"功能组未覆盖全部页面：{sorted(covered)}"
    assert 4 not in groups["1"] and 4 in groups["2"], "会员中心（页面4）应归入第2组，不应写入第1组说明"


def test_word_limit_table_matches_computed_lengths():
    values = {row[0]: row for row in C.WORD_LIMITS}
    assert values["版本描述／审核说明（精简版）"][2] == str(nlen(C.CONCISE))
    assert values["UGC 声明 audit_desc"][2] == str(nlen(C.UGC_DESC))
    assert values["审核备注 feedback_info"][2] == str(nlen(C.FEEDBACK))
    assert "内部预控" in values["版本描述／审核说明（精简版）"][1]
    assert "仅复审" in values["审核备注 feedback_info"][1]


def test_submit_fields_mark_category_and_first_review_remark():
    rows = {r[0]: r for r in C.SUBMIT_FIELDS}
    assert "阻断" in rows["服务类目"][1]
    assert rows["审核备注"][1] == "首次提审留空"
    assert "不展示" in rows["测试账号"][1]
    assert "不要写入" in rows["测试账号"][2]


def test_fact_check_covers_high_risk_items():
    items = {r[0] for r in C.FACT_CHECKS}
    for kw in ("页面路径与注册", "登录与权限", "UGC 机审接口", "服务类目", "测试账号"):
        assert kw in items, f"事实核验清单缺少：{kw}"


def test_path_audit_remains_a_submission_blocker_until_reproduced():
    row = next(r for r in C.FACT_CHECKS if r[0] == "页面路径与注册")
    assert row[4].startswith("阻断项")
    assert "check_app_json.py" in row[2]
    assert "app.json 证据" in row[1]


def test_no_plaintext_credentials_anywhere():
    corpus = " ".join([
        C.CONCISE, C.UGC_DESC, C.FEEDBACK,
        " ".join(" ".join(map(str, row)) for row in C.TEST_ACCOUNTS),
        " ".join(" ".join(map(str, row)) for row in C.EXPERIENCE),
    ])
    assert ("Test" + "@") not in corpus
    assert not re.search(r"1[3-9][0-9]{9}", corpus)
    assert not re.search(r"(?<!\d)" + "123" + "456" + r"(?!\d)", corpus)
