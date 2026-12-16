"""从仓库外运行，确保所有被测模块来自技能。"""
from pathlib import Path
import runpy
import sys

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / ".agents/skills/bank-reconciliation-agent/scripts"
sys.path.insert(0, str(SCRIPTS / "engine"))
samples = runpy.run_path(str(ROOT / "tests/test_异常优先核对.py"))
frame, skill = samples["frame"], samples["skill"]
from data_structures import MatcherConfig
from reporter import Reporter


def 组合(上限=100000, **参数):
    bank = frame(*[(f"2026-01-{19+i}", -x, "转账", {})
                   for i, x in enumerate([105000, 107000, 149000, 185000, 131000])])
    journal = frame(("2026-01-22", -439000, "付款", {}))
    config = MatcherConfig(tolerance_days=4, dfs_date_window=4, performance_materiality=25000,
                           clearly_trivial_threshold=2500, combination_node_limit_per_source=上限, **参数)
    return skill.SkillMatcher(bank, journal, config)


def test_搜索提前结束不可误写为银行无对应(tmp_path):
    m = 组合(1)
    m.run()
    path = tmp_path / "受限.xlsx"
    Reporter(m)._generate_report(str(path))
    w = load_workbook(path, read_only=True)
    assert len(w.sheetnames) == 6
    assert "搜索未完成" in w["交易明细"]["K5"].value
    assert "银行未找到对应" not in w["差异说明"]["C5"].value
    assert dict(w["核对总览"].values)["搜索未完成原行数"] == 1
    w.close()


def test_主动续算单笔重大只问一次(tmp_path):
    m = 组合(1)
    m.run()
    Reporter(m)._generate_report(str(tmp_path / "受限.xlsx"))
    hints = m.audit_result[-1]
    lines = hints.续算明细()
    assert len(lines) == 1
    row = lines[0]
    assert (row["来源"], row["方向"], row["重大原行数"], row["重大金额"]) == ("账上", "支出", 1, "439000.00")
    from 核对提示 import 续算建议
    result = 续算建议([{"续算明细": lines}, {"续算明细": lines}], m.config)
    assert result["重大原行数"] == 2
    assert result["选项"] == ["只深入查重大交易", "深入查全部剩余交易", "直接交付当前报告"]
    assert result["重大起点"] == "25000.0001"
    assert not 续算建议([], m.config)


def test_主动续算金额边界与分开累计():
    from 核对提示 import 核对提示, 续算建议
    from dataclasses import replace
    m = 组合()
    m.bank = frame(("2026-01-01", 25000, "转账", {}), ("2026-01-01", -24000, "转账", {}),
                   ("2026-01-02", 18000, "转账", {}), ("2026-02-04", 17000, "转账", {}))
    m.bank["currency"] = ["CNY", "CNY", "USD", "CNY"]
    keys = {("bank", i) for i in range(4)}
    m._combination_source_sets = {"global_timeout_unprocessed": keys}
    h = 核对提示(m)
    h.unfinished = keys
    def ask():
        return 续算建议([{"续算明细": h.续算明细()}], m.config)
    assert not ask()
    m.bank.at[2, "currency"] = "CNY"
    result = ask()
    assert result["重大原行数"] == 0 and result["选项"] == ["深入查全部剩余交易", "直接交付当前报告"]
    assert "43000.00" in str(h.续算明细())
    m.config = replace(m.config, search_mode="深入")
    assert not ask()
    m.config = replace(m.config, search_mode="自动")
    h.limits = {"worker_failure": keys}
    assert not ask()
    h.limits = {"depth_limited": keys}
    from types import SimpleNamespace
    m.rounds = SimpleNamespace(deep=keys)
    assert not ask()


def test_深入后仍受限应提示回查原件(tmp_path):
    m = 组合(1, search_mode="深入")
    m.run()
    p = tmp_path / "深入.xlsx"
    Reporter(m)._generate_report(str(p))
    w = load_workbook(p, read_only=True)
    note = dict(w["核对总览"].values)["搜索说明"]
    assert "可继续深入" not in note and "原件" in note
    assert "可继续深入" not in str(list(w["交易明细"].values))
    assert m.audit_result[-1].续算明细() == []
    w.close()


def test_出表后按建议续算且不再追问(tmp_path):
    from dataclasses import replace
    from decimal import Decimal
    b, j = 输入(tmp_path, "000001", 数据=([(19,-105000),(20,-107000),(21,-149000),(22,-185000),(23,-131000)],[(22,-439000)]))
    cfg = MatcherConfig(tolerance_days=4, dfs_date_window=4, performance_materiality=25000,
                        clearly_trivial_threshold=2500, combination_global_time_limit_seconds=0)
    first = skill.entry.run_accounts(b, j, tmp_path / "报告", cfg, tmp_path / "首轮", matcher_factory=skill.SkillMatcher)
    assert not first["待处理"], first
    old = Path(first["完成"][0]["报告"])
    content = old.read_bytes()
    advice = first["续算建议"]
    assert advice and advice["重大原行数"] > 0, first
    deep = replace(cfg, search_mode="深入", focus_amount=Decimal(advice["重大起点"]),
                   combination_global_time_limit_seconds=1800)
    again = skill.entry.run_accounts(b, j, tmp_path / "报告", deep, tmp_path / "续算",
        matcher_factory=skill.SkillMatcher, resume=tmp_path / "首轮")
    assert not again["待处理"] and again["续算建议"] is None
    assert again["完成"][0]["前后比较"]["新增确认组"]
    assert content == old.read_bytes()


def test_同一批数据正常搜索要给出依据(tmp_path):
    m = 组合()
    m.run()
    path = tmp_path / "完成.xlsx"
    Reporter(m)._generate_report(str(path))
    w = load_workbook(path, read_only=True)
    rows = list(w["交易明细"].values)
    assert rows[0][12:14] == ("核对状态", "匹配依据")
    assert rows[4][12] == "已核对" and "组合" in rows[4][13]
    assert sum(r[4] for r in rows[1:4]) == rows[4][4] == 439000
    assert len(set(r[11] for r in rows[1:])) == 6
    w.close()


def test_自动补搜只对受限交易且不改日期金额条件():
    m = 组合(search_mode="自动")
    m.run()
    assert m.search_stats["基础"] > 0
    assert m.search_stats["深入"] >= 1
    assert m.config.tolerance_days == 4
    assert all(c.metrics.total_diff_li == 0 for c in m.selected_candidates)
    assert m.selected_candidates[0].bank_idxs == (0, 2, 3)


def test_快速与极短时限不冒充完整搜索():
    m = 组合(search_mode="快速", combination_global_time_limit_seconds=0)
    m.run()
    assert m.search_stats["深入"] == 0
    assert m._combination_source_sets["global_timeout_unprocessed"]
    assert not m.selected_candidates


def test_续算校验原件参数及完整报告(tmp_path):
    b, j = 输入(tmp_path, "000001")
    def run(name, prev=None, days=3):
        result = skill.entry.run_accounts(b, j, tmp_path / "输出",
            MatcherConfig(tolerance_days=days, dfs_date_window=days), tmp_path / name,
            matcher_factory=skill.SkillMatcher, resume=prev)
        assert not result["待处理"], result
        return result["完成"][0]
    first = run("首轮")
    assert run("续算", tmp_path / "首轮")["报告"] == first["报告"]
    assert run("改参数", tmp_path / "续算", 2)["报告"] != first["报告"]
    with b.open("a", encoding="utf-8") as stream:
        stream.write("2026-12-31,加款,500,000001,CNY\n")
    next_run = run("补资料", tmp_path / "首轮")
    assert next_run["报告"] != first["报告"]
    assert next_run["前后比较"]["原件变化"]
    assert Path(first["报告"]).exists()
    # 模拟中断留下的损坏快照，原有完整历史保持不动。
    broken = tmp_path / "中断" / "核对快照"
    broken.mkdir(parents=True)
    (broken / next((tmp_path / "补资料" / "核对快照").glob("*.记录")).name).write_bytes(b"bad")
    assert run("恢复", broken.parent)["报告"] != next_run["报告"]


def 输入(folder, account, 数据=None):
    paths = []
    for side in ["流水", "账簿"]:
        path = folder / side / f"示例公司-示例银行-{account}.csv"
        path.parent.mkdir(exist_ok=True)
        path.write_text("日期,摘要,交易金额,本方账号,币种\n" +
                        "".join(f"2026-12-{day},货款,{amount},{account},CNY\n"
                                for day, amount in (数据[len(paths)] if 数据 else [(24, 800), (26, 200), (27, -300)])), encoding="utf-8-sig")
        paths.append(path)
    return paths


def test_中断后复用已完成组合搜索并重建关系(tmp_path):
    from 核对历史 import 组合记录
    a = 组合()
    a.search_cache = 组合记录(tmp_path / "首轮", None, "输入")
    a.run()
    b = 组合(search_mode="深入")
    b.search_cache = 组合记录(tmp_path / "新轮", tmp_path / "首轮", "输入")
    b.run()
    assert b.search_stats["复用"] >= 1
    assert [(c.bank_idxs, c.journal_idxs) for c in b.selected_candidates] == [((0, 2, 3), (0,))]


def test_批量四表缺户不补零筛选保留全组和分母(tmp_path):
    b, j = 输入(tmp_path, "000001")
    输入(tmp_path, "000002")
    extra = b.parent / "示例公司-示例银行-000003.csv"
    extra.write_text(b.read_text(encoding="utf-8-sig").replace("000001", "000003"), encoding="utf-8-sig")
    session = tmp_path / "本轮"
    result = skill.entry.run_accounts(b.parent, j.parent, tmp_path / "报告", MatcherConfig(closing_day=25),
                                      session, matcher_factory=skill.SkillMatcher)
    assert len(result["完成"]) == 3, result
    assert result["续算建议"] is None
    w = load_workbook(result["汇总"], read_only=False)
    assert w.sheetnames == ["账户核对总览", "资料缺失情况", "重点差异事项", "核对执行情况"]
    assert w.worksheets[0]["A2"].hyperlink
    assert "缺少" in str(list(w.worksheets[1].values))
    w.close()
    from 批次底稿 import 专项
    path = 专项(session, tmp_path, "银行", "收入", percent=80, include=["货款"])
    w = load_workbook(path, read_only=True)
    rows = list(w["筛选口径"].values)
    assert len(rows) == 4 and all(row[4:6] == (1000, 800) for row in rows[1:])
    assert len(list(w["完整匹配组"].values)) == 6
    w.close()
    for first, base in [(False, 200), (True, 1000)]:
        path = 专项(session, tmp_path, "银行", "收入", percent=80, include=["200"],
                  field="收入金额", value_first=first, account="000001")
        w = load_workbook(path, read_only=True)
        row = list(w["筛选口径"].values)[1]
        assert row[7] == base and row[5] == (0 if first else 200)
        w.close()
    path = 专项(session, tmp_path, "账上", "支出", minimum=300, strict=True)
    w = load_workbook(path, read_only=True)
    assert [r[5] for r in list(w["筛选口径"].values)[1:]] == [0, 0]
    w.close()


def test_同一户两份不同流水不可自动拼接(tmp_path):
    b, j = 输入(tmp_path, "000001")
    p = b.with_name("同户另一期间.csv")
    p.write_text(b.read_text(encoding="utf-8-sig").replace("800", "801"), encoding="utf-8-sig")
    result = skill.entry.run_accounts(b.parent, j.parent, tmp_path / "输出", MatcherConfig(),
                                      tmp_path / "任务", matcher_factory=skill.SkillMatcher)
    assert not result["完成"]
    w = load_workbook(result["汇总"], read_only=True)
    assert "重叠" in str(list(w["资料缺失情况"].values))
    w.close()


def test_两套合计相等时双方候选均提示争用(tmp_path):
    b = frame(*[(f"2026-04-0{i}", amount, "货款", {})
                for i, amount in enumerate([60000, 40000, 70000, 30000], 1)])
    j = frame(("2026-04-01", 100000, "货款", {}))
    m = samples["run"](b, j)
    p = tmp_path / "争用.xlsx"
    Reporter(m)._generate_report(str(p))
    w = load_workbook(p, read_only=True)
    rows = list(w["交易明细"].values)[1:]
    assert len(rows) == 5 and len({(r[1], r[11]) for r in rows}) == 5
    assert {r[12] for r in rows} == {"存在多种可能"}
    assert all("第2、3行" in r[13] and "第4、5行" in r[13] for r in rows)
    assert "未找到对应" not in str(list(w["差异说明"].values))
    w.close()


def test_跨年分期不动交易日():
    from 核对提示 import 所属期间
    from datetime import date
    assert 所属期间(date(2026, 11, 26), 25, True) == "2026-12"
    assert 所属期间(date(2026, 12, 26), 25, True) == "2026-12"
    assert 所属期间(date(2026, 12, 26), 25, False) == "2027-01"
