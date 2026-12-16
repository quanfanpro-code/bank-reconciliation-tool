"""从同轮核对快照生成批次索引及按账户选取的完整交易组。"""
from collections import defaultdict
from decimal import Decimal
from pathlib import Path
from uuid import uuid4
import pandas as pd

from 排版共享 import 字母
from 排版计划 import 格样式, 应用底层主题, 新建簿计划
from 报告写入 import 渲染簿计划
from reporter import Reporter
from 核对历史 import 读取, 已平


def 记录(session):
    for path in sorted((session / "核对快照").glob("*.记录")):
        yield 读取(path)


def 保存(output, name, tables, links=()):
    output.mkdir(parents=True, exist_ok=True)
    path = output / f"{name}_{uuid4().hex[:10]}.xlsx"
    plan = 新建簿计划({title: Reporter._safe_table(pd.DataFrame(rows[1:], columns=rows[0]))
                    for title, rows in tables.items()})
    for sheet in plan.表:
        应用底层主题(sheet, 首列留白=False)
        sheet.冻结 = "B2"
        sheet.筛选 = f"A1:{字母(len(sheet.表.columns))}{len(sheet.表)+1}"
        for i, col in enumerate(sheet.表.columns):
            width = 55 if col in {"原表位置", "核对结果", "匹配依据", "待补资料", "原因"} else 23
            column = sheet.列计划取(i)
            column.宽 = 78 if col == "筛选条件" else width
            column.基础样式.自动换行 = True
            if col == "覆盖百分比":
                column.基础样式.数字格式 = '0.00"%"'
        sheet.默认行高 = 36
        for row in range(2, len(sheet.表)+2):
            sheet.行计划取(row).高 = 44
    for title, row, report in links:
        plan.取表(title).盖格(row, 1, 格样式(超链接=Path(report).resolve().as_uri(), 字色="0563C1", 下划线="single"))
    渲染簿计划(plan, path)
    return path


def 资料(data):
    summary = data["总览"]
    files = data["原件"]
    name = summary["公司"]
    account = summary["银行及账号"].strip(" ·")
    if not account:
        account = Path(next(f[0] for f in files if f)).stem
    return [name, account]


def 金额(row, pos):
    return Decimal(str(row[pos] or 0))


def 汇总(session, output, problems):
    parts = ["银行收入", "银行支出", "账上收入", "账上支出"]
    overview = [["分户报告", "公司", "银行及账号", "币种", "银行笔数", "账上笔数",
                 *parts, "收入差额", "支出差额", *["未确认"+s for s in parts], "搜索未完成原行数"]]
    missing = [["分户报告", "公司", "银行及账号", "待补资料"]]
    issues = [["分户报告", "公司", "银行及账号", "编号", "结果类型", "核对结果", "收入差额", "支出差额", "差异说明行"]]
    runs = [["分户报告", "公司", "银行及账号", "执行情况", "搜索未完成原行数", "可续算", "方式",
             "日期容差", "明显微小错报临界值", "实际执行重要性水平", "原表读取说明", "待复核组数"]]
    tables = dict(zip(["账户核对总览", "资料缺失情况", "重点差异事项", "核对执行情况"],
                      (overview, missing, issues, runs)))
    links = []
    for data in 记录(session):
        def add(sheet, row):
            sheet.append(["打开报告", *资料(data), *row])
            title = next(k for k, v in tables.items() if v is sheet)
            links.append((title, len(sheet), data["报告"]))
        reasons = ["缺少"+s for s, f in zip(("银行流水", "日记账"), data["原件"]) if not f]
        reasons.extend(data["范围冲突"])
        rows = data["明细"]
        units = defaultdict(list)
        for row in rows:
            units[row[14] or "未标明"].append(row)
        if not units:
            units["未标明"] = []
        restricted = data["受限"]
        for number, item in enumerate(data["差异"], 2):
            if item[1] == "范围说明":
                reasons.append(item[2])
            else:
                add(issues, [*item[:3], *item[5:7], number])
        notes = data.get("读取问题", [])
        if data["复核未完"]:
            notes = [*notes, f"尚有{data['复核未完']}次复核请求未完成"]
        if reasons or notes:
            add(missing, ["；".join(dict.fromkeys(reasons + notes))])
        cfg = data["设置"]
        review = sum(r[12] in {"存在多种可能", "对应待核实"} for r in {r[0]: r for r in rows}.values())
        add(runs, ["需核实范围" if reasons or notes else "已出表", restricted,
                   "是" if restricted or review else "无受限或待定组", cfg["search_mode"], cfg["tolerance_days"],
                   Decimal(str(cfg["clearly_trivial_threshold"])), Decimal(str(cfg["performance_materiality"])),
                   "；".join(notes), review])
        for currency, records in sorted(units.items()):
            sides = [[r for r in records if r[1] == s] for s in ("银行", "账上")]
            totals, pending = [], []
            for n, side in enumerate(sides):
                for pos in (3, 4):
                    known = data["原件"][n] and (side or len(units) == 1)
                    totals.append(sum(金额(r, pos) for r in side) if known else None)
                    pending.append(sum(金额(r, pos) for r in side if r[12] not in 已平) if known else None)
            comparable = not (reasons or None in totals or any("未计入" in s or "解析失败" in s for s in notes))
            differences = [totals[j] - totals[j+2] if comparable else None for j in range(2)]
            add(overview, [currency, *[len(g) if f and (g or len(units) == 1) else None for g,f in zip(sides,data["原件"])],
                           *totals, *differences, *pending, restricted if len(units)==1 else None])
    for problem in problems:
        base = ["未出表", problem.get("公司", ""), problem.get("账号") or problem.get("文件") or problem.get("银行流水")]
        reason = problem["原因"]
        if "有多个文件" in reason:
            reason += "，需核实期间是否重叠。" + "、".join(Path(p).name for side in ("银行流水", "日记账")
                                                  for p in problem[side])
        missing.append([*base, reason])
        runs.append([*base, problem["原因"]] + [None]*8)
    return 保存(output, "银行流水核对汇总表", tables, links)


def 专项(session, output, side, direction, *, percent=None, minimum=None, include=(), exclude=(),
       start=None, end=None, field=None, account=None, value_first=False, states=(), strict=False):
    if side not in ("银行", "账上") or direction not in ("收入", "支出"):
        raise ValueError("需要指定一侧和一个收付方向")
    if percent is not None and not 0 < percent <= 100:
        raise ValueError("累计比例应大于零且不超过100")
    if minimum is not None and minimum < 0 or start and end and start > end:
        raise ValueError("金额或起止日期有误")
    pos = 3 if direction == "收入" else 4
    summary = [["公司", "银行及账号", "币种", "方向", "原始范围金额", "入选金额", "覆盖百分比",
                "实际筛选分母", "入选笔数", "筛选条件", "资料范围"]]
    details = []
    for data in 记录(session):
        name = 资料(data)
        if account and account not in name[1]:
            continue
        cols = data["列"]
        if field and field not in cols:
            raise ValueError("找不到指定的筛选列")
        if not details:
            details.append(["公司", "银行及账号", "选取标记", *cols])
        units = defaultdict(list)
        selected = set()
        for i, r in enumerate(data["明细"]):
            day = str(r[2])[:10]
            if r[1] == side and 金额(r,pos) and (not start or day >= start) and (not end or day <= end):
                units[r[14] or "未标明"].append((i, r))

        def fits(row):
            text = str(row[cols.index(field)]) if field else " ".join(map(str, row[6:10]))
            return ((not states or row[12] in states) and (not include or any(k in text for k in include))
                    and not any(k in text for k in exclude))

        def amount(row):
            return abs(金额(row, pos))

        for unit, pool in units.items():
            total = sum(amount(r) for _, r in pool)
            eligible = [(i, r) for i, r in pool if value_first or fits(r)]
            base = sum(amount(r) for _, r in eligible)
            target = base * Decimal(str(percent or 100)) / 100
            taken = 0
            final = []
            for i, r in sorted(eligible, key=lambda pair: -amount(pair[1])):
                if taken >= target or minimum is not None and (amount(r) < minimum or strict and amount(r) == minimum):
                    break
                taken += amount(r)
                if not value_first or fits(r):
                    selected.add(i)
                    final.append(amount(r))
            covered = sum(final)
            criteria = "金额优先" if value_first else "内容优先"
            criteria += f"，按绝对值，比例{percent or 100}%，单笔{'超过' if strict else '至少'}{minimum or 0}元"
            criteria += f"，{field or '对方摘要备注凭证'}含{'、'.join(include) or '不限'}，排除{'、'.join(exclude) or '无'}"
            criteria += f"，{start or '起始'}至{end or '结束'}，状态{'、'.join(states) or '全部'}"
            warning = "只计已读记录，范围待核" if (data["范围冲突"] or not all(data["原件"])
                or data.get("读取问题") or any(r[12]=="资料不完整" for r in data["明细"])) else "本次已读范围"
            summary.append([*name, unit, side+direction, total, covered, covered*100/total, base,
                            len(final), criteria, warning])
        groups = {data["明细"][i][0] for i in selected}
        for i, r in enumerate(data["明细"]):
            if r[0] not in groups or (i not in selected and r[12] in {"资料不完整", "核对范围不一致", "未找到对应", "搜索未完成"}):
                continue
            r[2] = pd.Timestamp(r[2])
            for p in (3, 4, 5):
                r[p] = Decimal(str(r[p])) if r[p] not in (None,"","nan","NaN") else None
            details.append([*name, "入选" if i in selected else "同组关联", *r])
    if len(summary) == 1:
        raise ValueError("无可用于该方向的已保存记录，请检查历史目录和筛选范围")
    return 保存(output, "专项核对清单", {"筛选口径": summary, "完整匹配组": details})
