"""把可核实的关系和搜索限制分别带到报告。"""
from collections import Counter, defaultdict
from decimal import Decimal

import pandas as pd
from precision_engine import PrecisionEngine

限制 = {
    "node_budget_exhausted": "达到组合搜索次数上限",
    "task_timeout": "本笔搜索超时",
    "global_timeout_unprocessed": "账户搜索时间已用完",
    "worker_failure": "计算任务异常",
    "truncated": "候选过多，未检查全部记录",
    "depth_limited": "未检查更大笔数组合",
}


def 所属期间(day, closing, december):
    month = pd.Timestamp(day).to_period("M")
    return str(month + int(bool(closing and day.day > closing and not (day.month == 12 and december))))


def 续算建议(results, config):
    """全批只问一次。只合并行数，金额留在各户同侧同方向同币种的月份内。"""
    if config.search_mode == "深入":
        return None
    rows = [r for account in results for r in account.get("续算明细", ())]
    major = sum(r["重大原行数"] for r in rows)
    if not major and not any(r["累计超过"] for r in rows):
        return None
    choices = ["深入查全部剩余交易", "直接交付当前报告"]
    result = {"选项": choices, "重大原行数": major, "可再查原行数": sum(r["原行数"] for r in rows)}
    if major:
        choices.insert(0, "只深入查重大交易")
        # --focus-amount 包含下限，重大交易必须严格超过实际执行重要性水平。
        threshold = PrecisionEngine.to_integer_li(config.performance_materiality)
        result["重大起点"] = str(Decimal(threshold + 1) / PrecisionEngine.SCALE)
    return result


class 核对提示:
    def __init__(self, matcher):
        self.matcher = matcher
        self.by_id = {c.final_match_id: c for c in matcher.selected_candidates}
        by_candidate = {c.candidate_id: c for c in matcher.candidates}
        self.competition = {}
        for chosen in matcher.selected_candidates:
            if not chosen.is_ambiguous or chosen.evidence.get("agent_confirmed"):
                continue
            for k in chosen.evidence.get("alternative_candidate_ids", ()):
                other = by_candidate.get(k)
                if not other or other.evidence.get("selection_ineligible"):
                    continue
                pair = matcher._original_rows(chosen) + "；" + matcher._original_rows(other)
                for side, indices in (("bank", other.bank_idxs), ("journal", other.journal_idxs)):
                    for i in indices:
                        self.competition.setdefault((side, i), pair)
        self.limits = getattr(matcher, "_combination_source_sets", {})
        self.counts = Counter()
        self.unfinished = set()

    def 说明(self, item, text, conflict):
        keys = [(side, i) for side, name in (("bank", "银行索引"), ("journal", "日记账索引"))
                for i in item[name]]
        candidate = self.by_id.get(item["匹配ID"])
        basis = ""
        limited = {key for key in keys if key in self.limits.get("budget_exhausted", ())}
        if conflict or item.get("明细覆盖不足"):
            status = "资料不完整" if not conflict or getattr(self.matcher, "empty_unverified_sides", None) else "核对范围不一致"
        elif item["程序结论"] in {"账内更正已闭合", "银行冲正已闭合"}:
            status = "已冲销"
        elif candidate:
            ev = candidate.evidence
            basis = ev.get("verified_reconciliation", "")
            if candidate.match_type == "combination_dfs":
                basis = "组合求和，" + (basis or "对照原始收付记录")
            if ev.get("agent_confirmed") and candidate.llm_decision:
                basis = candidate.llm_decision.reason
            if candidate.metrics.total_diff_li:
                status = "存在金额差异"
            elif candidate.match_type == "skill_closed_cover":
                status = "整组核对一致"
                basis = "整组收支分别相符，未强行指定逐笔关系"
            elif candidate.is_ambiguous and not ev.get("agent_confirmed"):
                status = "存在多种可能"
                text = "存在多种可能，金额相符但逐笔关系待核实"
                basis = next((self.competition[k] for k in keys if k in self.competition),
                             self.matcher._original_rows(candidate))
            elif item["核对方式"] == "自动确认":
                status = "整组核对一致" if min(len(candidate.bank_idxs), len(candidate.journal_idxs)) > 1 else "已核对"
            else:
                status = "对应待核实"
        elif any(k in self.competition for k in keys):
            status = "存在多种可能"
            text = "另一种配法涉及本笔，需核实对应关系。暂按当前分组列出差额"
            basis = next(self.competition[k] for k in keys if k in self.competition)
        elif limited:
            status = "搜索未完成"
            basis = "；".join(reason for k, reason in 限制.items() if limited.intersection(self.limits.get(k, ())))
            text = f"组合搜索未完成，{basis or '搜索受限'}，暂未确认对应关系。请结合原件复核"
        else:
            status = "未找到对应"
        if limited and status not in {"已核对", "整组核对一致", "已冲销", "资料不完整", "核对范围不一致"}:
            self.unfinished.update(limited)
            if status != "搜索未完成":
                text += "。组合搜索未完成"
        self.counts[status] += 1
        return status, basis or text, text

    def 续算明细(self):
        cfg = self.matcher.config
        if cfg.search_mode == "深入":
            return []
        threshold = PrecisionEngine.to_integer_li(cfg.performance_materiality)
        deep = getattr(getattr(self.matcher, "rounds", None), "deep", ())
        groups = defaultdict(list)
        for side, index in sorted(self.unfinished):
            key = (side, index)
            reasons = [k for k in 限制 if key in self.limits.get(k, ())]
            # 已在深入轮触及固定上限时，重复同样的窗口无益。
            if "worker_failure" in reasons or not reasons:
                continue
            if key in deep and all(k in {"depth_limited", "truncated"} for k in reasons):
                continue
            record = getattr(self.matcher, side).loc[index]
            value = int(record["amount_decimal"])
            unit = record.get("currency")
            unit = str(unit).strip() if pd.notna(unit) else ""
            group = ("银行" if side == "bank" else "账上", "收入" if value > 0 else "支出",
                     unit or "未标明", pd.Timestamp(record["date"]).strftime("%Y-%m"))
            groups[group].append((abs(value), reasons))
        summary = []
        for (source, direction, unit, month), records in sorted(groups.items()):
            major = [v for v, _ in records if v > threshold]
            total = sum(v for v, _ in records)
            reasons = {kind for _, kinds in records for kind in kinds}
            summary.append({"来源": source, "方向": direction, "币种": unit, "月份": month,
                            "原行数": len(records), "金额": str(PrecisionEngine.from_integer_li(total)),
                            "重大原行数": len(major), "重大金额": str(PrecisionEngine.from_integer_li(sum(major))),
                            "累计超过": total > threshold,
                            "原因": [label for k, label in 限制.items() if k in reasons]})
        return summary

    def 总览(self):
        note = "没有因组合搜索受限而待续算的未确认记录"
        if self.unfinished:
            note = "搜索受限，不能据此认定漏记。请按明细中的原因回查原件"
            if self.matcher.config.search_mode == "深入":
                note = "深入查找后仍有受限记录。请回查原件，结合凭证或回单核实"
        return [
            ("核对方式", getattr(self.matcher.config, "search_mode", "自动")),
            ("逐笔及合并确认组数", self.counts["已核对"]),
            ("整组核对一致组数", self.counts["整组核对一致"]),
            ("存在多种可能组数", self.counts["存在多种可能"]),
            ("对应待核实组数", self.counts["对应待核实"]),
            ("日期容差", f"{self.matcher.config.tolerance_days} 天"),
            ("搜索未完成原行数", len(self.unfinished)),
            ("搜索说明", note),
        ]
