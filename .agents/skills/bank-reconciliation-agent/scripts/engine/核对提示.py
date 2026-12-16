"""把可核实的关系和搜索限制分别带到报告。"""
from collections import Counter
import pandas as pd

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
            text = f"组合搜索未完成，{basis or '搜索受限'}，暂未确认对应关系。可继续深入核对"
        else:
            status = "未找到对应"
        if limited and status not in {"已核对", "整组核对一致", "已冲销", "资料不完整", "核对范围不一致"}:
            self.unfinished.update(limited)
            if status != "搜索未完成":
                text += "。组合搜索未完成"
        self.counts[status] += 1
        return status, basis or text, text

    def 总览(self):
        return [
            ("核对方式", getattr(self.matcher.config, "search_mode", "自动")),
            ("逐笔及合并确认组数", self.counts["已核对"]),
            ("整组核对一致组数", self.counts["整组核对一致"]),
            ("存在多种可能组数", self.counts["存在多种可能"]),
            ("对应待核实组数", self.counts["对应待核实"]),
            ("日期容差", f"{self.matcher.config.tolerance_days} 天"),
            ("搜索未完成原行数", len(self.unfinished)),
            ("搜索说明", "受限记录可继续深入核对，未将其认定为漏记" if self.unfinished else "没有因组合搜索受限而待续算的未确认记录"),
        ]
