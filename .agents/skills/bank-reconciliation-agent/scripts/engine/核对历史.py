"""只写本次任务。使用带校验的 JSON 留存报告和组合进度，不加载外部代码。"""
from dataclasses import asdict
from hashlib import sha256, file_digest
import json
from pathlib import Path
from uuid import uuid4

from matcher import _CombinationTaskResult

已平 = {"已核对", "整组核对一致", "已冲销"}


def 编码(value):
    return json.dumps(value, ensure_ascii=False, default=str, separators=(",", ":"), sort_keys=True)


def 指纹(value):
    return sha256(编码(value).encode()).hexdigest()


def 文件校验(path):
    with path.open("rb") as src:
        return file_digest(src, "sha256").hexdigest()


def 版本():
    root = Path(__file__).parent
    return 指纹([(p.name, 文件校验(p)) for p in sorted(root.glob("*.py"))] +
              [("入口", 文件校验(root.parent / "运行核对.py"))])


def 落盘(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix("." + uuid4().hex + ".new")
    body = 编码(data)
    temp.write_text(sha256(body.encode()).hexdigest() + chr(10) + body, encoding="utf-8")
    if path.exists():
        raise FileExistsError("记录已存在，请使用新任务目录")
    temp.rename(path)


def 读取(path):
    digest, body = path.read_text(encoding="utf-8").split(chr(10), 1)
    if digest != sha256(body.encode()).hexdigest():
        raise ValueError("核对记录不完整，请用原件重新核对")
    return json.loads(body)


class 组合记录:
    """同一份原件、配置和相同候选窗口才可使用。中断的末行、受限任务都重新计算。"""
    def __init__(self, session, resume, source):
        self.folder = session / "组合进度"
        self.folder.mkdir(parents=True, exist_ok=True)
        self.path = self.folder / (指纹(source) + ".jsonl")
        self.saved = {}
        if resume:
            previous = resume / "组合进度" / self.path.name
            if previous.is_file():
                with previous.open("rb") as stream:
                    for line in stream:
                        try:
                            digest, key, value = json.loads(line)
                            if digest == 指纹([key, value]):
                                self.saved[key] = value
                        except (ValueError, TypeError, OverflowError):
                            continue

    def lookup(self, key, args):
        idx, day, amount, data, cfg = args
        window = [(int(r["index"]), int(r["amount_decimal"]), str(r["date"]), r.get("stable_key"), bool(r["matched"]))
                  for r in data["view_dict"]]
        name = 指纹([key, str(day), int(amount), window, cfg.expand_depth, cfg.max_candidates, cfg.max_dfs_depth])
        value = self.saved.get(name)
        if value:
            result = _CombinationTaskResult(**value)
            if result.source_idx == idx and not result.exhaustion_reason and not result.candidate_truncated:
                return name, result
        return name, None

    def save(self, key, outcome):
        if outcome.exhaustion_reason or outcome.candidate_truncated:
            return
        value = asdict(outcome)
        with self.path.open("a", encoding="utf-8") as f:
            print(编码([指纹([key, value]), key, value]), file=f)


def 对比(old, new):
    if not old:
        return {}
    def index(rows):
        groups = {}
        for r in rows:
            groups.setdefault(r[0], []).append((r[1], r[11], str(r[2]), str(r[3]), str(r[4])))
        states = {r[0]: r[12] for r in rows}
        return {tuple(sorted(group)): states[key] for key, group in groups.items()}
    before, after = index(old["明细"]), index(new["明细"])
    # 原件变化时，行号可能重排，报告只给两轮的数量，不把位移算作新增匹配。
    changed = old["原件"] != new["原件"]
    diff = {"原件变化": changed, "上次受限行数": old["受限"], "本次受限行数": new["受限"],
            "上次已平组数": sum(s in 已平 for s in before.values()), "本次已平组数": sum(s in 已平 for s in after.values())}
    if not changed:
        diff["新增确认组"] = [k for k, s in after.items() if s in 已平 and before.get(k) not in 已平]
        diff["不再沿用组"] = [k for k, s in before.items() if s in 已平 and after.get(k) not in 已平]
    return diff


class 账户记录:
    def __init__(self, session, resume, paths, config, settings, build):
        self.paths = paths
        self.files = self.check()
        self.settings = asdict(config)
        rules = {k: v for k, v in self.settings.items() if k not in {"search_mode", "focus_amount", "combination_global_time_limit_seconds"}}
        self.signature = 指纹([self.files, rules, settings, build])
        self.name = 指纹([str(p) for p in paths]) + ".记录"
        self.target = session / "核对快照" / self.name
        self.old = None
        if resume:
            previous = resume / "核对快照" / self.name
            if previous.exists():
                try:
                    self.old = 读取(previous)
                except (ValueError, OSError):
                    pass
        self.cache = 组合记录(session, resume, self.signature)

    def check(self):
        return [[str(p), 文件校验(p)] if p else None for p in self.paths]

    def reuse(self):
        old = self.old
        if not old or self.signature != old["签名"] or old["受限"] or old["复核未完"]:
            return None
        if old["设置"] != json.loads(编码(self.settings)):
            return None
        report = Path(old["报告"])
        if report.suffix.lower() != ".xlsx" or not report.is_file() or 文件校验(report) != old["报告校验"]:
            return None
        if self.cache.saved:
            with self.cache.path.open("x", encoding="utf-8") as f:
                for key, value in self.cache.saved.items():
                    print(编码([指纹([key, value]), key, value]), file=f)
        落盘(self.target, {**old, "前后比较": 对比(old, old)})
        return report

    def finish(self, report, matcher, review):
        if self.files != self.check():
            raise ValueError("核对期间原件已变化，本次报告不可使用，请重新核对")
        overview, columns, rows, pending, hints = matcher.audit_result
        scope = [item.name for item in getattr(matcher, "scope_conflicts", ())]
        data = {"签名": self.signature, "原件": self.files, "设置": self.settings,
                "报告": str(report), "报告校验": 文件校验(Path(report)), "总览": dict(overview),
                "列": columns, "明细": rows, "差异": pending, "受限": len(hints.unfinished),
                "范围冲突": scope, "复核未完": review["超时"] + review["未复核"],
                "读取问题": [v for k,v in overview if k == "原表读取说明" or k.startswith("范围提示·")],
                "计算": dict(getattr(matcher, "search_stats", {})), "候选": [
                    [c.candidate_id, c.bank_idxs, c.journal_idxs, c.match_type]
                    for c in matcher.candidates if c.is_ambiguous],
                "限制": {k: sorted(v) for k, v in getattr(matcher, "_combination_source_sets", {}).items()
                         if k not in {"generic", "fully_searched"}}}
        # 比较前后统一日期与十进制的序列化表示。
        changes = 对比(self.old, data)
        data["前后比较"] = changes
        落盘(self.target, data)
        return {"前后比较": changes, "搜索未完成": data["受限"], "计算": data["计算"],
                "续算明细": hints.续算明细()}
