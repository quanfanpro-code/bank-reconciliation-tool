"""先给两侧待查交易基础搜索机会，再集中处理有未搜索空间的来源行。"""
from collections import Counter
from dataclasses import replace
import os
import time

import psutil
from precision_engine import PrecisionEngine


class 分轮搜索:
    def __init__(self, matcher):
        self.m = matcher
        cfg = matcher.config
        free = min(psutil.virtual_memory().available / 2**30, cfg.memory_limit_gb)
        self.workers = max(1, min(int(free / 0.6), os.cpu_count() or 1, 6))
        self.mode = cfg.search_mode
        self.stats = Counter()
        matcher.search_stats = self.stats
        self.tasks = {}
        self.outcomes = {}
        self.initial_truncation = set()
        self.deep = set()
        self.cache = getattr(matcher, "search_cache", None)
        self.keys = {}
        self.limit = 30 if self.mode == "快速" or free < 1.5 else 34
        matcher.run_parameters["combination_search"]["candidate_limit"] = self.limit
        self.deadline = matcher._combination_global_deadline

    def collect(self, side, tasks):
        self.tasks[side] = tasks
        self.initial_truncation.update(self.m._combination_source_sets["truncated"])

    def lookup(self, key, args):
        if self.cache is None:
            return None
        digest, saved = self.cache.lookup(key, args)
        self.keys[key] = digest
        if saved is not None:
            self.stats["复用"] += 1
        return saved

    def record(self, key, outcome):
        self.outcomes[key] = outcome
        if self.cache:
            self.cache.save(self.keys[key], outcome)

    def run(self):
        m, cfg = self.m, self.m._execution_config
        sets = m._combination_source_sets
        # 给每个方向保留时间。基础阶段未完成的交易可以在第二轮重新进入。
        start = time.monotonic()
        duration = max(0, self.deadline - start)
        base = duration * (1 if self.mode == "快速" else 0.55)
        total = sum(map(len, self.tasks.values()))
        share = base * self.workers / max(1, total)
        nodes = min(cfg.combination_node_limit_per_source, max(2000, min(100000, int(share * 50000))))
        if self.mode == "快速":
            nodes = min(nodes, 20000)
        quick = replace(cfg, max_candidates=min(30, cfg.max_candidates),
                        combination_node_limit_per_source=nodes,
                        combination_task_timeout_seconds=min(cfg.combination_task_timeout_seconds, max(0.1, share)))
        seen = 0
        for side, tasks in self.tasks.items():
            seen += len(tasks)
            m._combination_global_deadline = start + base * seen / total
            self.stats["基础"] += len(tasks)
            m._run_tasks(side, [(args[:4] + (quick,), key) for args, key in tasks])
        m._combination_global_deadline = self.deadline
        if self.mode == "快速" or m.stopping:
            return

        important = PrecisionEngine.to_integer_li(cfg.performance_materiality)
        focus = PrecisionEngine.to_integer_li(cfg.focus_amount)
        queue = []
        for side, tasks in self.tasks.items():
            for args, key in tasks:
                prior = self.outcomes.get(key)
                amount = abs(int(args[2]))
                if amount < focus or (prior is not None and prior.fully_searched):
                    continue
                if prior and prior.legacy_result and not prior.exhaustion_reason and not prior.candidate_truncated:
                    # 小窗口可低成本排除更深的竞争组合。
                    if len(args[3]["view_dict"]) > 16 and self.mode != "深入":
                        continue
                queue.append((amount < important, -amount, key, args))
        queue.sort(key=lambda entry: entry[:3])
        if not queue:
            return
        # 单笔硬限制用于受控运行，普通运行按剩余时间、内存与业务金额调配。
        for i in range(0, len(queue), 128):
            if m.stopping or time.monotonic() >= self.deadline:
                break
            pending = {}
            for small, _, key, args in queue[i:i + 128]:
                factor = 1 if small else 2
                if self.mode == "深入":
                    factor *= 2
                deep = replace(cfg, expand_depth=True, max_candidates=self.limit,
                               combination_node_limit_per_source=min(600000, factor * cfg.combination_node_limit_per_source)
                               if cfg.combination_node_limit_per_source >= 100000 else cfg.combination_node_limit_per_source)
                pending.setdefault(key[0], []).append((args[:4] + (deep,), key))
                self.stats["深入"] += 1
                self.deep.add(key)
                for name, keys in sets.items():
                    if name != "generic":
                        keys.discard(key)
                if key in self.initial_truncation:
                    sets["truncated"].add(key)
                    sets["budget_exhausted"].add(key)
            for side, tasks in pending.items():
                m._run_tasks(side, tasks)
        m._sync_combination_search_counts()
