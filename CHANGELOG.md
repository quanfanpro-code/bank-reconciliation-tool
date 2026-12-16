# 更新日志

[返回使用指南](readme.md) · [查看主分支提交记录](https://github.com/quanfanpro-code/bank-reconciliation-tool/commits/master/)

这里按使用者能感知的变化整理。同一次升级的开发、修复和验证合并说明。Skill 从 2026 年 11 月 23 日开始单列，更早的桌面程序沿革放在后半部分。早期记录沿用实际提交日期。

## 2026.12.16　银行核对 Skill 重大升级

### 助手会主动询问是否继续

- 常规核对先完成并保存报告。若仍有值得进一步搜索的原行，助手说明限制原因、可再查原行数和金额，整批只问一次。用户可选只查重大交易、查全部剩余交易或直接交付。
- 单笔金额严格超过项目实际执行重要性水平时，推荐先查重大交易。刚好相等不属于单笔超过。若只有同户、同月、同币种、同侧、同方向累计超过，则推荐查全部剩余交易，不显示无对象的重大交易选项。
- 银行和账上金额分别列示。搜索受限金额不能当作错报金额。已确认、已冲销、资料不完整、计算异常或已深入至固定上限的记录不会单独引发续算询问。已选择深入后仍受限的，说明原因并交付，不循环询问。
- 助手在对话中给出选择。直接运行脚本时，可从最后一行的“续算建议”和各户的“续算明细”获取判断，脚本不等待键盘输入。

### 核对和报告

1. **合笔查找。** 默认先做基础搜索，再利用剩余时间优先查大额、复杂的组合。保留快速查看和深入两种选择。多查一轮仍须核实日期、收付方向、凭证、用途和原行占用情况。
2. **可追溯的依据。** 单户仍为六张工作表。两张明细表增加核对状态、匹配依据、币种和所属会计期间。总览标明受限行数、范围限制和日期容差。多种配法相互争用时，同时提示备选原行。整组收支相符不等于逐笔唯一对应。
3. **续算和变化说明。** 相同条件下可复用校验通过的完整报告或组合计算。中断后可从已保存进度继续。原件不变时比较新增确认和不再沿用的分组，原件变化时不按行号强行对照。
4. **批量汇总。** 每户保留原报告，另生成账户核对总览、资料缺失情况、重点差异事项、核对执行情况。缺失一侧的金额及不可比较的差额留空。内容不同的同户多份文件提示检查期间重叠。
5. **专项筛选。** 可从任务记录按账户、侧别、收支方向、日期、状态、金额、覆盖比例和文字筛选。可调整排除条件和金额筛选的先后次序。标出实际分母，入选行和同组关联行分开。
6. **结账期间。** 支持指定结账日和 12 月例外，原始日期、自然月报表与日末余额保持原口径。

基础实现见 [1e1b2a4](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1e1b2a495806451c67153b0686d755c5adeaeea8)。本次补充主动提醒和版本记录，验证方法见[验收记录](docs/reviews/2026-12-16-主动续算与版本记录-review.md)。

### 老用户升级

- 更新整个技能文件夹，保留原始账表、旧任务目录和已交付报告。新版继续只需日期容差、明显微小错报临界值及实际执行重要性水平三个项目参数。
- 新版本会核实程序和原件。程序或原件变化时可能重新计算。已有完整快照可供专项导出，仅有旧版 Excel 时需从原件重新核对。
- 历史任务含交易信息，按项目资料管理。分户报告移动后请核实汇总表里的链接。

## Skill 早期记录

### 2026-11-25　重要性与异常处理

- 核对前明确日期容差和两档金额，将超过重要性水平的异常列入差异说明。[fe4e9a3](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/fe4e9a301f65de6b7f91fda9b8e038088c5b772a)
- 同日整组加总相等时可整组确认。改进手续费说明与总览的一致性，空目录不再返回成功。[90b39fa](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/90b39fa15597602baa6cce0a2bfda59b47bc5899)
- 将技能业务验收与桌面版代码分开运行，修正测试入口。[d68e020](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/d68e02078dd41062c0bea8c74c6c3ed75d9f5c5e)

### 2026-11-24　从助手复核到独立交付

- 把当前助手接入复核流程，修正仅因低分改选候选的问题。确认要求回查原文字段，并检查倒序余额。[e359e43](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e359e43414e1762378078be7edb1f073755fe426) [2e5dbe7](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/2e5dbe70b2e9298e61a6bf10f06f88ef715ccef3) [6930569](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/69305695d309f353d90d48e5a526267db99d33bf)
- 先核对再列异常。把收支记录是否齐全与余额能否核实分开判断，增加按组查看明细。[1693b6c](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1693b6c690dd356a08b87919e61d4605d362f68a) [9d4585f](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/9d4585fb60515c0f7c8fc5f33d4d0dd5bae8bef9) [b1c9bc6](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/b1c9bc62e5d7284961a6575b2057a5ede5335d28)
- 技能文件夹自带核对引擎。修复读表、自动选配、六表输出、月末余额、同日合笔和差异报告。[e5ae8d4](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e5ae8d468096a35f148f5caa982d748deb43f078) [a92f661](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/a92f66148956fa3807b1f06a0743ceb8be408cbc) [f0f42b1](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/f0f42b1e5ff1ba69b49a026d74f7757833fae4c9)
- 将使用说明集中到仓库首页，补充不同助手的安装和使用方法。[0e36725](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/0e36725eab792f569915f75f8520a3783c398068) [8579c2d](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/8579c2dc24a85eb7726c5bab1ba6ec4c1717a110) [92c14d7](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/92c14d775c77a0ee036de186f1a854fcca5bc8a9)

### 2026-11-23　首个 Skill 入口

增加由 Codex 引导核对的技能。核对前先核实交易字段，降低表头或列含义识别错误的影响。[e90cbd5](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e90cbd507ca6cc035b4e54c6c80463d14c9fb6ea) [e2dac39](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e2dac3946440dd7be6214efd5081ac341d7126b1)

## 桌面程序及共用引擎沿革

以下是历史实现。当前 Skill 的安装方式、报表和功能以[使用指南](readme.md)为准。

| 日期 | 主要变化和可追溯提交 |
|---|---|
| 2026-11-23 | 调整匹配顺序，细分证书费和社保，修正本方账号识别并复核当时的五表输出。[b99d4d9](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/b99d4d9b73e297f7ff3afff0318b2a8881d400dc) [bcaca77](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/bcaca77379574848b465ef31012576582bf850f0) [d1016f2](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/d1016f26aadb2243ed461e116b5ad058589e1089) |
| 2026-10-22 | 修复合计、累计行重复计入，改进待办分流、证据展示、填写区及 Excel 实际打开验证。[8069022](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/806902273f02d5ef5d343fc8f1749926fcfc69b2) [5bbc4d4](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/5bbc4d467afd14f10419b1b80980e09345f9ba06) [4141bf1](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/4141bf17c58bde6058a5b1604e7111058d31dc9d) [9159b99](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/9159b9949e9e92fc23c73fe93e949d3357fef4e8) [84c417e](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/84c417e4ec061cd8c4e9d8ce1abc57cf751bfa45) |
| 2026-10-21 | 分阶段调整工作簿排版与读写方式，改为直接读写工作簿 XML，移除当时的旧底稿筛选入口。[c3cc815](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/c3cc815cd8f54f1af17f9812aeb60b8e279d91d1) [52f3f0e](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/52f3f0e2ed8eaf67359e444f215dabd2fcc6fb0b) [4d04f0e](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/4d04f0eb00c914a2db49925844730b886c289c36) |
| 2026-10-12 | 优化单文件报告的分区和紧凑布局，保留当时的[完整旧版更新日志](https://github.com/quanfanpro-code/bank-reconciliation-tool/blob/9d64c9762acaa7ffba7a1bd8002cc26e582798d9/readme.md)。[9d64c97](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/9d64c9762acaa7ffba7a1bd8002cc26e582798d9) |
| 2026-09-24 | 新增非工作日银行收付提示，修复表头误判。[c25191c](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/c25191c965e65874f64894f5d9bf031e27456609) [5916ee2](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/5916ee26c1538659e5cb5f17e13cb1949560196f) |
| 2026-09-08 | 集中筛选，按列名识别金额和报告字段，改进录入、加载与列操作。[c4df422](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/c4df42242b74d57e3c2099a1a6d1af882874c929) [ba201e3](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/ba201e3ffd2f9f33c63fcd845d70046673cd6c97) |
| 2026-09-07 | 修复输入、业务边界和底稿保护问题。[44fa195](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/44fa19578e1591adf8747e4d7ae2331f4c2678b4) |
| 2026-09-05 至 06 | 推进单账户核对、余额断档分段、疑点分层、月度与人工复核。试行的三表改版当日撤回。另有桌面模型配置与独立程序打包。[ac09ef2](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/ac09ef2a5920270794c0ae38dc035e992cc68463) [82f84de](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/82f84deadd11a6755c21a2891e81cb49e5901a42) [1854a02](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1854a020cfcbc72b90f49a13f119871dab8c30ea) [acd0bed](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/acd0bedc0878793ea90c8d6482b79b19b51eb27e) [fc5ef9a](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/fc5ef9a5f6f3b9ab7ef24638fc119935e6b7f86b) [1a775ae](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1a775aeac9c7c8927c53682b41b9270b345918c9) [c2ac0c9](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/c2ac0c97d60932110762c50af69b92da6c38bd48) [6ecad73](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/6ecad739cbcd5a7134bf7515e8e2a0376e2c586b) [ff31b6d](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/ff31b6d0c9515f2c403d50bf44324106bf19fa87) |
| 2026-08-29 | 提高核对自动化程度并改善结果阅读。[ba1a757](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/ba1a757305e5e525283ba69b038cf632c1e295be) |
| 2026-08-10 | 简化桌面操作区和主题切换。[1d53a78](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1d53a783bf99ad4f4c2fbb53773741f2f07197c3) |
| 2026-08-09 | 约束冲突和歧义候选，新增连续摘要整组匹配，补强边界验证。[27f5ff5](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/27f5ff56ee2cfdc7f8d4005505d428b0e4b5a830) [87a20d4](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/87a20d4bcd29bdeb6717a8d5aa8e866a9836f657) [1c19681](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1c19681f3a875a0f9bba2b1ea7efae8759aa2a14) |
| 2026-08-08 | 固化银行表格结构识别，加入分级预检查和报告提示。[e9bc5a0](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e9bc5a07fb0daba6044038eba2bcf26e5f80ebc2) [1994cf8](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1994cf834ba7202149a00cd54a7fd92b409c951f) [bbc2729](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/bbc272965097993002fc9b46c843eb2f937c4fa2) [6e63e3f](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/6e63e3f50d0be01144bf7d088a6db49a59617048) |
| 2026-07-28 | 仓库首个记录为桌面工具 v3.0。[f6c52e3](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/f6c52e362c35c669df7f27460d3e94f6f3b9e941) |

## 版本维护规则

1. 从本次开始，Skill 使用发布日编号 YYYY.MM.DD。同一天的多次修改归入当日条目，分别列出变化。编号用于文档和技能说明，具体代码以提交为准。
2. 每次功能、核对口径、输出结构或兼容性变化，在本文件顶部增加或补充对应日期条目，同步首页摘要、使用示例和技能说明版本。仅修正文案可沿用当前版本。
3. 记录使用者能看到的变化、旧任务处理办法、剩余限制和验证依据。撤回的功能说明撤回日期。保留以往记录，不把历史功能写成当前承诺。
