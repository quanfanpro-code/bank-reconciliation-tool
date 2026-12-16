# 银行流水与银行存款序时账核对

**Skill 2026.12.16**　[下载压缩包](https://github.com/quanfanpro-code/bank-reconciliation-tool/archive/refs/heads/master.zip) · [更新日志](#更新日志) · [技能目录](.agents/skills/bank-reconciliation-agent/)

把银行流水和同一账户的银行存款序时账交给助手。每户生成一份 Excel，先看收支与余额，再按编号追到原文件、工作表和行号。可以只核一户，也能一次核对多户。

**已经装好？** 选中两份原表，直接这样说。

> 请用银行对账技能核对这两份表。先告诉我哪些月份有差额、哪些大额交易需要查，再给我完整报告。

日常用自动核对即可。遇到值得再查的交易，助手会先给出本轮结果，再主动询问是否继续。你不用记住“深入续算”这句话。

[准备资料](#第三步-准备资料) · [什么时候会问我](#什么时候会问我) · [读懂报告](#第四步-读懂报告) · [专项筛选](#专项筛选)

## 第一步　下载或升级

1. 点[下载压缩包](https://github.com/quanfanpro-code/bank-reconciliation-tool/archive/refs/heads/master.zip)。在 Windows 的「下载」文件夹里，右键点击下载好的文件，选「全部解压缩」。
2. 打开解压出来的 **bank-reconciliation-tool-master** 文件夹，依次打开 **.agents** 和 **skills**，找到 **bank-reconciliation-agent**。打开它就能看到 **SKILL.md**，这是助手要读的技能说明。安装时用整个 **bank-reconciliation-agent** 文件夹，里面的文件一起带上。

电脑上需要有 **Python 3.11 或更新版本**。这是助手在本机处理表格时用的。开始核对后，助手会检查并补齐所需的运行组件。

升级时，先保留旧技能及原来的任务目录，再用新版本更新原安装位置。避免同时加载两份同名技能。重新打开任务，让助手确认技能说明顶部的版本。客户工作簿和任务记录应单独存放在项目资料目录。

## 第二步　按你用的助手安装

选下面与你的助手对应的一节。先在电脑上选一个存放对账资料的文件夹，后面也用助手打开这个文件夹。

### WorkBuddy

1. 在 WorkBuddy 左侧打开「专家·技能·连接器」，切到「技能」，点「添加技能」，再点「上传技能」。
2. 把第一步解压得到的 **bank-reconciliation-agent** 文件夹拖进「导入技能」窗口。也可以把这个文件夹单独压缩成 .zip，再用窗口里的上传按钮选择它。在「已安装」里确认这项技能已启用。[WorkBuddy 安装说明](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Skills-Market)
3. 新建任务，在输入框下方选择存放对账资料的文件夹。点输入框旁的「+」，在「技能」里选 **bank-reconciliation-agent**，再发送第三步的核对要求。[WorkBuddy 任务设置说明](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Task-Bar)

### Codex

1. 在你选好的对账文件夹里建一个名为 **.agents** 的文件夹，在里面再建 **skills**，把整个 **bank-reconciliation-agent** 复制到 **skills** 里。
2. 在 Codex 打开对账文件夹，新建对话，告诉它「请用 bank-reconciliation-agent 核对银行流水和银行日记账」，再按第三步提供原表。找不到刚放进去的技能时，重启 Codex 后再打开该文件夹。[Codex 技能说明](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills)

也可以直接把解压出来的 **bank-reconciliation-tool-master** 当作对账文件夹。Codex 打开这个文件夹就能读到里面已有的技能。

### Claude Code

1. 在对账文件夹里建 **.claude**，在里面再建 **skills**，把整个 **bank-reconciliation-agent** 复制到 **skills** 里。[Claude Code 技能目录说明](https://code.claude.com/docs/en/skills#choose-where-skills-load)
2. 打开 Claude 桌面应用，切到「Code（代码）」页，选「Local（本机）」，点「Open folder（打开文件夹）」，选你的对账文件夹。新建对话，告诉 Claude 使用 **bank-reconciliation-agent**，再按第三步提供原表。[Claude 桌面应用操作说明](https://code.claude.com/docs/en/desktop-quickstart#start-your-first-session)

### Cursor

1. 在对账文件夹里建 **.cursor**，在里面再建 **skills**，把整个 **bank-reconciliation-agent** 复制到 **skills** 里。
2. 用 Cursor 打开对账文件夹，在本机的助手对话框输入一个斜杠（/），从弹出的列表里选 **bank-reconciliation-agent**。选好后，按第三步提供原表。刚复制进去时如果列表还没有更新，重开 Cursor 再找一次。[Cursor 技能说明](https://cursor.com/docs/skills)

### Visual Studio Code 里的 GitHub Copilot

1. 在对账文件夹里建 **.github**，在里面再建 **skills**，把整个 **bank-reconciliation-agent** 复制到 **skills** 里。
2. 用 Visual Studio Code 打开对账文件夹。打开 Copilot 聊天，新建一个在本机运行的 Copilot 对话。在输入框里输入一个斜杠（/），选 **bank-reconciliation-agent**，再按第三步提供原表。[GitHub Copilot 技能说明](https://code.visualstudio.com/docs/agent-customization/agent-skills)

用其他助手时，确认它能加载技能、读写本机文件并运行本机 Python。把完整的 **bank-reconciliation-agent** 文件夹放到该助手的技能目录，或用它的技能导入入口安装。开一个本机任务，告诉它使用 **bank-reconciliation-agent**。

## 第三步 准备资料

### 只核对一个账户

1. 准备**一份银行流水**。这是从银行导出的表，列着这个账户的每笔收款和付款。
2. 准备**一份公司银行日记账**。这是公司账上给同一个银行账户记的收付款明细。比如要核对工行尾号 1234 的账户，就给这一个账户的两份表。
3. 优先用同一段日期的两份表，放进助手打开的对账文件夹。保留原来的表头、查询日期、账号、余额和全部工作表。支持 **Excel 工作簿（.xlsx）** 和**逗号分隔的表格文件（.csv）**。
4. 在对话里把两份文件的名称说清楚。也可以用助手的附件入口直接选中两份表。

> 请用银行对账技能核对「工行1234流水.xlsx」和「工行1234日记账.xlsx」。这两份表都在当前文件夹，报告请放到同一个文件夹。

### 一次核对多个账户

1. 在对账文件夹里建两个文件夹。一个叫「银行流水」，放各账户从银行导出的表。另一个叫「银行日记账」，放公司账上各账户的明细。
2. 在对话里说明哪个文件夹是银行流水、哪个是日记账。助手会按账户找出对应的文件，为各账户分别生成报告。

> 请用银行对账技能批量核对当前文件夹里的「银行流水」和「银行日记账」。每个银行账户生成一份 Excel，统一放到「对账结果」。

## 三项项目口径

| 助手会确认什么 | 对核对有什么影响 |
|---|---|
| 日期容差 | 两边相隔多少天仍可尝试配对。可从 31 天考虑，以本项目确认为准。 |
| 明显微小错报临界值 | 影响金额不超过该值的事项按低风险留存。它不能大于下一项。 |
| 实际执行重要性水平 | 用于识别需要重点查看的差异和建议继续查找的交易。严格超过才算超出，刚好相等不算。 |

同一项目只问缺少的口径。金额门槛用来安排复核，不能用来把金额不同的两笔交易当作相符。有些单笔未超过门槛的事项，按月累计后仍可能需要查看。

## 助手怎样核对

1. **核清范围。** 查看本方账号、币种、查询期间和表头。识别续页、合计、累计及重复表头，说明未计入的原行。缺资料的期间不能直接当作零发生。
2. **寻找对应关系。** 先查逐笔，再查跨日、一笔对多笔、多笔对一笔和整组收支。比较日期、方向、凭证、对方和用途等信息。原表有明确冲突时，金额相等也要保留疑点。
3. **检查余额。** 收入和支出分别对照。银行多收 100 元又多付 100 元，余额可能相同，报告仍保留这两笔差额。跨日入账时，查看日末差额在哪一天出现、哪一天消失。
4. **保留证据。** 每条原行只归入一组。若账上有 10 万元，银行既有 6 万加 4 万，又有 7 万加 3 万，缺少区分证据时，两种配法涉及的原行都会提示需要核实。

## 什么时候会问我

平时先自动查一轮，再把剩余时间优先给较大的未完成交易。每户组合搜索默认上限为自动 5 分钟、快速 1 分钟、深入 30 分钟。读表、复核和写表另计。需要先看初步结果时可以说“先快速看一下”。

**本轮出表后，助手才会主动询问是否续算。** 只考虑尚未确认且还有进一步搜索空间的交易。单笔超过实际执行重要性水平，或同一账户、同一月份、同一币种、同一侧、同一收支方向累计超过该水平，才会触发提醒。整批只问一次。

例如，某户银行支出中还有 5 笔可以再查，合计 36 万元，其中 2 笔各自超过项目门槛，合计 29 万元。助手会说明受限原因，并提供以下选择。

| 你的选择 | 接下来发生什么 |
|---|---|
| 只深入查重大交易（推荐） | 把深入搜索集中在单笔超过门槛的交易上，重新检查可能争用同一笔记录的配法。 |
| 深入查全部剩余交易 | 放开深入轮的金额起点，给其余可查交易更多搜索机会。 |
| 直接交付当前报告 | 保留现有结果和受限原因，马上交付。 |

只有累计超过时，提供后两项。仅缺资料、只有多种配法但搜索已完成、已到固定搜索上限或已经深入查过时，不重复询问。没有建议时直接交付。受限金额只描述待查范围，银行和账上金额分开列，不能相加当作错报。

### 下次接着查

保留原件、原报告和本轮任务目录。中断后可以说“接着上次结果继续查”。助手核实原件、程序、业务口径及历史记录，复用符合条件的报告或已完成的组合计算，再检查交易是否被重复使用。原件或口径变化时可能需要重新计算。新结果另存，原报告保留。

也可以直接说“只把十万元及以上的合笔再查一遍”。这里的十万元是你指定的筛选起点，包含正好十万元。它只影响深入轮，不改变项目重要性水平。

## 第四步 读懂报告

在助手给出的位置打开该账户的 Excel 文件。窗口底部有六个工作表标签，可按下面的顺序看。

1. **核对总览**。先确认账号、两份原表的文件名和读入的笔数。这里会给出月度核对的总体结果。
2. **月度核对**。看哪一个月出现差额。收入、支出和月末余额各有银行金额、账上金额和差额。如果银行支出是 2,500 元，账上支出是 2,000 元，支出差额 500 元表示银行比账上多付 500 元。
3. **日度核对**。找到当月差额出现在哪一天，再看那天两边的收付、日末余额和「说明」列。
4. **差异说明**。看某项差额涉及什么事、银行和账上分别记了什么、差多少。该项有交易明细时，可点「查看全部…笔」。
5. **差异明细**。看这项差额涉及的每笔记录。要回到原表，就按「原表位置」里的文件、工作表和行号查找。
6. **交易明细**。需要看所有已读入的交易时，打开这张表。核对到一起的银行记录和账上记录用同一个编号列出，可以顺着该编号一起看。

批量核对还会给出汇总表，按户列出收支、缺失资料、重点差异和执行情况。点击报告链接即可查看各户报告。只有一侧提供资料时，缺失一侧的金额留空。两边都没交资料的账户需另用账户清单检查。

助手交付前会检查报告和明细跳转，并用原表复算收支和余额。能调用本机 Excel 时，也会打开报告重算。

### 交易明细怎么判断

| 核对状态 | 建议看什么 |
|---|---|
| 已核对、已冲销 | 抽查匹配依据和原行，确认业务用途和收付方向。 |
| 整组核对一致 | 组内收支分别相符，不能据此指定每一笔的唯一对应。 |
| 存在多种可能、对应待核实 | 看候选行号和摘要，结合回单、订单或凭证判断。 |
| 存在金额差异、未找到对应 | 分方向查金额、截止日和对方，排查遗漏、拆分、手续费或跨期。 |
| 搜索未完成 | 看时间、候选数或组合规模限制，暂不能推断漏记。 |
| 资料不完整、核对范围不一致 | 先核实账户、币种和期间，缺件时补齐原表。 |

批量汇总包括**账户核对总览、资料缺失情况、重点差异事项、核对执行情况**。先看有没有未出表的账户。分户链接指向原来的报告位置，移动文件后链接可能失效。

### 企业结账日与银行自然月

> 每月 25 日结账，12 月仍算本年。

助手会在交易明细另列所属会计期间。例如 11 月 26 日归入 12 月，12 月 26 日仍归本年 12 月。要转下年可直接说明。原始交易日期、日末余额和自然月核对不变。

## 专项筛选

> 用上次核对结果，按各户银行支出从大到小取够八成，排除手续费，带上相关账务记录。

默认先排除手续费，再按各户、各币种剩余支出的绝对金额从大到小取到首次达标。说“先取八成，再排除手续费”会改变选取顺序。按单笔金额、日期、对方、摘要或核对状态选取也可以。

例如原范围支出 100 万元，排除手续费后 99 万元。按 99 万元取八成，目标是 79.2 万元。若取到最后一整笔共 80 万元，清单显示入选金额 80 万元，占原范围 80%。在“筛选口径”核对原始范围、实际分母及入选额，在“完整匹配组”区分入选和关联行。关联行不重复计入覆盖金额。

专项清单可直接从保存的任务记录生成。只有旧 Excel、没有相应历史快照时，需要从原件重新核对。

## 许可

使用条款见[开源许可证](LICENSE)。

## 更新日志

[返回使用指南](#银行流水与银行存款序时账核对) · [查看主分支提交记录](https://github.com/quanfanpro-code/bank-reconciliation-tool/commits/master/)

这里按使用者能感知的变化整理。同一次升级的开发、修复和验证合并说明。Skill 从 2026 年 11 月 23 日开始单列，更早的桌面程序沿革放在后半部分。早期记录沿用实际提交日期。

### 2026.12.16　银行核对 Skill 重大升级

#### 助手会主动询问是否继续

- 常规核对先完成并保存报告。若仍有值得进一步搜索的原行，助手说明限制原因、可再查原行数和金额，整批只问一次。用户可选只查重大交易、查全部剩余交易或直接交付。
- 单笔金额严格超过项目实际执行重要性水平时，推荐先查重大交易。刚好相等不属于单笔超过。若只有同户、同月、同币种、同侧、同方向累计超过，则推荐查全部剩余交易，不显示无对象的重大交易选项。
- 银行和账上金额分别列示。搜索受限金额不能当作错报金额。已确认、已冲销、资料不完整、计算异常或已深入至固定上限的记录不会单独引发续算询问。已选择深入后仍受限的，说明原因并交付，不循环询问。
- 助手在对话中给出选择。直接运行脚本时，可从最后一行的“续算建议”和各户的“续算明细”获取判断，脚本不等待键盘输入。

#### 核对和报告

1. **合笔查找。** 默认先做基础搜索，再利用剩余时间优先查大额、复杂的组合。保留快速查看和深入两种选择。多查一轮仍须核实日期、收付方向、凭证、用途和原行占用情况。
2. **可追溯的依据。** 单户仍为六张工作表。两张明细表增加核对状态、匹配依据、币种和所属会计期间。总览标明受限行数、范围限制和日期容差。多种配法相互争用时，同时提示备选原行。整组收支相符不等于逐笔唯一对应。
3. **续算和变化说明。** 相同条件下可复用校验通过的完整报告或组合计算。中断后可从已保存进度继续。原件不变时比较新增确认和不再沿用的分组，原件变化时不按行号强行对照。
4. **批量汇总。** 每户保留原报告，另生成账户核对总览、资料缺失情况、重点差异事项、核对执行情况。缺失一侧的金额及不可比较的差额留空。内容不同的同户多份文件提示检查期间重叠。
5. **专项筛选。** 可从任务记录按账户、侧别、收支方向、日期、状态、金额、覆盖比例和文字筛选。可调整排除条件和金额筛选的先后次序。标出实际分母，入选行和同组关联行分开。
6. **结账期间。** 支持指定结账日和 12 月例外，原始日期、自然月报表与日末余额保持原口径。

基础实现见 [1e1b2a4](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1e1b2a495806451c67153b0686d755c5adeaeea8)。本次补充主动提醒和版本记录，验证方法见[验收记录](docs/reviews/2026-12-16-主动续算与版本记录-review.md)。

#### 老用户升级

- 更新整个技能文件夹，保留原始账表、旧任务目录和已交付报告。新版继续只需日期容差、明显微小错报临界值及实际执行重要性水平三个项目参数。
- 新版本会核实程序和原件。程序或原件变化时可能重新计算。已有完整快照可供专项导出，仅有旧版 Excel 时需从原件重新核对。
- 历史任务含交易信息，按项目资料管理。分户报告移动后请核实汇总表里的链接。

### Skill 早期记录

#### 2026-11-25　重要性与异常处理

- 核对前明确日期容差和两档金额，将超过重要性水平的异常列入差异说明。[fe4e9a3](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/fe4e9a301f65de6b7f91fda9b8e038088c5b772a)
- 同日整组加总相等时可整组确认。改进手续费说明与总览的一致性，空目录不再返回成功。[90b39fa](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/90b39fa15597602baa6cce0a2bfda59b47bc5899)
- 将技能业务验收与桌面版代码分开运行，修正测试入口。[d68e020](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/d68e02078dd41062c0bea8c74c6c3ed75d9f5c5e)

#### 2026-11-24　从助手复核到独立交付

- 把当前助手接入复核流程，修正仅因低分改选候选的问题。确认要求回查原文字段，并检查倒序余额。[e359e43](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e359e43414e1762378078be7edb1f073755fe426) [2e5dbe7](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/2e5dbe70b2e9298e61a6bf10f06f88ef715ccef3) [6930569](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/69305695d309f353d90d48e5a526267db99d33bf)
- 先核对再列异常。把收支记录是否齐全与余额能否核实分开判断，增加按组查看明细。[1693b6c](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/1693b6c690dd356a08b87919e61d4605d362f68a) [9d4585f](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/9d4585fb60515c0f7c8fc5f33d4d0dd5bae8bef9) [b1c9bc6](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/b1c9bc62e5d7284961a6575b2057a5ede5335d28)
- 技能文件夹自带核对引擎。修复读表、自动选配、六表输出、月末余额、同日合笔和差异报告。[e5ae8d4](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e5ae8d468096a35f148f5caa982d748deb43f078) [a92f661](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/a92f66148956fa3807b1f06a0743ceb8be408cbc) [f0f42b1](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/f0f42b1e5ff1ba69b49a026d74f7757833fae4c9)
- 将使用说明集中到仓库首页，补充不同助手的安装和使用方法。[0e36725](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/0e36725eab792f569915f75f8520a3783c398068) [8579c2d](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/8579c2dc24a85eb7726c5bab1ba6ec4c1717a110) [92c14d7](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/92c14d775c77a0ee036de186f1a854fcca5bc8a9)

#### 2026-11-23　首个 Skill 入口

增加由 Codex 引导核对的技能。核对前先核实交易字段，降低表头或列含义识别错误的影响。[e90cbd5](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e90cbd507ca6cc035b4e54c6c80463d14c9fb6ea) [e2dac39](https://github.com/quanfanpro-code/bank-reconciliation-tool/commit/e2dac3946440dd7be6214efd5081ac341d7126b1)

### 桌面程序及共用引擎沿革

以下是历史实现。当前 Skill 的安装方式、报表和功能以[使用指南](#银行流水与银行存款序时账核对)为准。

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

### 版本维护规则

1. 从本次开始，Skill 使用发布日编号 YYYY.MM.DD。同一天的多次修改归入当日条目，分别列出变化。编号用于文档和技能说明，具体代码以提交为准。
2. 每次功能、核对口径、输出结构或兼容性变化，在本章开头新增或补充对应日期的条目，同步更新文首版本号、使用示例和技能说明。仅修正文案可沿用当前版本。
3. 记录使用者能看到的变化、旧任务处理办法、剩余限制和验证依据。撤回的功能说明撤回日期。保留以往记录，不把历史功能写成当前承诺。
