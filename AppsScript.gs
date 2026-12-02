/**
 * 资产驾驶舱 · Google Apps Script 后端  V9.12  (2026-12-01)
 *
 * 部署：Extensions → Apps Script → 全选删除旧代码 → 粘贴本文件 → 保存
 *      → Deploy → Manage deployments → 铅笔 → Version 选 "New version" → Deploy
 * 部署设置：Execute as = Me，Who has access = Anyone
 * 时区：America/Phoenix（Arizona 不用夏令时）
 *
 * ── 改动记录（每次改代码请在最上方补一条，旧条目保留）──────────────
 *
 * 版本号规则：主版本 = 改到第几个模块，小版本 = 该模块下的第几轮改动。
 * 房贷是第 6 个模块，故本轮为 V6.x；下次大改别的模块升到 V7.0。
 * 前后端共用同一个号（index.html 里的 APP_VER），方便核对是否同步上线。
 * V6.2 以前的 v2~v12 是旧的流水号，保留原样不再重编。
 *
 * V9.12 2026-12-01  现金页 Auto & Gas 固定支出里列出车贷月供（纯前端，后端未变）
 *
 * V9.11 2026-12-01  StockHistory 升级：上一行 D 是公式时不把 B 指回去
 *   · 真实的表：手填的是 B（月初），D（月末）= 下一行的 B。V9.9 把 B 换成 =上一行 D，
 *     与 D = 下一行 B 互相引用，形成循环。V9.10 只检查本行有没有公式，挡不住这种：
 *     9 月那行全是数值，但 8 月的 D 引用了 9 月的 B
 *   · 现在：上一行的 D 是公式就不改 B；新月份追加时上月 D 是公式就写数值
 *
 * V9.10 2026-12-01  修 V9.9 升级把 StockHistory 弄成 #REF!
 *   · 原因：升级时不看格子是不是公式，把 E 换成 D − B − C；而历史行的 D 本身是公式
 *     （D = B + C + E），两者循环引用，2022～2026-08 整片 #REF!。数据本身没删
 *   · 现在用 getFormulas 判断：B～F 任何一格带公式的行整行不动，只升级纯数值的行
 *   · 表头改为最后写，升级中途出错下次会重试
 *
 * V9.9 2026-12-01  StockHistory：手改的数保留，E/F 跟着变
 *   · E、F 改为 Sheet 公式（E = D − B − C，F = E ÷ (B + C)）；B 改为公式 = 上月的 D
 *   · 新增隐藏列 G/H，记代码上次自动写进 C/D 的值；格子与它不同即视为手改，不再覆盖；
 *     清空格子恢复自动
 *   · 旧表第一次打开时自动升级（E/F 换公式；B 与上月 D 相等的换公式，不等的保留原值）
 *
 * V9.8 2026-11-22  支出页可切换到前几个月改小/删除（退款用）（纯前端，后端未变）
 *
 * V9.7 2026-11-21  转账后重拉的时机与 Marcus 金额取整（纯前端，后端未变）
 *
 * V9.6 2026-11-21  StockHistory 漏记 Marcus → 股票账户的入金
 *   · 前端：两头都不是 Chase 的转账补记一对流水（Redeem · 来源 / Transfer · 去向，
 *     对流动现金净 0），定期转账已执行的期数按 key 回补
 *   · syncStockHist：除当月外，上个月也按流水补算净入金（C）和收益（E/F），
 *     不动月初/月末值；记账起始日之前的月份不动
 *
 * V9.5 2026-11-03  RSU 成本改填欧元，按归属日汇率自动换算成美元
 *   · RSU 表新增三列：F Vest Price EUR、G EURUSD、H FX For；D 列改名 Vest Price (USD)。
 *     旧表第一次打开时自动补表头
 *   · 填了欧元、已归属的批次：按归属日的欧洲央行汇率（frankfurter）算出美元成本写进 D 列，
 *     汇率写 G 列只取一次；改了归属日会重取。F 列留空的旧记录仍按 D 列美元算
 *   · 首次用到 UrlFetchApp，重新部署时要授权「连接外部服务」
 *
 * V9.4 2026-11-03  RSU：归属表删光时 ASMIY 归零；转账新增「RSU 卖出所得」
 *   · 修：在小程序里把归属表删光后，ASMIY 停在删之前的股数，总额不变。
 *     现在 saveRsu 保存空表时把 ASMIY 写成 0 股。读路径遇到空表仍然不动
 *     Stock（表刚建、还没填时，ASMIY 的股数是手填的）
 *   · 前端转账新增来源「RSU（卖出所得）」：只加到账账户，不扣任何账户，
 *     到 Chase 记 Redeem · RSU（加现金，不算收入）。后端无需改动
 *
 * V9.3 2026-11-01  房贷每期只记一笔：月供 + 额外还本，全额算支出（纯前端，后端未变）
 *
 * V9.2 2026-11-01  房产页改成点哪行改哪行；固定支出认得 house loan（纯前端，后端未变）
 *
 * V9.1 2026-11-01  固定支出里的房贷改为始终跟随房产设置（纯前端，后端未变）
 *
 * V9.0 2026-10-17  新模块：车贷
 *   · 新增 Car 表（脚本自建，读路径里就建）：A:Field B:Value，
 *     字段 price / down / loan / apr / months / payment / firstPay，
 *     外加一行 balanceNow(自动算)，只给人看
 *   · 新增 action saveCar，readAll 返回 car（含 balanceNow）
 *   · carBalanceNow 与前端 carSchedule 同一套等额本息算法
 *   · 每期月供由前端用 autoLedger 记进 Auto & Gas，key = car:年-月，
 *     后端无需改动记账逻辑
 *   · 每次打开多 2 次表读取（getSheetByName + 整表读一遍），余额变了才多 1 次写
 *
 * V8.1 2026-10-17  房产页加「还款记录」
 *   · readAll 新增 mtgOld：ledger 明细窗口（当月+上月+近 70 天）之外的房贷流水
 *     （key 以 mtg: 开头的利息/还本行，以及所有 Transfer · 房贷）。
 *     与 ledger 互不重叠，前端两者合并即得完整还款历史。
 *     不多读任何表：Ledger 本来就整表读一遍
 *   · 前端兼容：后端没重新部署时 mtgOld 缺省，记录只显示近 70 天的
 *
 * V8.0 2026-10-17  房产模块重做：每期还款由房产模块驱动
 *   · Property 表新增三行：payDay（每月扣款日）、autoPay（1=每期自动记账）、
 *     autoFrom（从哪天起自动记）。表里没有这几行时 saveProperty 会自动追加
 *   · propBalanceNow 改为按扣款日逐期推进：只算锚点日期之后的扣款日。
 *     原来按自然月数计步，扣款日在月中时会提前半个月把这一期算进去。
 *     前端 mtgSchedule 是同一套算法
 *
 * V7.5 2026-09-10  转账支持「股票账户 → Chase」
 *   · brokerInflow 改为净额：Transfer · 券商 记正，Redeem · 券商 记负。
 *     否则从券商转出的钱不会从累计投入里扣掉，曲线收益被低估
 *
 * V7.4 2026-09-08  股票分类调整等（纯前端，后端未变）
 *
 * V7.3 2026-09-05  修 RSU 表建不出来；归属表改成在小程序里编辑
 *   · runRsu 原先发现表不存在就直接 return null，从不建表 —— 而打开
 *     小程序是纯读，表永远不出现。改为调 rsuSheet(ss) 建表；空表返回
 *     全 0 而不是 null，界面才好显示空的编辑器
 *     （Property / Config 踩过同一个坑，这是第三次）
 *   · 新增 action saveRsu：整表覆盖式保存，小程序改完一次写回。
 *     没填归属日期的行直接丢弃
 *
 * V7.2 2026-09-05  RSU 单独成表，并自动同步到 Stock
 *   · 新增 RSU 表（脚本自建）：A:Grant B:Vest Date C:Shares D:Vest Price E:Note
 *     一行一个归属批次，Vest Date 到了就算已归属
 *   · 这张表是 RSU 的唯一数据源。Stock 表里 ASMIY 的股数与成本由 runRsu
 *     自动写回（股数=已归属合计，成本=加权平均归属价），只动 C/D 两列，
 *     E 列的 GOOGLEFINANCE 绝不碰。每次 vest 只需在 RSU 表填一行
 *   · runRsu 在读 Stock 之前执行，使总额与界面一次就对上
 *   · stockAccountValue 刻意剔除 RSU：曲线对照的是「自己投进去多少」，
 *     RSU 一分钱没掏，算进去会凭空多出一截「收益」；且历史几年的数据
 *     来自 Webull 账户本就不含 RSU，混进来两头对不上
 *   · readAll 新增 rsu：已归属股数/成本基准/均价/未归属股数/下次归属
 *
 * V7.1 2026-09-05  曲线布局与区间切换（纯前端，后端未变）
 *   · 总额那一栏放回最上面，曲线移到它下面
 *   · 曲线下方加 YTD / 1Y / 3Y / All 四个区间
 *   · 横轴刻度从 2 个（首尾）增加到 4 个
 *
 * V7.0 2026-09-05  股票趋势曲线（第 7 个模块）
 *   · 新增 StockHistory 表（脚本自建，或把你已建好的那张改名过来）：
 *       A:年月 B:月初account value C:本月净入金 D:月末account value
 *       E:本月投资收益 F:月收益率
 *     A 列允许「2022」这种非年月的汇总行，用来压缩记账起始日之前的历史
 *   · 记账起始日之后不必手填：本月净入金取 Ledger 里当月「Transfer · 券商」
 *     的合计，月末 value 取当前股票账户总值（含券商现金）
 *   · 每次读取只维护「当月」那一行，历史行一律不碰；内容没变就不写
 *   · readAll 新增 stockHistory：每月的 月末市值 与 累计投入
 *
 * V6.3 2026-09-02  房产不再留写死的种子
 *   · 前端 PROPERTY 的初始值全部清零（同 cd / bond / cash）。房产已由
 *     Sheet 驱动，本地再留一份写死的数字，只会在断网或 Sheet 尚未填写时
 *     显示一个「看起来完全合理」的假余额 —— 这种假数最难被发现
 *   · amortizeNow 在锚点为空时直接返回，不再产生非数字
 *   · 还款进度条在原贷金额为 0 时不再除零
 *   （纯前端改动，后端未变，版本号跟随前端保持一致）
 *
 * V6.2 2026-09-02  房贷当前余额写进 Sheet；修锚点日期的时区
 *   · Property 表新增一行 balanceNow(自动算)：从锚点按整月摊销推算出的
 *     当前余额。loan 那一格是锚点、不会自己变，只盯着它容易误以为没更新
 *   · 内容没变就不重写，正常每月只产生一次写入
 *   · 前端 saveExtra 原本用 new Date().toISOString() 取锚点日期 —— 那是
 *     UTC，亚利桑那下午 5 点后会写成明天。改用 fmtD(todayD())
 *
 * v12 2026-09-02  修 Property / Config 建不出来
 *   · readAllInner 里补上 configSheet / propertySheet 调用。原先这两张表
 *     只在写入时才建，而打开小程序是纯读 —— 表永远不出现，用户在 Sheet
 *     里看不到任何东西，也就无从填写
 *   · propertySheet 建表时字段一律留空，不再填 0。readProperty 只跳过
 *     空值，0 是「有效值」—— 填 0 会让下一次同步把小程序里真实的房产
 *     数字全部覆盖成零
 *
 * v11 2026-09-01  房产搬进 Sheet（Property 表）
 *   · 新增 Property 表（脚本自建）：A:Field B:Value，一行一个字段
 *     value / loan / origLoan / rate / termYears / payment / extra / updated
 *     做成可读的键值表而不是 JSON blob —— 你能直接在表里看和改，
 *     以后把房贷月供接进固定支出也好取数
 *   · 新增 action saveProperty，readAll 返回 property
 *   · 与流动现金同构：存的是锚点（updated 那天的余额），当前余额按整月
 *     摊销推算。所以改 extra 会立刻影响未来每一期，不用回头重算历史
 *   · 前端把 property_v1 从 Config 备份列表里摘出去，避免两个真相源
 *
 * v10 2026-09-01  设置搬进 Sheet（Config 表）
 *   · 新增 Config 表（脚本自建）：A:key  B:value(JSON)
 *   · 新增 action saveConfig：一次写一个键
 *   · readAll 返回 config 字段
 *   · 背景：固定支出 / Payroll / 定期转账 / HSA 供款 / 401k / 房贷
 *     原本只存手机的 localStorage。iOS 重新 add to home screen 会开一个
 *     全新的存储容器，清网站数据、换设备同理 —— 设置全丢且没有备份。
 *     现在以 Sheet 为准：保存时同时写本地（立即生效）和 Sheet（持久），
 *     同步时从 Sheet 取回；Sheet 上还没有的会自动上传做一次迁移
 *
 * v9  2026-08-30  HSA 自动补仓频率
 *   · HSA 表新增 F:Sweep 列（Cash 行），可选 biweekly / monthly / quarterly，
 *     留空默认 biweekly（与之前「每个收入日都补」的行为一致）。
 *     Balance / Updated 顺延到 G / H
 *   · 原先每个收入日都做一次「结息 + 扫超额」，现在按 Sweep 的频率来：
 *     从锚点当天起算，每满一个周期才在下一个收入日做一次再分配
 *   · 频率越低留在 Cash 的越多、扫进投资的越少，投资复利的节奏也跟着变
 *   · updateHsa 支持改 sweep
 *
 * v8  2026-08-30  修 HSA 表的迁移
 *   · hsaSheet 的表头检查原先只判断 B1 是否为空。若 HSA 表是更早手工建的
 *     （表头 Account / Amount），B1 非空会被误判成「表头没问题」，
 *     引擎于是按 B=起算日、C=起算金额去读一张语义完全不同的表。
 *     改为比对 B1 是否等于「Anchor Date」，不等就一次性改写表头
 *   · Rate / Floor 留空会算出「投资不增值」和「Cash 被全额扫走」两个
 *     危险结果，现在补上默认值（10 / 2000）并写回表里，让你看得见改得动。
 *     已经填了值的不覆盖
 *
 * v7  2026-08-29  HSA 第三步：余额搬进 Sheet，后端计算
 *   · 新增 HSA 表（脚本会自建）：固定两行 Cash / Investment
 *       A:Name B:Anchor Date C:Anchor Amount D:Rate E:Floor
 *       F:Balance(自动算) G:Updated        —— F、G 是算出来的，勿手改
 *   · 新增 runHsa：与流动现金同构的锚点模型，每次从锚点【全量重放】
 *     全部 HSA 流水，不做增量推进 —— 补记一笔前几天的开销也能自愈
 *       Cash        随 HSA 收入加、随 HSA 支出减
 *       收入入账那天 = 再分配日：
 *         ① 先按 Rate（年化，默认 10%）把 Investment 结算到这一天
 *         ② Cash 超过 Floor（默认 2000）的部分转入 Investment 成为新本金
 *         ③ Cash 没到 Floor 就不转（花得多的月份自动跳过）
 *     账户间的搬动不写 Ledger —— 那是 HSA 内部的事，写进去会污染
 *     「本月存入 / 本月开销」两个合计。余额回写 F 列做备份
 *   · 新增 action updateHsa：对账用，把某一行的起算余额定在今天，
 *     也可改 Rate / Floor
 *   · readAllInner 的 hsa 字段改为返回算好的余额（原先是 readTab 的原始行，
 *     前端从未使用）；dailyJob 也跑一次
 *
 * v6  2026-08-29  HSA 第二步：Shortcut 分类归一
 *   · 新增 normCat：Shortcut 的分类菜单里只有一项「HSA」（那边没有收入），
 *     写进 Sheet 时补全为「HSA · 医疗」，catKind 才认得出、明细里也读得懂。
 *     addLedger / autoLedger / updateLedger 三处入口都过这一层
 *
 * v5  2026-08-29  HSA 第一步：独立成账
 *   · catKind 新增第 5 种资金性质 hsa（前缀 "HSA ·"），catSign 返回 0 ——
 *     HSA 的钱走独立账户，不从 Chase 出，记进 Ledger 但不影响流动现金
 *   · 新增 hsaKind：带 Income 的是供款/雇主补助，其余是医疗开销
 *   · monthly 增加 hsaIn / hsaOut，与 income / expense 完全分开；
 *     Ledger_monthly 相应新增「HSA 收入」「HSA 支出」两列
 *   · 效果：没刷 HSA 卡的 Health & Beauty 仍留在支出板块，
 *     刷了卡的 HSA · Health & Beauty 只进 HSA 板块，两者互不干扰
 *
 * v4  2026-08-29  清理与正确性
 *   · 修：monthly / expense / monthEnd 的日期解析改用 s2d（本地午夜），
 *         与 sumLedgerSigned 一致。原来用 new Date(字符串) 按 UTC 解析，
 *         文本格式的日期会在月份边界差一天。非 ISO 文本仍有兜底
 *   · 优化：runSavings / runBonds 改用 needId 标记，省掉每行 1 次
 *          「ID 是否为空」的读取（每次打开约 5 次读）
 *   · 删：readAnchor —— v3 重构留下的兼容包装，无人调用
 *   · 删：readAllInner 里 now / ym / prev / prevYm 的重复赋值
 *
 * v3  2026-08-27  性能（前端需同时上线，见下方 70 天窗口）
 *   · Anchor 整表只读一次：新增 readAnchorRows / anchorLatest /
 *     anchorBookStart，原先一次请求要读 4 遍
 *   · Ledger 全表只读一次：新增 sumSignedRows，computeCash 支持传入
 *     已读数据；原先 readAllInner 和 computeCash 各扫一遍全表
 *   · runSavings / runBonds 返回内存中已回写的 rows，不再整表重读
 *   · writeSavRow / writeBondRow 改为整行 setValues：5 次 / 4 次往返 → 各 1 次。
 *     不由本函数计算的列从 raw 原样带回（注意：调用前不可单独 setValue）
 *   · updateSaving 配合改为写 r.raw，4 次往返 → 1 次
 *   · ledger 明细窗口加宽到 70 天，盖过前端 60 天的补记判断窗口，
 *     消除每次打开重发已写过 key 的空请求（实测平均 4.5 次/打开 → 0）
 *   · 实测：平常日打开 表读取 22→16 写入 6→3；结息日 19→13 写入 21→6
 *
 * v2  2026-08-23  记账双向读写
 *   · Ledger 支持 改 / 删 / 按指定日期补记（小程序双向读写）
 *   · Ledger 增加 D:note（备注）、E:key（防重复键）两列
 *   · 固定支出自动记账用 key 去重，多设备打开也不会重复写
 *   · 写操作同时支持 GET（能拿到回执）和 POST（Shortcut 继续用 POST）
 *   · doGet 顺带返回 Savings / Bond / HSA / Retire 表（若存在），为后续接入预留
 */

var TZ = "America/Phoenix";

// 支出分类（与小程序、Shortcut 保持一致）；不在此列的归入「未匹配」
var CATS = ['Bill & utilities','Auto & Gas','Pet','Grocery & Household','Dining',
            'Shopping','Health & Beauty','Travel & Entertainment','Home',
            'Gifts & Families','Other or unexpected'];

// ==================== 入口 ====================

// Shortcut 用 POST；小程序也可用 POST（拿不到回执）
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    return jsonOut(handleAction(data));
  } catch (err) {
    return jsonOut({ status: "error", message: err.toString() });
  }
}

// 无 action 参数 = 读取全部；有 action = 执行写操作并返回回执
function doGet(e) {
  try {
    var p = (e && e.parameter) ? e.parameter : {};
    if (p.action) return jsonOut(handleAction(p));
    return jsonOut(readAll());
  } catch (err) {
    return jsonOut({ status: "error", message: err.toString() });
  }
}

// ==================== 写操作总分发 ====================
// 加脚本锁：Apps Script 的 Web App 允许并发执行，没有锁的话
// 「先查 key 有没有、再写」这种读-判-写会被两个请求同时穿过，产生重复行。
function handleAction(data) {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(25000); }
  catch (e) { return { status: "error", message: "服务器忙，请稍后重试" }; }
  try { return handleActionInner(data); }
  finally { try { lock.releaseLock(); } catch (e) {} }
}

function handleActionInner(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var action = data.action || "ledger";

  switch (action) {
    // ---------- 记账 ----------
    case "ledger":      return addLedger(ss, data, true);   // Shortcut：日期用今天
    case "addLedger":   return addLedger(ss, data, false);  // 小程序补记：可指定日期
    case "autoLedger":  return autoLedger(ss, data);        // 固定支出：带 key 去重
    case "updateLedger":return updateLedger(ss, data);
    case "deleteLedger":return deleteLedger(ss, data);

    // ---------- 股票 ----------
    case "reconcile":   return reconcile(ss, data);
    case "recalc":      return { status: "success", type: "recalc", data: readAllInner(true) };
    case "adjustCash":  return adjustCash(ss, data);

    case "addBond":      return addBond(ss, data);
    case "updateBond":   return updateBond(ss, data);
    case "deleteBond":   return deleteBond(ss, data);

    case "addSaving":    return addSaving(ss, data);
    case "updateSaving": return updateSaving(ss, data);
    case "adjustSaving": return adjustSaving(ss, data);
    case "deleteSaving": return deleteSaving(ss, data);
    case "dismissNotice":return dismissNotice(ss, data);
    case "updateHsa":    return updateHsa(ss, data);
    case "saveConfig":   return saveConfig(ss, data);
    case "saveProperty": return saveProperty(ss, data);
    case "saveCar":      return saveCar(ss, data);
    case "saveRsu":      return saveRsu(ss, data);

    case "updateStock": return updateStock(ss, data);
    case "addStock":    return addStock(ss, data);
    case "deleteStock": return deleteStock(ss, data);
    case "updateCash":  return updateCash(ss, data);
  }
  return { status: "error", message: "unknown action: " + action };
}

// ==================== Ledger ====================
// 列：A:Date  B:category  C:amount  D:note  E:key
function ledgerSheet(ss) {
  var lg = ss.getSheetByName("Ledger");
  if (!lg) throw new Error("找不到 Ledger 表");
  // 首次运行时补上 D/E 两列表头（一次读、必要时一次写）
  var head = lg.getRange(1, 4, 1, 2).getValues()[0];
  if (head[0] === "" || head[1] === "") {
    lg.getRange(1, 4, 1, 2).setValues([[head[0] || "note", head[1] || "key"]]);
  }
  return lg;
}

// Shortcut 的分类菜单里只有一项「HSA」（它那边没有收入）。写进 Sheet 时补全前缀，
// 使其符合「HSA · xxx」约定 —— catKind 才认得出，明细里也读得懂。
function normCat(cat) {
  var c = (cat || "").toString().trim();
  if (c === "HSA") return "HSA · 医疗";
  return c;
}

function addLedger(ss, data, useToday) {
  var lg = ledgerSheet(ss);
  var date = useToday
    ? Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd")
    : (data.date || Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd"));
  var category = normCat(data.category || "UNCATEGORIZED");
  var amount = parseFloat(data.amount) || 0;
  var note = (data.note || "").toString();
  lg.appendRow([date, category, amount, note, ""]);
  return { status: "success", type: "addLedger", row: lg.getLastRow(),
           date: date, category: category, amount: amount };
}

// 固定支出：同一个 key 只写一次（key 形如 "fix:网费:2026-08"）
function autoLedger(ss, data) {
  var key = (data.key || "").toString().trim();
  if (!key) return { status: "error", message: "autoLedger 缺少 key" };
  var lg = ledgerSheet(ss);
  var last = lg.getLastRow();
  if (last > 1) {
    var keys = lg.getRange(2, 5, last - 1, 1).getValues();   // 只读 E 列，不拉整表
    for (var i = 0; i < keys.length; i++) {
      if ((keys[i][0] || "").toString().trim() === key) {
        return { status: "skipped", type: "autoLedger", key: key, row: i + 2 };
      }
    }
  }
  SpreadsheetApp.flush();                     // 确保读到的是最新状态
  var date = data.date || Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  lg.appendRow([date, normCat(data.category || "Bill & utilities"),
                parseFloat(data.amount) || 0, (data.note || "").toString(), key]);
  SpreadsheetApp.flush();
  return { status: "success", type: "autoLedger", key: key, row: lg.getLastRow() };
}

function updateLedger(ss, data) {
  var lg = ledgerSheet(ss);
  var row = parseInt(data.row, 10);
  if (!(row > 1)) return { status: "error", message: "非法行号: " + data.row };

  // 安全校验：行号可能因为并发删除而错位，比对旧值确认改的是同一笔
  if (data.expectAmount != null) {
    var cur = parseFloat(lg.getRange(row, 3).getValue()) || 0;
    if (Math.abs(cur - parseFloat(data.expectAmount)) > 0.005) {
      return { status: "error", message: "数据已变化，请刷新后重试（行 " + row + "）" };
    }
  }
  // 一次性写 A:D 四列，比逐格 setValue 少三次往返
  var old = lg.getRange(row, 1, 1, 4).getValues()[0];
  var next = [
    data.date != null && data.date !== "" ? data.date : old[0],
    data.category ? normCat(data.category) : old[1],
    data.amount != null ? (parseFloat(data.amount) || 0) : old[2],
    data.note != null ? data.note.toString() : old[3]
  ];
  lg.getRange(row, 1, 1, 4).setValues([next]);
  return { status: "success", type: "updateLedger", row: row };
}

function deleteLedger(ss, data) {
  var lg = ledgerSheet(ss);
  var row = parseInt(data.row, 10);
  if (!(row > 1)) return { status: "error", message: "非法行号: " + data.row };
  if (data.expectAmount != null) {
    var cur = parseFloat(lg.getRange(row, 3).getValue()) || 0;
    if (Math.abs(cur - parseFloat(data.expectAmount)) > 0.005) {
      return { status: "error", message: "数据已变化，请刷新后重试（行 " + row + "）" };
    }
  }
  lg.deleteRow(row);
  return { status: "success", type: "deleteLedger", row: row };
}

// ==================== 流动现金（Chase）====================
// 模型：流动现金 = 最近一个锚点金额 + 锚点当天及之后的所有 Ledger 净额
// 锚点金额存的是「那天 00:00 的余额」，所以对账当天再补记的账也能正确计入。
// 分类前缀决定性质：Income · 加，Transfer · 减（不算支出），其余减（算支出）。
function catKind(cat) {
  var c = (cat || "").toString().trim();
  // HSA 必须最先判断：「HSA · Income · 供款」也要归到 hsa，不能被 Income 分支截走
  if (c.indexOf("HSA") === 0) return "hsa";           // HSA 账户内部流水：不碰流动现金
  if (c.indexOf("Income") === 0) return "income";     // 真收入：工资、利息、分红
  if (c.indexOf("Redeem") === 0) return "redeem";     // 本金回流：加现金，但不是收入
  if (c.indexOf("Transfer") === 0) return "transfer"; // 投出去：减现金
  return "expense";
}
// HSA 的钱走的是独立账户，不从 Chase 出，所以对流动现金的贡献是 0
function catSign(cat) {
  var k = catKind(cat);
  if (k === "hsa") return 0;
  return (k === "income" || k === "redeem") ? 1 : -1;
}
// HSA 流水内部再分收支：带 Income 的是供款/雇主补助，其余是医疗开销
function hsaKind(cat) {
  return (cat || "").toString().indexOf("Income") >= 0 ? "in" : "out";
}

function anchorSheet(ss) {
  var sh = ss.getSheetByName("Anchor");
  if (!sh) { sh = ss.insertSheet("Anchor"); sh.getRange(1, 1, 1, 3).setValues([["date", "amount", "note"]]); }
  return sh;
}
// Anchor 表整表读一次。一次请求里 readAnchor / bookStart 会各要一遍，
// 分开读就是三四次往返，所以统一从这里出，调用方之间传数组复用。
function readAnchorRows(ss) {
  var sh = ss.getSheetByName("Anchor");
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    if (!v[i][0] || v[i][1] === "" || v[i][1] == null) continue;
    var d = s2d(v[i][0]);
    var amt = parseFloat(v[i][1]);
    if (!d || !isFinite(amt)) continue;
    out.push({ date: d, amount: amt, note: (v[i][2] || "").toString() });
  }
  return out;
}
// 取日期最晚的一条锚点
function anchorLatest(rows) {
  var best = null;
  for (var i = 0; i < rows.length; i++) {
    if (!best || rows[i].date >= best.date) best = rows[i];
  }
  return best;
}
// 记账起始日 = 最早一条锚点所在月的 1 号
function anchorBookStart(rows) {
  var first = null;
  for (var i = 0; i < rows.length; i++) {
    if (!first || rows[i].date < first) first = rows[i].date;
  }
  return first ? new Date(first.getFullYear(), first.getMonth(), 1) : null;
}
function addAnchorRow(ss, dateStr, amount, note) {
  anchorSheet(ss).appendRow([dateStr, Math.round(amount * 100) / 100, note || ""]);
}

// 对账：输入真实余额 → 算差额 →（可选）补一笔流水 → 落一个新锚点
function reconcile(ss, data) {
  var real = parseFloat(data.balance);
  if (!isFinite(real)) return { status: "error", message: "请输入有效余额" };
  var today = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  var before = computeCash(ss);
  var diff = Math.round((real - before.balance) * 100) / 100;
  var mode = (data.mode || "adjust").toString();

  if (mode !== "adjust" && Math.abs(diff) > 0.005) {
    var lg = ledgerSheet(ss);
    var cat = (data.category || (diff < 0 ? "Other or unexpected" : "Income · 调整")).toString().trim();
    lg.appendRow([today, cat, Math.abs(diff), "对账差额", ""]);
    SpreadsheetApp.flush();
  }
  // 锚点存「当天 00:00 的余额」= 真实余额 − 当天已记的净额
  var todaySum = sumLedgerSigned(ss, today, today);
  addAnchorRow(ss, today, real - todaySum, data.note || ("对账 · 差 " + (diff >= 0 ? "+" : "") + diff));
  SpreadsheetApp.flush();
  return { status: "success", type: "reconcile", diff: diff, balance: real };
}

// 把 Ledger 里 [from, to] 区间的行按符号求和（空表示不限）
function sumLedgerSigned(ss, from, to) {
  var lg = ss.getSheetByName("Ledger");
  if (!lg || lg.getLastRow() < 2) return 0;
  var v = lg.getRange(2, 1, lg.getLastRow() - 1, 3).getValues();
  var sum = 0;
  for (var i = 0; i < v.length; i++) {
    if (!v[i][0]) continue;
    var d = s2d(v[i][0]); if (!d) continue;
    var ds = d2s(d);
    if (from && ds < from) continue;
    if (to && ds > to) continue;
    sum += catSign(v[i][1]) * (parseFloat(v[i][2]) || 0);
  }
  return Math.round(sum * 100) / 100;
}

// 记账起始日 = 最早的一条锚点。这之前发生的事都已经含在初始余额里，一律不补录。
function bookStart(ss) { return anchorBookStart(readAnchorRows(ss)); }

// sumLedgerSigned 的内存版：lv 是 getDataRange() 拿到的原始整表（含表头行）。
// 解析方式必须和 sumLedgerSigned 逐字一致 —— readAllInner 里另一处用的是
// new Date(字符串)（按 UTC 解析），和这里的 s2d（按本地午夜）差一天，
// 混用会让锚点边界上的流水被多算或漏算。
function sumSignedRows(lv, from, to) {
  var sum = 0;
  for (var i = 1; i < lv.length; i++) {
    if (!lv[i][0]) continue;
    var d = s2d(lv[i][0]); if (!d) continue;
    var ds = d2s(d);
    if (from && ds < from) continue;
    if (to && ds > to) continue;
    sum += catSign(lv[i][1]) * (parseFloat(lv[i][2]) || 0);
  }
  return Math.round(sum * 100) / 100;
}

// arows / lv 传进来就复用，不传就自己去读（reconcile 等单次写操作走这条）
function computeCash(ss, arows, lv) {
  var a = anchorLatest(arows || readAnchorRows(ss));
  if (!a) return { balance: 0, anchorDate: "", anchorAmount: 0, hasAnchor: false };
  var ad = d2s(a.date);
  var since = lv ? sumSignedRows(lv, ad, null) : sumLedgerSigned(ss, ad, null);
  return {
    balance: Math.round((a.amount + since) * 100) / 100,
    anchorDate: ad, anchorAmount: a.amount, anchorNote: a.note, hasAnchor: true
  };
}

// 券商现金按「增量」调整，避免用过期的本地值整体覆盖 Sheet
function adjustCash(ss, data) {
  var sh = ss.getSheetByName("Stock");
  var row = stockRowOf(sh, "Cash");
  if (row < 0) {
    row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 2).setValues([["Cash", "Gold.coin.cash"]]);
    sh.getRange(row, 5).setValue(0);
  }
  var cur = parseFloat(sh.getRange(row, 5).getValue()) || 0;
  var next = Math.round((cur + (parseFloat(data.delta) || 0)) * 100) / 100;
  sh.getRange(row, 5).setValue(next);
  return { status: "success", type: "adjustCash", amount: next };
}

// ==================== Savings（储蓄）====================
// 表结构 A:ID B:Name C:Type D:Balance E:Rate F:Last Post G:Next update H:Maturity I:Status
// 规则（全部在这里算，小程序只负责显示）：
//   · 余额只在「Next update」那天变，利息 = 从 Last Post 到当天的实际天数
//   · Rate 按 APY 处理，换算成日利率 (1+APY)^(1/365)-1，按日复利，年化正好等于 APY
//   · 任何中途变动（改利率 / 转入 / 转出）：先结息到当天 → Last Post 设为当天 → 再改
//   · 手动改余额：以手动值为准，不结息，只重设锚点
//   · CD 到期：结息到到期日 → 本息自动转入 OS 账户 → Status 置 closed
var SAV_COL = { ID:1, NAME:2, TYPE:3, BAL:4, RATE:5, POST:6, NEXT:7, MAT:8, STATUS:9 };

function savSheet(ss) {
  var sh = ss.getSheetByName("Savings");
  if (!sh) throw new Error("找不到 Savings 表");
  return sh;
}
function d2s(d) { return Utilities.formatDate(d, TZ, "yyyy-MM-dd"); }
function s2d(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return new Date(d2s(v) + "T00:00:00");
  var t = v.toString().trim();
  if (!t) return null;
  return new Date(t.slice(0, 10) + "T00:00:00");
}
function todaySv() { return new Date(d2s(new Date()) + "T00:00:00"); }
function firstOfNextMonth(d) { return new Date(d.getFullYear(), d.getMonth() + 1, 1); }
function dayDiff(a, b) { return Math.round((b - a) / 86400000); }
// 4 / 4.1 / 0.04 都能识别：>1 视为百分数
function normRate(v) {
  var r = parseFloat(v) || 0;
  return r > 1 ? r / 100 : r;
}
// APY -> 日利率，按日复利，一年正好是 APY
function accrue(bal, apy, days) {
  if (days <= 0 || bal <= 0 || apy <= 0) return 0;
  var daily = Math.pow(1 + apy, 1 / 365) - 1;
  return bal * (Math.pow(1 + daily, days) - 1);
}

function readSavRows(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var v = sh.getRange(2, 1, last - 1, 9).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    if (!v[i][1]) continue;                       // 没名字的行跳过
    var st = (v[i][8] || "").toString().trim().toLowerCase();
    out.push({
      row: i + 2,
      raw: v[i].slice(0, 9),          // 原始单元格，回写时原样带上不归本函数管的列
      id: (v[i][0] || "").toString().trim(),
      name: v[i][1].toString().trim(),
      type: (v[i][2] || "OS").toString().trim().toUpperCase(),
      bal: parseFloat(v[i][3]) || 0,
      rate: normRate(v[i][4]),
      post: s2d(v[i][5]) || todaySv(),
      mat: s2d(v[i][7]),
      closed: (st === "closed" || st === "matured")
    });
  }
  return out;
}
// A:I 一次写完。逐格 setValue 是 5 次往返，合成一次能省 4 次。
// NAME / TYPE / RATE / MAT 四列不由本函数计算，从 raw 原样带回，绝不改动。
function writeSavRow(sh, r) {
  var out = r.raw.slice(0, 9);
  out[SAV_COL.ID - 1]     = r.id;
  out[SAV_COL.BAL - 1]    = Math.round(r.bal * 100) / 100;
  out[SAV_COL.POST - 1]   = d2s(r.post);
  out[SAV_COL.NEXT - 1]   = r.closed ? "" : d2s(firstOfNextMonth(r.post));
  out[SAV_COL.STATUS - 1] = r.closed ? "closed" : "active";
  sh.getRange(r.row, 1, 1, 9).setValues([out]);
}
function newSavId() { return "sv_" + Utilities.getUuid().slice(0, 8); }

// 结息到指定日期（不写表，只改内存对象）
function settleTo(r, when) {
  var days = dayDiff(r.post, when);
  if (days <= 0) return 0;
  var itr = accrue(r.bal, r.rate, days);
  r.bal += itr;
  r.post = when;
  return itr;
}

// 主引擎：补齐所有该入的月息 + 处理到期。可重复调用，结果一致。
function runSavings(ss) {
  var sh = savSheet(ss);
  var rows = readSavRows(sh);
  var today = todaySv();
  var notices = [];
  var osRow = null;
  for (var i = 0; i < rows.length; i++) {
    if (!rows[i].closed && rows[i].type === "OS") { osRow = rows[i]; break; }
  }

  rows.forEach(function (r) {
    if (r.closed) return;
    // 先记下「原本就没有 ID」，下一行会把它填上。之前是靠回读单元格判断，
    // 每行多一次读；没到结息日时 changed 为 false，恰好每次打开都要付这笔钱。
    var needId = !r.id;
    if (needId) r.id = newSavId();
    var changed = false;

    // 按月推进：每次结到「下月 1 号」，不超过到期日
    while (true) {
      var nxt = firstOfNextMonth(r.post);
      if (r.mat && nxt > r.mat) break;
      if (nxt > today) break;
      settleTo(r, nxt);
      changed = true;
    }

    // 到期：最后一段按实际天数结息，本息转入 OS
    if (r.mat && today >= r.mat) {
      settleTo(r, r.mat);
      var payout = Math.round(r.bal * 100) / 100;
      r.closed = true;
      changed = true;
      if (osRow && osRow.id !== r.id) {
        settleTo(osRow, r.mat);            // OS 先结息到那一刻，再入账（锚点规则）
        osRow.bal += payout;
        osRow.post = r.mat;
        writeSavRow(sh, osRow);
        notices.push(r.name + " 已于 " + d2s(r.mat) + " 到期，本息 $" +
                     Math.round(payout).toLocaleString("en-US") + " 已转入 " + osRow.name);
      } else {
        notices.push(r.name + " 已于 " + d2s(r.mat) + " 到期，本息 $" +
                     Math.round(payout).toLocaleString("en-US") + "（未找到 OS 账户，请手动处理）");
      }
    }
    if (changed || needId) writeSavRow(sh, r);
  });

  notices.forEach(function (t) { addNotice(ss, t); });
  // rows 已经是回写后的状态，不必再整表读一遍
  return savOut(rows);
}

// 输出给小程序的格式（字段名必须和 index.html 的 rebuildSavings 一致）
function savOut(rows) {
  return rows.map(function (r) {
    return {
      id: r.id,
      name: r.name,
      type: r.type,
      balance: Math.round(r.bal * 100) / 100,
      rate: r.rate,                                  // 小数形式，如 0.034
      lastPost: r.post ? d2s(r.post) : "",
      nextUpdate: r.closed ? "" : d2s(firstOfNextMonth(r.post)),
      maturity: r.mat ? d2s(r.mat) : "",
      status: r.closed ? "closed" : "active"
    };
  });
}

// ---- 小程序发起的写操作 ----
function findSav(rows, id) {
  for (var i = 0; i < rows.length; i++) if (rows[i].id === id) return rows[i];
  return null;
}
function addSaving(ss, data) {
  var sh = savSheet(ss);
  var today = todaySv();
  var bal = parseFloat(data.balance) || 0;
  var id = newSavId();
  var row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 9).setValues([[
    id, (data.name || "").toString().trim(), (data.type || "CD").toString().toUpperCase(),
    Math.round(bal * 100) / 100, normRate(data.rate), d2s(today),
    d2s(firstOfNextMonth(today)), data.maturity || "", "active"
  ]]);
  // 从来源账户扣款（先结息再扣，不吃掉已滚利息）
  if (data.srcId) {
    var r = findSav(readSavRows(sh), data.srcId);
    if (r) { settleTo(r, today); r.bal -= bal; writeSavRow(sh, r); }
  }
  return { status: "success", type: "addSaving", id: id, savings: savOut(readSavRows(sh)) };
}
function updateSaving(ss, data) {
  var sh = savSheet(ss);
  var r = findSav(readSavRows(sh), data.id);
  if (!r) return { status: "error", message: "找不到账户 " + data.id };
  var today = todaySv();

  if (data.balance != null && data.balance !== "") {
    r.bal = parseFloat(data.balance) || 0;      // 手动改余额：以手动值为准，不结息
    r.post = today;
  } else if (data.rate != null && data.rate !== "" && normRate(data.rate) !== r.rate) {
    settleTo(r, today);                          // 改利率：先按旧利率结息，再换新利率
    r.post = today;
  }
  // 改到 raw 上，交给 writeSavRow 一次写完（分开 setValue 会被随后的整行回写覆盖）
  if (data.rate != null && data.rate !== "") r.raw[SAV_COL.RATE - 1] = normRate(data.rate);
  if (data.name) r.raw[SAV_COL.NAME - 1] = data.name.toString().trim();
  if (data.maturity != null) r.raw[SAV_COL.MAT - 1] = data.maturity || "";
  writeSavRow(sh, r);
  return { status: "success", type: "updateSaving", id: r.id, savings: savOut(readSavRows(sh)) };
}
// 转入/转出：先结息到今天，再加减，锚点重设
function adjustSaving(ss, data) {
  var sh = savSheet(ss);
  var r = findSav(readSavRows(sh), data.id);
  if (!r) return { status: "error", message: "找不到账户 " + data.id };
  var today = todaySv();
  settleTo(r, today);
  r.bal += parseFloat(data.delta) || 0;
  r.post = today;
  writeSavRow(sh, r);
  return { status: "success", type: "adjustSaving", id: r.id, savings: savOut(readSavRows(sh)) };
}
function deleteSaving(ss, data) {
  var sh = savSheet(ss);
  var r = findSav(readSavRows(sh), data.id);
  if (!r) return { status: "error", message: "找不到账户 " + data.id };
  sh.deleteRow(r.row);
  return { status: "success", type: "deleteSaving", id: data.id, savings: savOut(readSavRows(sh)) };
}

// 清理历史上重复写入的固定支出（同一个 key 只保留最早那行）
// 用法：在编辑器里手动运行一次 cleanDuplicateKeys
function cleanDuplicateKeys() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var lg = ledgerSheet(ss);
  var last = lg.getLastRow();
  if (last < 2) { Logger.log("Ledger 为空"); return; }
  var keys = lg.getRange(2, 5, last - 1, 1).getValues();
  var seen = {}, dup = [];
  for (var i = 0; i < keys.length; i++) {
    var k = (keys[i][0] || "").toString().trim();
    if (!k) continue;
    if (seen[k]) dup.push(i + 2); else seen[k] = true;
  }
  dup.sort(function (a, b) { return b - a; });          // 从下往上删，行号才不会错位
  dup.forEach(function (r) { lg.deleteRow(r); });
  Logger.log(dup.length ? ("已删除 " + dup.length + " 行重复：原行号 " + dup.join(",")) : "没有发现重复");
}

// ==================== Bond（国债）====================
// 表结构 A:ID B:Name C:Type D:Start E:Term F:Rate G:Principal H:Balance I:LastPost J:Status
// 规则：
//   T-Note  每半年付息 = 本金 × 利率 ÷ 2 → 直接打进流动现金（Ledger 记 Income · 国债利息）
//   I-Bond  每半年复利 = 余额 ×(1 + 利率/2)，不产生现金；改利率只影响之后的复利
//   T-Bill  持有期不动，到期一次性拿回 本金 + 本金×利率×年数
//   到期：本金记 Redeem · 国债（加现金但不算收入），利息部分记 Income · 国债利息，Status → closed
var BOND_COL = { ID:1, NAME:2, TYPE:3, START:4, TERM:5, RATE:6, PRIN:7, BAL:8, POST:9, STATUS:10 };

function bondSheet(ss) {
  var sh = ss.getSheetByName("Bond");
  if (!sh) throw new Error("找不到 Bond 表");
  var h = sh.getRange(1, 9, 1, 2).getValues()[0];
  if (h[0] === "" || h[1] === "") {
    sh.getRange(1, 9, 1, 2).setValues([[h[0] || "LastPost", h[1] || "Status"]]);
  }
  return sh;
}
function addMonthsD(d, n) { var x = new Date(d.getFullYear(), d.getMonth() + n, d.getDate()); return x; }
function addYearsD(d, n) { return new Date(d.getFullYear() + n, d.getMonth(), d.getDate()); }

function readBondRows(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var v = sh.getRange(2, 1, last - 1, 10).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    if (!v[i][1]) continue;
    var st = (v[i][9] || "").toString().trim().toLowerCase();
    var start = s2d(v[i][3]);
    if (!start) continue;
    var term = parseInt(v[i][4], 10) || 1;
    var prin = parseFloat(v[i][6]) || 0;
    out.push({
      row: i + 2,
      raw: v[i].slice(0, 10),         // 原始单元格，回写时原样带上不归本函数管的列
      id: (v[i][0] || "").toString().trim(),
      name: v[i][1].toString().trim(),
      type: (v[i][2] || "T-Note").toString().trim(),
      start: start, term: term,
      rate: normRate(v[i][5]),
      principal: prin,
      bal: (v[i][7] === "" || v[i][7] == null) ? prin : (parseFloat(v[i][7]) || 0),
      post: s2d(v[i][8]) || start,
      closed: (st === "closed" || st === "matured"),
      mat: addYearsD(start, term)
    });
  }
  return out;
}
// A:J 一次写完（原本 4 次 setValue = 4 次往返）。
// NAME / TYPE / START / TERM / RATE / PRIN 不由本函数计算，从 raw 原样带回。
function writeBondRow(sh, r) {
  var out = r.raw.slice(0, 10);
  out[BOND_COL.ID - 1]     = r.id;
  out[BOND_COL.BAL - 1]    = Math.round(r.bal * 100) / 100;
  out[BOND_COL.POST - 1]   = d2s(r.post);
  out[BOND_COL.STATUS - 1] = r.closed ? "closed" : "active";
  sh.getRange(r.row, 1, 1, 10).setValues([out]);
}
function newBondId() { return "bd_" + Utilities.getUuid().slice(0, 8); }

// 往 Ledger 写一笔现金流，靠 key 防重复
function ledgerOnce(ss, key, dateStr, cat, amt, note) {
  if (!(amt > 0)) return false;
  var res = autoLedger(ss, { key: key, date: dateStr, category: cat, amount: amt, note: note });
  return res && res.status === "success";
}

// bookIn 传进来就复用（readAllInner 已经算过），不传就自己去读
function runBonds(ss, bookIn) {
  var sh = bondSheet(ss);
  var rows = readBondRows(sh);
  var today = todaySv();
  var book = (bookIn !== undefined) ? bookIn : bookStart(ss);   // 记账起始日；更早的一律跳过

  rows.forEach(function (r) {
    if (r.closed) return;
    var needId = !r.id;
    if (needId) r.id = newBondId();
    var changed = false;

    // 半年一次的付息 / 复利
    var guard = 0;
    while (guard++ < 200) {
      var next = addMonthsD(r.post, 6);
      if (next > r.mat || next > today) break;
      var ds = d2s(next);
      if (book && next < book) {                     // 记账开始之前：只推进进度，不补录
        r.post = next; changed = true; continue;
      }
      if (r.type === "I-Bond") {
        r.bal = r.bal * (1 + r.rate / 2);            // 用当下这一期的利率复利
      } else if (r.type === "T-Note") {
        var coupon = Math.round(r.principal * r.rate / 2 * 100) / 100;
        // 只写流水、不发通知：利息在「本月收入明细」里看得到，通知反而是噪音
        ledgerOnce(ss, "bond:" + r.id + ":" + ds, ds, "Income · 国债利息", coupon, r.name + " 半年息");
      }
      r.post = next;
      changed = true;
    }

    // 到期
    if (today >= r.mat) {
      var md = d2s(r.mat);
      if (book && r.mat < book) { r.closed = true; writeBondRow(sh, r); return; }  // 记账前就到期了
      var interest = 0, principal = r.principal;
      if (r.type === "I-Bond") { interest = Math.max(0, r.bal - r.principal); }
      else if (r.type === "T-Bill") { interest = Math.round(r.principal * r.rate * r.term * 100) / 100; }
      ledgerOnce(ss, "bondmat:" + r.id, md, "Redeem · 国债", principal, r.name + " 到期本金");
      if (interest > 0) {
        ledgerOnce(ss, "bondint:" + r.id, md, "Income · 国债利息", interest, r.name + " 到期利息");
      }
      addNotice(ss, r.name + " 已于 " + md + " 到期，本息 $" +
                Math.round(principal + interest).toLocaleString("en-US") + " 已存入流动现金");
      r.closed = true;
      changed = true;
    }
    if (changed || needId) writeBondRow(sh, r);
  });
  // rows 已经是回写后的状态，不必再整表读一遍
  return bondOut(rows);
}

function bondOut(rows) {
  return rows.map(function (r) {
    return {
      id: r.id, name: r.name, type: r.type,
      start: d2s(r.start), term: r.term, rate: r.rate,
      principal: Math.round(r.principal * 100) / 100,
      balance: Math.round(r.bal * 100) / 100,
      lastPost: d2s(r.post), maturity: d2s(r.mat),
      status: r.closed ? "closed" : "active"
    };
  });
}

function findBond(rows, id) {
  for (var i = 0; i < rows.length; i++) if (rows[i].id === id) return rows[i];
  return null;
}
function addBond(ss, data) {
  var sh = bondSheet(ss);
  var row = sh.getLastRow() + 1;
  var id = newBondId();
  var start = (data.start || d2s(todaySv())).toString().slice(0, 10);
  var prin = parseFloat(data.principal) || 0;
  var name = (data.name || "").toString().trim();
  var type = (data.type || "T-Note").toString().trim();

  // 防重复：同名 + 同起始日 + 同本金的活跃记录已存在就不再建
  var exist = readBondRows(sh);
  for (var i = 0; i < exist.length; i++) {
    if (!exist[i].closed && exist[i].name === name &&
        d2s(exist[i].start) === start && Math.abs(exist[i].principal - prin) < 0.01) {
      return { status: "error", message: "已存在同样的国债：" + name + "（" + start + "）" };
    }
  }
  // 进度直接推到「今天之前最近一次付息日」，历史利息不补录
  var post = s2d(start), today0 = todaySv(), guard0 = 0;
  while (guard0++ < 200) {
    var nx = addMonthsD(post, 6);
    if (nx > today0) break;
    post = nx;
  }
  sh.getRange(row, 1, 1, 10).setValues([[
    id, name, type, start, parseInt(data.term, 10) || 1, normRate(data.rate),
    prin, (data.balance != null && data.balance !== "") ? parseFloat(data.balance) : prin,
    d2s(post), "active"
  ]]);
  if (data.srcId) {                       // 从储蓄账户扣款
    var r = findSav(readSavRows(savSheet(ss)), data.srcId);
    if (r) { settleTo(r, todaySv()); r.bal -= prin; writeSavRow(savSheet(ss), r); }
  }
  return { status: "success", type: "addBond", id: id, bond: bondOut(readBondRows(sh)) };
}
function updateBond(ss, data) {
  var sh = bondSheet(ss);
  var r = findBond(readBondRows(sh), data.id);
  if (!r) return { status: "error", message: "找不到国债 " + data.id };
  if (data.name) sh.getRange(r.row, BOND_COL.NAME).setValue(data.name.toString().trim());
  if (data.type) sh.getRange(r.row, BOND_COL.TYPE).setValue(data.type.toString().trim());
  if (data.start) sh.getRange(r.row, BOND_COL.START).setValue(data.start);
  if (data.term) sh.getRange(r.row, BOND_COL.TERM).setValue(parseInt(data.term, 10) || 1);
  if (data.rate != null && data.rate !== "") sh.getRange(r.row, BOND_COL.RATE).setValue(normRate(data.rate));
  if (data.principal != null && data.principal !== "") sh.getRange(r.row, BOND_COL.PRIN).setValue(parseFloat(data.principal) || 0);
  // 余额手动填就以手动为准（比如 I-Bond 利率改晚了，自己按官网数字校正）
  if (data.balance != null && data.balance !== "") sh.getRange(r.row, BOND_COL.BAL).setValue(parseFloat(data.balance) || 0);
  return { status: "success", type: "updateBond", id: r.id, bond: bondOut(readBondRows(sh)) };
}
function deleteBond(ss, data) {
  var sh = bondSheet(ss);
  var r = findBond(readBondRows(sh), data.id);
  if (!r) return { status: "error", message: "找不到国债 " + data.id };
  sh.deleteRow(r.row);
  return { status: "success", type: "deleteBond", id: data.id, bond: bondOut(readBondRows(sh)) };
}

// 清理记账起始日之前被误补录的自动流水（国债利息、固定支出、工资、定期转账）
// 用法：在编辑器里手动运行一次 cleanBackfill
function cleanBackfill() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var book = bookStart(ss);
  if (!book) { Logger.log("Anchor 表还没有起始行，先填一行再运行"); return; }
  var bs = d2s(book);
  var lg = ledgerSheet(ss);
  var last = lg.getLastRow();
  if (last < 2) { Logger.log("Ledger 为空"); return; }
  var v = lg.getRange(2, 1, last - 1, 5).getValues();
  var del = [];
  for (var i = 0; i < v.length; i++) {
    var key = (v[i][4] || "").toString();
    if (!key) continue;                       // 手动记的账不动
    var d = s2d(v[i][0]);
    if (!d) continue;
    if (d2s(d) < bs) del.push(i + 2);
  }
  del.sort(function (a, b) { return b - a; });
  del.forEach(function (r) { lg.deleteRow(r); });
  Logger.log(del.length ? ("已删除 " + del.length + " 行 " + bs + " 之前的自动补录")
                        : ("没有发现 " + bs + " 之前的自动补录"));
}

// ==================== HSA ====================
// 表结构 A:Name B:Anchor Date C:Anchor Amount D:Rate E:Floor F:Balance G:Updated
// 固定两行：Cash / Investment。B、C、D、E 由你填，F、G 是算出来的，勿手改。
//
// 模型与流动现金同构：锚点 + 之后的全部 HSA 流水，每次从头重放。
// 不用增量推进，是为了让「补记一笔前几天的开销」也能自愈。
//
//   Cash        随 HSA 收入（供款/雇主补助）加、随 HSA 支出减
//   收入入账那天 = 再分配日：
//     ① 先按年化 Rate 把 Investment 结算到这一天
//     ② Cash 超过 Floor 的部分转入 Investment，成为新本金
//     ③ Cash 没到 Floor 就不转（花得多的月份自动跳过）
//
// 账户之间的搬动不写 Ledger —— 那是 HSA 内部的事，写进去会污染
// 「本月存入 / 本月开销」两个合计。余额本身回写到 F 列做备份。
var HSA_COL = { NAME:1, ADATE:2, AAMT:3, RATE:4, FLOOR:5, SWEEP:6, BAL:7, UPD:8 };
var HSA_HEAD = ["Name", "Anchor Date", "Anchor Amount", "Rate", "Floor",
                "Sweep", "Balance(自动算)", "Updated"];
// 自动补仓频率：多久做一次「结算投资收益 + 把 Cash 超出部分扫进投资」
var SWEEP_MONTHS = { biweekly: 0, monthly: 1, quarterly: 3 };   // biweekly 特判为 14 天
function normSweep(v) {
  var t = (v || "").toString().trim().toLowerCase();
  return SWEEP_MONTHS.hasOwnProperty(t) ? t : "biweekly";
}
function nextSweepDate(d, freq) {
  if (freq === "biweekly") { var x = new Date(d.getTime()); x.setDate(x.getDate() + 14); return x; }
  return new Date(d.getFullYear(), d.getMonth() + (SWEEP_MONTHS[freq] || 1), d.getDate());
}

function hsaSheet(ss) {
  var sh = ss.getSheetByName("HSA");
  if (!sh) {
    sh = ss.insertSheet("HSA");
    sh.getRange(1, 1, 3, HSA_HEAD.length).setValues([
      HSA_HEAD,
      ["Cash", "", 0, "", 2000, "biweekly", "", ""],
      ["Investment", "", 0, 10, "", "", "", ""]
    ]);
    return sh;
  }
  // 表已存在但表头不是我们这一套（比如更早手工建的 Account / Amount）：
  // 一次性改写表头。只认 B 列的标题，判空是不够的 —— 旧表 B1 写着
  // 「Amount」，非空，会被误判成「表头没问题」而带着错误语义继续算。
  var h = sh.getRange(1, 1, 1, HSA_HEAD.length).getValues()[0];
  if ((h[HSA_COL.ADATE - 1] || "").toString().trim() !== HSA_HEAD[HSA_COL.ADATE - 1]) {
    sh.getRange(1, 1, 1, HSA_HEAD.length).setValues([HSA_HEAD]);
  }
  // Rate / Floor 留空会算出「不增值」和「Cash 全额扫走」两个危险结果，
  // 所以补上文档写明的默认值，并写回表里让你看得见、改得动。
  var last = sh.getLastRow();
  if (last >= 2) {
    var body = sh.getRange(2, 1, last - 1, HSA_HEAD.length).getValues();
    var dirty = false;
    for (var i = 0; i < body.length; i++) {
      var nm = (body[i][HSA_COL.NAME - 1] || "").toString().trim().toLowerCase();
      if (nm === "investment" && body[i][HSA_COL.RATE - 1] === "") {
        body[i][HSA_COL.RATE - 1] = 10; dirty = true;
      }
      if (nm === "cash" && body[i][HSA_COL.FLOOR - 1] === "") {
        body[i][HSA_COL.FLOOR - 1] = 2000; dirty = true;
      }
      if (nm === "cash" && body[i][HSA_COL.SWEEP - 1] === "") {
        body[i][HSA_COL.SWEEP - 1] = "biweekly"; dirty = true;
      }
    }
    if (dirty) sh.getRange(2, 1, last - 1, HSA_HEAD.length).setValues(body);
  }
  return sh;
}

function readHsaRows(sh) {
  var last = sh.getLastRow();
  if (last < 2) return {};
  var v = sh.getRange(2, 1, last - 1, HSA_HEAD.length).getValues();
  var out = {};
  for (var i = 0; i < v.length; i++) {
    var name = (v[i][HSA_COL.NAME - 1] || "").toString().trim();
    if (!name) continue;
    out[name.toLowerCase()] = {
      row: i + 2,
      raw: v[i].slice(0, HSA_HEAD.length),
      name: name,
      adate: s2d(v[i][HSA_COL.ADATE - 1]),
      aamt: parseFloat(v[i][HSA_COL.AAMT - 1]) || 0,
      rate: normRate(v[i][HSA_COL.RATE - 1]),
      floor: parseFloat(v[i][HSA_COL.FLOOR - 1]) || 0,
      sweep: normSweep(v[i][HSA_COL.SWEEP - 1])
    };
  }
  return out;
}

function writeHsaRow(sh, r, bal, upd) {
  var out = r.raw.slice(0, HSA_HEAD.length);
  out[HSA_COL.BAL - 1] = Math.round(bal * 100) / 100;
  out[HSA_COL.UPD - 1] = upd;
  sh.getRange(r.row, 1, 1, HSA_HEAD.length).setValues([out]);
}

// 把 Ledger 原始整表里的 HSA 流水挑出来，按日期升序返回
function hsaFlows(lv, from) {
  var out = [];
  for (var i = 1; i < lv.length; i++) {
    if (!lv[i][0]) continue;
    var cat = (lv[i][1] || "").toString().trim();
    if (catKind(cat) !== "hsa") continue;
    var d = s2d(lv[i][0]); if (!d) continue;
    var ds = d2s(d);
    if (from && ds < from) continue;
    out.push({ ds: ds, dir: hsaKind(cat), amt: parseFloat(lv[i][2]) || 0 });
  }
  out.sort(function (a, b) { return a.ds < b.ds ? -1 : a.ds > b.ds ? 1 : 0; });
  return out;
}

function runHsa(ss, lv) {
  var sh = hsaSheet(ss);
  var rows = readHsaRows(sh);
  var C = rows["cash"], I = rows["investment"];
  if (!C || !I) return { cash: 0, investment: 0, ready: false,
                         message: "HSA 表需要 Cash 和 Investment 两行" };
  if (!lv) {
    var lg = ss.getSheetByName("Ledger");
    lv = lg ? lg.getDataRange().getValues() : [[]];
  }
  var start = C.adate || I.adate;
  var startS = start ? d2s(start) : null;
  var flows = hsaFlows(lv, startS);

  var cash = C.aamt, inv = I.aamt;
  var invPost = I.adate || C.adate || todaySv();
  var floor = C.floor;
  var sweepFreq = C.sweep;
  // 从锚点当天开始就允许补仓；之后每满一个周期才再做一次
  var sweepDue = C.adate || I.adate || todaySv();
  var lastSweep = "";

  // 按天分组重放：先把当天的流水全部记上，再判断当天是不是再分配日
  var i = 0;
  while (i < flows.length) {
    var day = flows[i].ds, hasIncome = false;
    while (i < flows.length && flows[i].ds === day) {
      if (flows[i].dir === "in") { cash += flows[i].amt; hasIncome = true; }
      else { cash -= flows[i].amt; }
      i++;
    }
    if (!hasIncome) continue;               // 只有开销的日子不做再分配
    var dayD = s2d(day);
    if (dayD < sweepDue) continue;          // 还没到下一次自动补仓的时点
    inv += accrue(inv, I.rate, dayDiff(invPost, dayD));   // ① 先结算投资收益
    invPost = dayD;
    if (cash > floor) {                                   // ② 超出部分转入投资
      inv += (cash - floor);
      cash = floor;
      lastSweep = day;
    }
    sweepDue = nextSweepDate(dayD, sweepFreq);            // ③ 排下一次
  }

  var today = d2s(todaySv());
  writeHsaRow(sh, C, cash, today);
  writeHsaRow(sh, I, inv, today);
  return {
    cash: Math.round(cash * 100) / 100,
    investment: Math.round(inv * 100) / 100,
    rate: I.rate, floor: floor, sweep: sweepFreq,
    anchorDate: startS || "", lastSweep: lastSweep,
    invPost: d2s(invPost), updated: today, ready: true
  };
}

// 重设锚点：把某一行的起算余额定在今天（对账用）
function updateHsa(ss, data) {
  var sh = hsaSheet(ss);
  var rows = readHsaRows(sh);
  var key = (data.name || "").toString().trim().toLowerCase();
  var r = rows[key];
  if (!r) return { status: "error", message: "HSA 表里找不到 " + data.name };
  var out = r.raw.slice(0, HSA_HEAD.length);
  if (data.amount != null && data.amount !== "") {
    out[HSA_COL.AAMT - 1] = parseFloat(data.amount) || 0;
    out[HSA_COL.ADATE - 1] = d2s(todaySv());
  }
  if (data.rate != null && data.rate !== "")  out[HSA_COL.RATE - 1]  = normRate(data.rate);
  if (data.floor != null && data.floor !== "") out[HSA_COL.FLOOR - 1] = parseFloat(data.floor) || 0;
  if (data.sweep) out[HSA_COL.SWEEP - 1] = normSweep(data.sweep);
  sh.getRange(r.row, 1, 1, HSA_HEAD.length).setValues([out]);
  return { status: "success", type: "updateHsa", hsa: safeRun(function () { return runHsa(ss); }, null) };
}

// ==================== Config（小程序的设置）====================
// A:key  B:value(JSON)
// 固定支出、Payroll、定期转账、HSA 供款、401k、房贷这些「设置类」数据，
// 以前只存在手机的 localStorage 里。iOS 重新 add to home screen 会开一个
// 全新的存储容器，清网站数据、换设备同理 —— 设置就全没了，而且没有备份。
// 现在以 Sheet 为准：读取时下发，保存时同时写本地（立即生效）和这里（持久）。
function configSheet(ss) {
  var sh = ss.getSheetByName("Config");
  if (!sh) {
    sh = ss.insertSheet("Config");
    sh.getRange(1, 1, 1, 2).setValues([["key", "value"]]);
  }
  return sh;
}

function readConfig(ss) {
  var sh = ss.getSheetByName("Config");
  if (!sh || sh.getLastRow() < 2) return {};
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  var out = {};
  for (var i = 0; i < v.length; i++) {
    var k = (v[i][0] || "").toString().trim();
    if (!k) continue;
    var raw = (v[i][1] || "").toString();
    if (!raw) continue;
    try { out[k] = JSON.parse(raw); }
    catch (e) { Logger.log("Config 解析失败: " + k); }   // 坏行跳过，不拖垮整次读取
  }
  return out;
}

// 一次写一个键。value 传 JSON 字符串。
function saveConfig(ss, data) {
  var key = (data.key || "").toString().trim();
  if (!key) return { status: "error", message: "saveConfig 缺少 key" };
  var raw = (data.value == null) ? "" : data.value.toString();
  var sh = configSheet(ss);
  var last = sh.getLastRow();
  var row = -1;
  if (last > 1) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if ((keys[i][0] || "").toString().trim() === key) { row = i + 2; break; }
    }
  }
  if (row < 0) sh.appendRow([key, raw]);
  else sh.getRange(row, 1, 1, 2).setValues([[key, raw]]);
  return { status: "success", type: "saveConfig", key: key };
}

// ==================== Property（房产 / 房贷）====================
// A:Field  B:Value，一行一个字段。做成可读的键值表而不是 JSON blob，
// 是为了你能直接在 Sheet 里看和改，以后也方便把房贷月供接进固定支出。
//
//   value      房屋估值
//   loan       锚点余额（Updated 那天的贷款余额）
//   origLoan   原始贷款额，用来算已还本金比例
//   rate       年利率（%）
//   termYears  贷款年限
//   payment    标准月供
//   extra      每月额外还本
//   updated    锚点日期；余额从这天起按整月摊销
//
// 和流动现金同构：存锚点，不存「当前余额」—— 当前余额随时间推算，
// 改了 extra 立刻反映到未来每一期，不需要回头重算历史。
var PROP_FIELDS = ["value","loan","origLoan","rate","termYears","payment","extra","updated",
                   "payDay","autoPay","autoFrom"];
// payDay 每月扣款日；autoPay 1=每期自动记账；autoFrom 从哪天起自动记（日期）
// 建表时一律留空。绝不能填 0 —— readProperty 只跳过空值，0 是「有效值」，
// 会被当成真实数据把小程序里的房产数字覆盖成零。留空则读出 null，
// 前端保持本地值并把它上传上来（和 Config 一样的迁移路径）。

function propertySheet(ss) {
  var sh = ss.getSheetByName("Property");
  if (!sh) {
    sh = ss.insertSheet("Property");
    var rows = [["Field", "Value"]];
    for (var i = 0; i < PROP_FIELDS.length; i++) rows.push([PROP_FIELDS[i], ""]);
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
    return sh;
  }
  if ((sh.getRange(1, 1).getValue() || "").toString().trim() !== "Field") {
    sh.getRange(1, 1, 1, 2).setValues([["Field", "Value"]]);
  }
  return sh;
}

function readProperty(ss) {
  var sh = ss.getSheetByName("Property");
  if (!sh || sh.getLastRow() < 2) return null;
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  var out = {}, got = false;
  for (var i = 0; i < v.length; i++) {
    var k = (v[i][0] || "").toString().trim();
    if (PROP_FIELDS.indexOf(k) < 0) continue;
    var raw = v[i][1];
    if (raw === "" || raw == null) continue;
    if (k === "updated" || k === "autoFrom") {
      var d = s2d(raw);
      out[k] = (d && !isNaN(d.getTime())) ? d2s(d) : raw.toString().trim();
    } else {
      out[k] = parseFloat(raw) || 0;
    }
    got = true;
  }
  return got ? out : null;
}

// 当前余额 = 从锚点按整月摊销推算，和小程序里的 amortizeNow 同一套算法。
// Sheet 上的 loan 是锚点（updated 那天的余额），不会自己变；把推算值单独
// 写一行，你在 Sheet 里才看得到「现在到底欠多少」。
function propNextPayDate(after, payDay) {
  var day = Math.min(31, Math.max(1, parseInt(payDay, 10) || 1));
  var y = after.getFullYear(), m = after.getMonth();
  for (var i = 0; i < 3; i++) {
    var last = new Date(y, m + 1, 0).getDate();
    var d = new Date(y, m, Math.min(day, last));
    if (d > after) return d;
    m++; if (m > 11) { m = 0; y++; }
  }
  return null;
}
// 当前余额：从锚点起，每到扣款日还一期。只算锚点日期之后的扣款日。
// 与前端 mtgSchedule 同一套算法，改一边必须改另一边。
function propBalanceNow(p) {
  if (!p || !(p.loan > 0)) return null;
  var d = s2d(p.updated);
  if (!d || isNaN(d.getTime())) return null;
  var today = todaySv();
  var r = (p.rate || 0) / 100 / 12;
  var bal = p.loan;
  for (var g = 0; g < 720 && bal > 0.005; g++) {
    d = propNextPayDate(d, p.payDay);
    if (!d || d > today) break;
    var interest = bal * r;
    var principal = ((p.payment || 0) - interest) + (p.extra || 0);
    if (principal <= 0) break;                 // 月供还不够付利息，不往下算
    if (principal > bal) principal = bal;
    bal -= principal;
  }
  return Math.round(bal < 0 ? 0 : bal);
}

// 把推算出来的当前余额写进 Sheet（内容没变就不写，避免每次打开都产生一次写）
function writePropBalance(ss, p) {
  var now = propBalanceNow(p);
  if (now == null) return null;
  var sh = propertySheet(ss);
  var last = sh.getLastRow();
  var row = -1;
  if (last > 1) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if ((keys[i][0] || "").toString().trim() === "balanceNow(自动算)") { row = i + 2; break; }
    }
  }
  if (row < 0) { sh.appendRow(["balanceNow(自动算)", now]); return now; }
  if ((parseFloat(sh.getRange(row, 2).getValue()) || 0) !== now) sh.getRange(row, 2).setValue(now);
  return now;
}

function saveProperty(ss, data) {
  var sh = propertySheet(ss);
  var last = sh.getLastRow();
  var have = {};
  if (last > 1) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      have[(keys[i][0] || "").toString().trim()] = i + 2;
    }
  }
  for (var j = 0; j < PROP_FIELDS.length; j++) {
    var f = PROP_FIELDS[j];
    if (data[f] == null || data[f] === "") continue;
    var val = (f === "updated" || f === "autoFrom") ? data[f].toString().trim() : (parseFloat(data[f]) || 0);
    if (have[f]) sh.getRange(have[f], 2).setValue(val);
    else { sh.appendRow([f, val]); have[f] = sh.getLastRow(); }
  }
  return { status: "success", type: "saveProperty",
           property: safeRun(function () { return readProperty(ss); }, null) };
}

// ==================== Car（车贷）====================
// A:Field  B:Value，和 Property 一样的键值表，可以直接在 Sheet 里看和改。
//
//   price     车价（含税和首年注册），只用于展示
//   down      首付
//   loan      贷款额（financed amount）
//   apr       年利率（%）
//   months    期数
//   payment   月供；留空 = 按等额本息公式算
//   firstPay  首次还款日；之后每月同一天扣。留空 = 还没开始还
//
// 固定本金、固定利率、不提前还款，整张还款表由这几个数完全决定，不需要锚点。
// 另写一行 balanceNow(自动算)，只给人看，从不读回来。
var CAR_FIELDS = ["price","down","loan","apr","months","payment","firstPay"];

// 建表时字段一律留空（理由同 propertySheet：0 是有效值，会覆盖小程序里的数）
function carSheet(ss) {
  var sh = ss.getSheetByName("Car");
  if (!sh) {
    sh = ss.insertSheet("Car");
    var rows = [["Field", "Value"]];
    for (var i = 0; i < CAR_FIELDS.length; i++) rows.push([CAR_FIELDS[i], ""]);
    sh.getRange(1, 1, rows.length, 2).setValues(rows);
  }
  return sh;
}

// 读 + 回写 balanceNow 一次完成：整表只读一遍，余额没变就不写
function runCar(ss) {
  var sh = carSheet(ss);
  var v = sh.getDataRange().getValues();
  var out = {}, got = false, balRow = -1, balOld = null;
  for (var i = 1; i < v.length; i++) {
    var k = (v[i][0] || "").toString().trim();
    if (k === "balanceNow(自动算)") { balRow = i + 1; balOld = v[i][1]; continue; }
    if (CAR_FIELDS.indexOf(k) < 0) continue;
    var raw = v[i][1];
    if (raw === "" || raw == null) continue;
    if (k === "firstPay") {
      var d = s2d(raw);
      out[k] = (d && !isNaN(d.getTime())) ? d2s(d) : raw.toString().trim();
    } else {
      out[k] = parseFloat(raw) || 0;
    }
    got = true;
  }
  if (!got) return null;
  out.balanceNow = carBalanceNow(out);
  if (balRow < 0) sh.appendRow(["balanceNow(自动算)", out.balanceNow]);
  else if ((parseFloat(balOld) || 0) !== out.balanceNow) sh.getRange(balRow, 2).setValue(out.balanceNow);
  return out;
}

function carR2(n) { return Math.round(n * 100) / 100; }
function carPaymentOf(c) {
  if (c.payment > 0) return +c.payment;
  var P = +c.loan || 0, n = +c.months || 0, r = (+c.apr || 0) / 100 / 12;
  if (!(P > 0) || !(n > 0)) return 0;
  return carR2(r > 0 ? P * r / (1 - Math.pow(1 + r, -n)) : P / n);
}
// 截至今天的余额。与前端 carSchedule 同一套算法，改一边必须改另一边：
// 每期利息按分取整，最后一期补齐零头，31 号在小月按月末算
function carBalanceNow(c) {
  var bal = +c.loan || 0;
  var pay = carPaymentOf(c), n = +c.months || 0, r = (+c.apr || 0) / 100 / 12;
  var f = c.firstPay ? s2d(c.firstPay) : null;
  if (!f || isNaN(f.getTime()) || !(bal > 0) || !(pay > 0)) return carR2(bal);
  var today = todaySv(), day = f.getDate();
  for (var k = 0; k < n && bal > 0.004; k++) {
    var last = new Date(f.getFullYear(), f.getMonth() + k + 1, 0).getDate();
    var d = new Date(f.getFullYear(), f.getMonth() + k, Math.min(day, last));
    if (d > today) break;
    var interest = carR2(bal * r);
    var principal = carR2(pay - interest);
    if (principal <= 0) break;
    if (k === n - 1 || principal > bal) principal = bal;
    bal = carR2(bal - principal);
  }
  return bal;
}

function saveCar(ss, data) {
  var sh = carSheet(ss);
  var last = sh.getLastRow();
  var have = {};
  if (last > 1) {
    var keys = sh.getRange(2, 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) have[(keys[i][0] || "").toString().trim()] = i + 2;
  }
  for (var j = 0; j < CAR_FIELDS.length; j++) {
    var f = CAR_FIELDS[j];
    if (data[f] == null) continue;
    // 月供、首次还款日允许清空（清空 = 按公式算 / 还没开始）；其余字段空值不覆盖
    if (data[f] === "" && f !== "payment" && f !== "firstPay") continue;
    var val = (f === "firstPay") ? data[f].toString().trim()
            : (f === "payment" && (data[f] === "" || +data[f] === 0)) ? ""
            : (parseFloat(data[f]) || 0);
    if (have[f]) sh.getRange(have[f], 2).setValue(val);
    else { sh.appendRow([f, val]); have[f] = sh.getLastRow(); }
  }
  return { status: "success", type: "saveCar", car: safeRun(function () { return runCar(ss); }, null) };
}

// ==================== RSU（雇主股，按归属批次）====================
// A:Grant  B:Vest Date  C:Shares  D:Vest Price  E:Note
// 一行一个归属批次。Vest Date 到了就算已归属；未归属的 Vest Price 可留空。
//
// 这张表是 RSU 的唯一数据源。Stock 表里的 ASMIY 那一行由脚本自动写
// （股数 = 已归属合计，成本 = 加权平均归属价），你不用手动同步两处。
// 价格仍由 Stock 表 E 列的 GOOGLEFINANCE 提供，脚本不碰。
//
// 为什么 RSU 要从曲线里摘出去：曲线画的是「市值 vs 累计投入」，
// 而 RSU 你一分钱没掏 —— 算进去会凭空多出一截「收益」，那是薪酬不是投资。
var RSU_SYM = "ASMIY";                 // 雇主股代码；换雇主改这里
var RSU_COL = { GRANT:1, DATE:2, SHARES:3, PRICE:4, NOTE:5, EUR:6, FX:7, FXFOR:8 };
// D 列是美元成本（成本基准、均价都用它）。F 列填欧元时，D 列由脚本按归属日
// 的欧洲央行汇率算出来，G 列记汇率，H 列记这个汇率是按哪个归属日取的 ——
// 改了归属日就会重取。F 列留空的旧记录仍按 D 列的美元算。
var RSU_HEAD = ["Grant", "Vest Date", "Shares", "Vest Price (USD)", "Note",
                "Vest Price EUR", "EURUSD", "FX For"];

function rsuSheet(ss) {
  var sh = ss.getSheetByName("RSU");
  if (!sh) {
    sh = ss.insertSheet("RSU");
    sh.getRange(1, 1, 1, RSU_HEAD.length).setValues([RSU_HEAD]);
  }
  return sh;
}

function readRsuLots(sh) {
  var last = sh.getLastRow();
  if (last < 1) return [];
  var all = sh.getRange(1, 1, last, RSU_HEAD.length).getValues();
  // 旧表只有 5 列表头：补上欧元 / 汇率三列（只会写一次）
  if ((all[0][RSU_COL.EUR - 1] || "").toString() !== RSU_HEAD[RSU_COL.EUR - 1]) {
    sh.getRange(1, 1, 1, RSU_HEAD.length).setValues([RSU_HEAD]);
  }
  var v = all.slice(1);
  var out = [];
  for (var i = 0; i < v.length; i++) {
    var d = s2d(v[i][RSU_COL.DATE - 1]);
    var sharesRaw = v[i][RSU_COL.SHARES - 1];
    if (!d || isNaN(d.getTime())) continue;
    if (sharesRaw === "" || sharesRaw == null) continue;
    out.push({
      row: i + 2,
      grant: (v[i][RSU_COL.GRANT - 1] || "").toString().trim(),
      date: d2s(d),
      shares: parseFloat(sharesRaw) || 0,
      price: parseFloat(v[i][RSU_COL.PRICE - 1]) || 0,
      note: (v[i][RSU_COL.NOTE - 1] || "").toString().trim(),
      eur: parseFloat(v[i][RSU_COL.EUR - 1]) || 0,
      fx: parseFloat(v[i][RSU_COL.FX - 1]) || 0,
      fxFor: (function (x) { var d = s2d(x); return d && !isNaN(d.getTime()) ? d2s(d) : ""; })(v[i][RSU_COL.FXFOR - 1])
    });
  }
  out.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  return out;
}

// 填了欧元成本、已经归属、还没有对应归属日汇率的批次：取汇率，算出美元成本写回 D/G/H。
// 汇率只在第一次取，之后读 G 列，不会每次打开都联网。取不到（断网、接口挂了）
// 就先不算，美元成本留空，下次打开再试。
function convertEurLots(sh, lots, today) {
  var fetched = 0;
  for (var i = 0; i < lots.length; i++) {
    var L = lots[i];
    if (!(L.eur > 0) || L.date > today) continue;
    if (!(L.fx > 0) || L.fxFor !== L.date) {
      if (fetched++ >= 20) continue;                 // 一次最多取 20 个，防止导入大量历史时超时
      var fx = fetchEurUsd(L.date);
      if (!(fx > 0)) continue;
      L.fx = fx; L.fxFor = L.date;
    }
    var usd = Math.round(L.eur * L.fx * 10000) / 10000;
    if (usd === L.price && L.fxFor === L.date) continue;
    L.price = usd;
    sh.getRange(L.row, RSU_COL.PRICE, 1, 5).setValues([[usd, L.note, L.eur, L.fx, L.fxFor]]);
  }
}
// 欧洲央行参考汇率（frankfurter，免费、无需密钥）。周末和假日返回之前最近一个工作日的
function fetchEurUsd(date) {
  try {
    var res = UrlFetchApp.fetch("https://api.frankfurter.dev/v1/" + date + "?base=EUR&symbols=USD",
                                { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return 0;
    var j = JSON.parse(res.getContentText());
    return (j && j.rates && +j.rates.USD) || 0;
  } catch (e) {
    return 0;
  }
}

// 把已归属的股数和加权平均成本写回 Stock 表的 ASMIY 行。
// 只动 C/D 两列 —— E 列是 GOOGLEFINANCE 公式，绝不能碰。
function syncRsuToStock(ss, vestedShares, avgCost) {
  var sh = ss.getSheetByName("Stock");
  if (!sh) return false;
  var row = stockRowOf(sh, RSU_SYM);
  if (row < 0) return false;
  var cur = sh.getRange(row, 3, 1, 2).getValues()[0];
  var sameShares = Math.abs((parseFloat(cur[0]) || 0) - vestedShares) < 1e-6;
  var sameCost = Math.abs((parseFloat(cur[1]) || 0) - avgCost) < 0.005;
  if (sameShares && sameCost) return false;                 // 没变就不写
  sh.getRange(row, 3, 1, 2).setValues([[vestedShares, avgCost]]);
  return true;
}

// 小程序里改完整张归属表后整体覆盖。lots 是 JSON 数组：
// [{date:"2026-02-15", shares:120, price:30, grant:"", note:""}, ...]
function saveRsu(ss, data) {
  var lots;
  try { lots = JSON.parse(data.lots || "[]"); }
  catch (e) { return { status: "error", message: "RSU 数据格式不对" }; }
  var sh = rsuSheet(ss);
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, RSU_HEAD.length).clearContent();
  var rows = [];
  for (var i = 0; i < lots.length; i++) {
    var L = lots[i] || {};
    var d = (L.date || "").toString().trim();
    if (!d) continue;                                  // 没填日期的行直接丢掉
    var eur = parseFloat(L.eur) || 0;
    // 填了欧元：美元成本由 runRsu 按归属日汇率算；同一归属日已经取过的汇率带回来，不重取
    var keepFx = eur > 0 && parseFloat(L.fx) > 0 && L.fxFor === d;
    rows.push([(L.grant || "").toString(), d,
               parseFloat(L.shares) || 0,
               eur > 0 ? "" : ((L.price === "" || L.price == null) ? "" : (parseFloat(L.price) || 0)),
               (L.note || "").toString(),
               eur > 0 ? eur : "",
               keepFx ? parseFloat(L.fx) : "",
               keepFx ? d : ""]);
  }
  if (rows.length) sh.getRange(2, 1, rows.length, RSU_HEAD.length).setValues(rows);
  // 在小程序里明确删光了：ASMIY 归零。runRsu 遇到空表不写 Stock（怕清掉手填的股数），
  // 原来这里也没写，删光后 ASMIY 停在删之前的股数，总额不变
  else syncRsuToStock(ss, 0, 0);
  return { status: "success", type: "saveRsu",
           rsu: safeRun(function () { return runRsu(ss); }, null) };
}

function runRsu(ss) {
  // 建表要放在读路径里：只打开小程序是纯读，表不会自己出现，
  // 你在 Sheet 里看不到也就无从填写（Property / Config 踩过同一个坑）
  var sh = rsuSheet(ss);
  var lots = readRsuLots(sh);
  // 空表时不动 Stock：表刚建出来、还没填的时候，ASMIY 的股数是你手填的，不能清掉。
  // 在小程序里把归属表删光，由 saveRsu 负责归零
  if (!lots.length) return { symbol: RSU_SYM, vestedShares: 0, costBasis: 0, avgCost: 0,
                             pendingShares: 0, nextVest: null, lots: [] };
  var today = d2s(todaySv());
  convertEurLots(sh, lots, today);
  var vShares = 0, vCost = 0, pShares = 0, next = null;
  for (var i = 0; i < lots.length; i++) {
    if (lots[i].date <= today) {
      vShares += lots[i].shares;
      vCost += lots[i].shares * lots[i].price;
    } else {
      pShares += lots[i].shares;
      if (!next) next = { date: lots[i].date, shares: lots[i].shares };
    }
  }
  var avg = vShares > 0 ? Math.round(vCost / vShares * 10000) / 10000 : 0;
  syncRsuToStock(ss, vShares, avg);
  return {
    symbol: RSU_SYM,
    vestedShares: Math.round(vShares * 10000) / 10000,
    costBasis: Math.round(vCost * 100) / 100,
    avgCost: avg,
    pendingShares: Math.round(pShares * 10000) / 10000,
    nextVest: next,
    lots: lots
  };
}

// ==================== StockHistory（股票月度曲线）====================
// 表结构（沿用你已经建好的那张，请把标签页命名为 StockHistory）：
//   A:年月  B:月初account value  C:本月净入金  D:月末account value
//   E:本月投资收益  F:月收益率
//
// A 列允许出现「2022」这种非年月的汇总行 —— 记账起始日之前的历史可以
// 压成一行，图上作为起点。
//
// 记账起始日之后不需要你再手填：
//   本月净入金 = Ledger 里当月 Transfer · 券商 的合计
//   月末 value = 当前股票账户总值（含券商现金）
// 每次读取时只更新「当月」那一行，历史行一律不碰。
var SH_COL = { YM:1, START:2, NET:3, END:4, GAIN:5, RATE:6, AUTOC:7, AUTOD:8 };
// E、F 是 Sheet 公式（E = D − B − C，F = E ÷ (B + C)），改 B/C/D 任何一格自动重算，代码从不写这两列。
// B 是公式 = 上个月那行的 D。G、H 记的是代码上次自动写进 C、D 的值（隐藏列）：
// 格子里的数和它不一样，说明是你手改的，代码就不再覆盖；把格子清空就恢复自动。
var SH_HEAD = ["年月", "月初account value", "本月净入金", "月末account value",
               "本月投资收益", "月收益率", "自动·净入金（代码用）", "自动·月末（代码用）"];
function shGainF(r) { return "=D" + r + "-B" + r + "-C" + r; }
function shRateF(r) { return "=IF(B" + r + "+C" + r + "=0,0,E" + r + "/(B" + r + "+C" + r + "))"; }
// 格子是否仍由代码管：空着，或者和代码上次写的值一样
function shAuto(raw, auto) {
  if (raw === "" || raw == null) return true;
  if (auto === "" || auto == null) return false;
  return Math.abs((parseFloat(raw) || 0) - (parseFloat(auto) || 0)) < 0.005;
}

function stockHistSheet(ss) {
  var sh = ss.getSheetByName("StockHistory");
  if (!sh) {
    sh = ss.insertSheet("StockHistory");
    sh.getRange(1, 1, 1, SH_HEAD.length).setValues([SH_HEAD]);
    try { sh.hideColumns(SH_COL.AUTOC, 2); } catch (e) {}
  }
  return sh;
}

// 旧表（没有 G/H）升级一次。**格子里原本是公式的一律原样保留**，只改纯数值的格子：
//   · B～F 都没有公式的行：E、F 换成公式；B 和上月 D 相等的换成 =D上一行
//   · 任何一格带公式的行（你自己的历史，比如 D = B + C + E）整行不动 ——
//     V9.9 第一版不看公式，把 E 换成 D − B − C，和原来的 D 公式形成循环引用，整片 #REF!
//   · 当月、上月两行在 G/H 记下现在的 C/D，当作「代码写的」，之后你一改就认得出
function migrateStockHist(sh) {
  var head = sh.getRange(1, 1, 1, SH_HEAD.length).getValues()[0];
  if ((head[SH_COL.AUTOC - 1] || "").toString() === SH_HEAD[SH_COL.AUTOC - 1]) return;
  var rows = readStockHist(sh);
  var last = sh.getLastRow();
  if (last >= 2) {
    var rng = sh.getRange(2, 1, last - 1, SH_HEAD.length);
    var raw = rng.getValues(), fx = rng.getFormulas();
    var byRow = {}; rows.forEach(function (r, i) { byRow[r.row] = { r: r, prev: rows[i - 1] || null }; });
    var now = new Date(), cur = ymOf(now), pm = ymOf(new Date(now.getFullYear(), now.getMonth() - 1, 1));
    for (var i = 0; i < raw.length; i++) {
      var rowNo = i + 2, info = byRow[rowNo];
      if (!info) continue;
      var hasF = false;
      for (var c = SH_COL.START; c <= SH_COL.RATE; c++) if (fx[i][c - 1]) hasF = true;
      if (hasF) continue;                                     // 你的公式行：一格都不碰
      // B 换成 =D上一行，前提是上一行的 D 是纯数值。上一行的 D 若是公式（你原来的表：
      // 月末 D = 下一行的 B），再把 B 指回去就是循环引用 —— V9.10 漏了这一种
      var prevDF = info.prev ? fx[info.prev.row - 2][SH_COL.END - 1] : "x";
      if (!prevDF && Math.abs((parseFloat(raw[i][SH_COL.START - 1]) || 0) - info.prev.end) < 0.005)
        sh.getRange(rowNo, SH_COL.START, 1, 1).setValues([["=D" + info.prev.row]]);
      sh.getRange(rowNo, SH_COL.GAIN, 1, 2).setValues([[shGainF(rowNo), shRateF(rowNo)]]);
      if (info.r.ym === cur || info.r.ym === pm)
        sh.getRange(rowNo, SH_COL.AUTOC, 1, 2).setValues([[raw[i][SH_COL.NET - 1], raw[i][SH_COL.END - 1]]]);
    }
  }
  // 表头最后写：中途出错的话下次打开还会再试，不会留下半升级的表
  sh.getRange(1, 1, 1, SH_HEAD.length).setValues([SH_HEAD]);
  try { sh.hideColumns(SH_COL.AUTOC, 2); } catch (e) {}
}

function readStockHist(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  var v = sh.getRange(2, 1, last - 1, SH_HEAD.length).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    var ym = v[i][SH_COL.YM - 1];
    if (ym === "" || ym == null) continue;
    // 日期格的年月和纯文本都认；「2022」这种也原样保留
    if (Object.prototype.toString.call(ym) === "[object Date]") ym = ymOf(ym);
    else ym = ym.toString().trim();
    out.push({
      row: i + 2, ym: ym,
      start: parseFloat(v[i][SH_COL.START - 1]) || 0,
      net:   parseFloat(v[i][SH_COL.NET - 1])   || 0,
      end:   parseFloat(v[i][SH_COL.END - 1])   || 0,
      netRaw: v[i][SH_COL.NET - 1], endRaw: v[i][SH_COL.END - 1],
      autoC: v[i][SH_COL.AUTOC - 1], autoD: v[i][SH_COL.AUTOD - 1]
    });
  }
  out.sort(function (a, b) { return a.ym < b.ym ? -1 : a.ym > b.ym ? 1 : 0; });
  return out;
}

// 券商账户总值：各持仓 股数×现价，加上 Cash 行（金额借用 E 列）。
// 刻意剔除 RSU —— 曲线对照的是「你自己投进去多少」，而 RSU 没有投入，
// 算进去会凭空多出一截「收益」。而且历史那几年的数据来自 Webull 账户，
// 本来就不含 RSU，混进来两头对不上。
function stockAccountValue(stock) {
  var sum = 0;
  for (var i = 0; i < stock.length; i++) {
    var sym = (stock[i].symbol || "").toString().trim().toUpperCase();
    if (sym === RSU_SYM) continue;
    if (sym === "CASH" || sym === "现金") { sum += parseFloat(stock[i].price) || 0; continue; }
    sum += (parseFloat(stock[i].shares) || 0) * (parseFloat(stock[i].price) || 0);
  }
  return Math.round(sum * 100) / 100;
}

// 当月净入金 = Ledger 里当月「Transfer · 券商」的合计
function brokerInflow(lv, ym) {
  var sum = 0;
  for (var i = 1; i < lv.length; i++) {
    if (!lv[i][0]) continue;
    var cat = (lv[i][1] || "").toString().trim();
    // 净入金 = 转入券商 − 从券商转出。转出记作「Redeem · 券商」，
    // 不扣掉的话累计投入会虚高、曲线上的收益被低估。
    var sign = 0;
    if (cat.indexOf("券商") >= 0) {
      if (cat.indexOf("Transfer") === 0) sign = 1;
      else if (cat.indexOf("Redeem") === 0) sign = -1;
    }
    if (!sign) continue;
    var d = s2d(lv[i][0]); if (!d) continue;
    if (d2s(d).slice(0, 7) !== ym) continue;
    sum += sign * (parseFloat(lv[i][2]) || 0);
  }
  return Math.round(sum * 100) / 100;
}

// 当月：C（净入金，来自流水）和 D（此刻账户市值）自动更新；上月：只自动补 C
// （月底几天或事后补记的入金）。两者都只在格子仍由代码管的时候才写（见 shAuto）——
// 你手改过的 C、D 一律保留。E、F、B 是公式，跟着变。记账起始日之前的月份从不碰。
function syncStockHist(ss, lv, stock, bookStart) {
  var sh = stockHistSheet(ss);
  migrateStockHist(sh);
  var rows = readStockHist(sh);
  var now = new Date(), ym = ymOf(now);
  var pm = ymOf(new Date(now.getFullYear(), now.getMonth() - 1, 1));
  var bsYm = bookStart ? ymOf(bookStart) : null;
  var endVal = stockAccountValue(stock);
  var net = brokerInflow(lv, ym);

  var prev = null, cur = null;
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].ym < ym) prev = rows[i];
    if (rows[i].ym === ym) cur = rows[i];
  }
  function put(r, col, v) { sh.getRange(r.row, col, 1, 1).setValues([[v]]); }

  // 上月：补净入金
  if (prev && prev.ym === pm && bsYm && pm >= bsYm && shAuto(prev.netRaw, prev.autoC)) {
    var pnet = brokerInflow(lv, pm);
    if (pnet !== prev.net || prev.autoC === "") { put(prev, SH_COL.NET, pnet); put(prev, SH_COL.AUTOC, pnet); }
  }

  if (!cur) {
    var r = sh.getLastRow() + 1;
    // 上个月的 D 若是公式（可能指向这一行的 B），就写数值，不写 =D上一行，免得循环
    var prevDF = prev ? sh.getRange(prev.row, SH_COL.END, 1, 1).getFormulas()[0][0] : "";
    var b = prev ? (prevDF ? prev.end : "=D" + prev.row) : Math.round((endVal - net) * 100) / 100;
    sh.getRange(r, 1, 1, SH_HEAD.length).setValues([[ym, b, net, endVal, shGainF(r), shRateF(r), net, endVal]]);
    try {
      sh.getRange(r, SH_COL.START, 1, 4).setNumberFormat("$#,##0.00");
      sh.getRange(r, SH_COL.RATE).setNumberFormat("0.00%");
    } catch (e) {}
  } else {
    if (shAuto(cur.netRaw, cur.autoC) && (cur.net !== net || cur.autoC === "")) {
      put(cur, SH_COL.NET, net); put(cur, SH_COL.AUTOC, net);
    }
    if (shAuto(cur.endRaw, cur.autoD) && (cur.end !== endVal || cur.autoD === "")) {
      put(cur, SH_COL.END, endVal); put(cur, SH_COL.AUTOD, endVal);
    }
  }
  try { SpreadsheetApp.flush(); } catch (e) {}
  return readStockHist(sh);
}

// 下发给小程序：月末市值 + 累计投入（两条线之间的距离就是累计收益）
function stockHistOut(rows) {
  var cum = 0;
  return rows.map(function (r) {
    cum = Math.round((cum + r.net) * 100) / 100;
    return { ym: r.ym, value: r.end, invested: cum, net: r.net };
  });
}

// ==================== 通知（自动发生的事）====================
function noticeSheet(ss) {
  var sh = ss.getSheetByName("Notices");
  if (!sh) { sh = ss.insertSheet("Notices"); sh.getRange(1, 1, 1, 4).setValues([["id", "date", "text", "dismissed"]]); }
  return sh;
}
function addNotice(ss, text) {
  var sh = noticeSheet(ss);
  var last = sh.getLastRow();
  if (last > 1) {
    var ex = sh.getRange(2, 3, last - 1, 1).getValues();
    for (var i = 0; i < ex.length; i++) if ((ex[i][0] || "") === text) return;  // 同样的通知不重复
  }
  sh.appendRow(["nt_" + Utilities.getUuid().slice(0, 8), d2s(new Date()), text, ""]);
}
function readNotices(ss) {
  var sh = ss.getSheetByName("Notices");
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  var out = [];
  for (var i = 0; i < v.length; i++) {
    if (!v[i][0] || v[i][3]) continue;
    out.push({ id: v[i][0], date: v[i][1] ? d2s(s2d(v[i][1])) : "", text: v[i][2] });
  }
  return out;
}
function dismissNotice(ss, data) {
  var sh = ss.getSheetByName("Notices");
  if (!sh) return { status: "success" };
  var v = sh.getRange(2, 1, Math.max(0, sh.getLastRow() - 1), 1).getValues();
  for (var i = 0; i < v.length; i++) {
    if (v[i][0] === data.id) { sh.getRange(i + 2, 4).setValue("y"); break; }
  }
  return { status: "success", type: "dismissNotice", id: data.id };
}

// ==================== 每日定时任务（在编辑器里手动运行一次 installTriggers）====================
function dailyJob() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  runSavings(ss);
  runBonds(ss);
  safeRun(function () { return runHsa(ss); }, null);
}
function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "dailyJob") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("dailyJob").timeBased().atHour(3).everyDays(1).create();
  Logger.log("已安装每日 3 点自动计息任务");
}

// ==================== Stock ====================
function stockRowOf(sh, sym) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var col = sh.getRange(2, 1, last - 1, 1).getValues();      // 只读 A 列
  var target = (sym || "").toString().trim().toUpperCase();
  for (var i = 0; i < col.length; i++) {
    if ((col[i][0] || "").toString().trim().toUpperCase() === target) return i + 2;
  }
  return -1;
}

// 只改 C(股数) / D(成本)，绝不碰 E(GOOGLEFINANCE 公式)
function updateStock(ss, data) {
  var sh = ss.getSheetByName("Stock");
  var sym = (data.symbol || "").toString().trim();
  var row = stockRowOf(sh, sym);
  if (row < 0) return { status: "error", message: "not found: " + sym };
  sh.getRange(row, 3, 1, 2).setValues([[parseFloat(data.shares), parseFloat(data.cost)]]);
  return { status: "success", type: "updateStock", symbol: sym, row: row };
}

function addStock(ss, data) {
  var sh = ss.getSheetByName("Stock");
  var sym = (data.symbol || "").toString().trim();
  if (stockRowOf(sh, sym) > 0) return { status: "error", message: "already exists: " + sym };
  var newRow = sh.getLastRow() + 1;
  sh.getRange(newRow, 1, 1, 4).setValues([[sym, data.category || "",
                                           parseFloat(data.shares), parseFloat(data.cost)]]);
  sh.getRange(newRow, 5).setFormula('=GOOGLEFINANCE(A' + newRow + ',"price")');
  return { status: "success", type: "addStock", symbol: sym, row: newRow };
}

function deleteStock(ss, data) {
  var sh = ss.getSheetByName("Stock");
  var sym = (data.symbol || "").toString().trim();
  var row = stockRowOf(sh, sym);
  if (row < 0) return { status: "error", message: "not found: " + sym };
  sh.deleteRow(row);
  return { status: "success", type: "deleteStock", symbol: sym };
}

// 券商现金：存放在 Cash 行的 E 列
function updateCash(ss, data) {
  var sh = ss.getSheetByName("Stock");
  var row = stockRowOf(sh, "Cash");
  if (row < 0) {
    row = sh.getLastRow() + 1;
    sh.getRange(row, 1).setValue("Cash");
    sh.getRange(row, 2).setValue("Gold.coin.cash");
  }
  sh.getRange(row, 5).setValue(parseFloat(data.amount) || 0);
  return { status: "success", type: "updateCash", amount: parseFloat(data.amount) || 0 };
}

// ==================== 读取 ====================
function readAll() {
  var lock = LockService.getScriptLock();
  try { lock.waitLock(25000); } catch (e) {}
  try { return readAllInner(false); }
  finally { try { lock.releaseLock(); } catch (e) {} }
}

// 房贷还款流水：月供的利息行 / 还本行（key 以 mtg: 开头），以及所有「Transfer · 房贷」
function isMtgRow(cat, key) {
  return cat === "Transfer · 房贷" || String(key || "").indexOf("mtg:") === 0;
}

function readAllInner(force) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  // 这两张表在读路径里也要确保存在 —— 否则只打开小程序（纯读）永远不会
  // 建出来，用户在 Sheet 里看不到任何东西，也就无从填写。建表是幂等的。
  safeRun(function () { configSheet(ss); }, null);
  safeRun(function () { propertySheet(ss); }, null);

  // RSU 要在读 Stock 之前跑：它会把已归属股数写回 ASMIY 行，
  // 这样下面读出来的就是同步后的数，总额和界面一次就对
  var rsu = safeRun(function () { return runRsu(ss); }, null);

  // ---- Stock ----
  var sh = ss.getSheetByName("Stock");
  var sv = sh.getDataRange().getValues();
  var stock = [];
  for (var i = 1; i < sv.length; i++) {
    if (!sv[i][0]) continue;
    stock.push({ symbol: sv[i][0], category: sv[i][1],
                 shares: sv[i][2], cost: sv[i][3], price: sv[i][4] });
  }

  // ---- Ledger：当月汇总 + 近 70 天明细 + 每月总计 ----
  var expense = {};
  var ledger = [];
  var monthly = {};      // { "2026-08": {income, expense, transfer, payroll, bonus} }
  var allRows = [];      // 用于推算每个月末的流动现金
  var now = new Date(), ym = ymOf(now);
  var prev = new Date(now.getFullYear(), now.getMonth() - 1, 1), prevYm = ymOf(prev);
  // 明细窗口要盖过小程序 dueDates / bookFloor 的 60 天补记窗口，否则它查不到
  // 已经写过的 key，每次打开都会把旧的固定支出、工资重发一遍（服务器再逐条 skip）。
  var cutD = new Date(); cutD.setDate(cutD.getDate() - 70);
  var cutoff = d2s(cutD);
  var monthCats = {};    // { "2026-08": {Dining: 403.96, ...} }
  var mtgOld = [];
  var lg = ss.getSheetByName("Ledger");
  if (lg) {
    var lv = lg.getDataRange().getValues();

    for (var j = 1; j < lv.length; j++) {
      var d = lv[j][0];
      if (!d) continue;
      // 注意：Apps Script 中 d instanceof Date 不可靠，必须用 toString.call
      // 字符串一律走 s2d（本地午夜），和 sumLedgerSigned / sumSignedRows 保持同一套
      // 解析。原先用 new Date(字符串) 是按 UTC 解析，文本日期会在月份边界差一天。
      var dateObj = (Object.prototype.toString.call(d) === '[object Date]') ? d : s2d(d);
      if (!dateObj || isNaN(dateObj.getTime())) dateObj = new Date(d);   // 非 ISO 文本兜底
      if (isNaN(dateObj.getTime())) continue;

      var ds = Utilities.formatDate(dateObj, TZ, "yyyy-MM-dd");
      var rowYm = ds.slice(0, 7);
      var cat = (lv[j][1] || "UNCATEGORIZED").toString().trim();
      var amt = parseFloat(lv[j][2]) || 0;

      // 每月统计：收入 / 支出 / 投资转出 分开算
      var kind = catKind(cat);
      if (!monthly[rowYm]) monthly[rowYm] = { income: 0, expense: 0, transfer: 0, redeem: 0,
                                              payroll: 0, bonus: 0, hsaIn: 0, hsaOut: 0 };
      var M = monthly[rowYm];
      if (kind === "hsa") {
        // 独立成账：既不进收入也不进支出，更不碰流动现金
        if (hsaKind(cat) === "in") M.hsaIn += amt; else M.hsaOut += amt;
      } else if (kind === "income") {
        M.income += amt;
        if (cat.indexOf("Payroll") >= 0) M.payroll += amt;
        else if (cat.indexOf("Bonus") >= 0) M.bonus += amt;
      } else if (kind === "transfer") {
        M.transfer += amt;
      } else if (kind === "redeem") {
        M.redeem += amt;            // 本金回流：只影响现金，不进收入也不进支出
      } else {
        M.expense += amt;
        if (!monthCats[rowYm]) monthCats[rowYm] = {};
        var col = CATS.indexOf(cat) >= 0 ? cat : "未匹配";
        monthCats[rowYm][col] = (monthCats[rowYm][col] || 0) + amt;
        if (rowYm === ym) expense[cat] = (expense[cat] || 0) + amt;
      }
      allRows.push({ ds: ds, ym: rowYm, signed: catSign(cat) * amt });
      var rowObj = { row: j + 1, date: ds, category: cat, amount: amt,
                     note: (lv[j][3] || "").toString(), key: (lv[j][4] || "").toString() };
      if (rowYm === ym || rowYm === prevYm || ds >= cutoff) {
        ledger.push(rowObj);
      } else if (isMtgRow(cat, rowObj.key)) {
        mtgOld.push(rowObj);        // 窗口之外的房贷流水：只给「还款记录」用，和 ledger 不重叠
      }
    }
  }

  // 月末流动现金：从锚点起按日累加，锚点之前的月份留空（没有依据）
  var arows = readAnchorRows(ss);      // Anchor 整表只读这一次，下面全部复用
  var anchor = anchorLatest(arows);
  var monthEnd = {};
  if (anchor) {
    var ad = d2s(anchor.date);
    allRows.sort(function (a, b) { return a.ds < b.ds ? -1 : a.ds > b.ds ? 1 : 0; });
    var run = anchor.amount;
    var curYm2 = null;
    allRows.forEach(function (r) {
      if (r.ds < ad) return;
      if (curYm2 && r.ym !== curYm2) monthEnd[curYm2] = run;
      curYm2 = r.ym;
      run += r.signed;
      monthEnd[r.ym] = run;
    });
  }
  var cash = computeCash(ss, arows, lv);   // 复用已读的 Anchor 和 Ledger 原始数据
  var bs = anchorBookStart(arows);
  cash.bookStart = bs ? d2s(bs) : "";
  writeMonthly(ss, monthly, monthCats, monthEnd, !!force);

  // 明确告诉小程序：ledger 里这几个月的明细是完整的，可以据此重算总计
  var ledgerMonths = [ym, ymOf(prev)];
  var monthlyOut = {};
  Object.keys(monthly).forEach(function (k) {
    monthlyOut[k] = { income: r2(monthly[k].income), expense: r2(monthly[k].expense),
                      net: r2(monthly[k].income - monthly[k].expense),   // 净收入：不含转账与回流
                      transfer: r2(monthly[k].transfer), redeem: r2(monthly[k].redeem),
                      hsaIn: r2(monthly[k].hsaIn), hsaOut: r2(monthly[k].hsaOut),
                      endCash: (monthEnd[k] == null ? null : r2(monthEnd[k])) };
  });
  return { status: "success", stock: stock, expense: expense, ledger: ledger, mtgOld: mtgOld,
           monthly: monthlyOut, cash: cash, ledgerMonths: ledgerMonths,
           savings: safeRun(function () { return runSavings(ss); }, []),
           notices: safeRun(function () { return readNotices(ss); }, []),
           bond: safeRun(function () { return runBonds(ss, bs); }, []),
           hsa: safeRun(function () { return runHsa(ss, lv); }, null),
           config: safeRun(function () { return readConfig(ss); }, {}),
           rsu: rsu,
           stockHistory: safeRun(function () {
             return stockHistOut(syncStockHist(ss, lv, stock, bs));
           }, []),
           property: safeRun(function () {
             var p = readProperty(ss);
             if (p) p.balanceNow = writePropBalance(ss, p);
             return p;
           }, null),
           car: safeRun(function () { return runCar(ss); }, null),
           retire: readTab(ss, "Retire"),
           serverDate: Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd") };
}

// 把每月汇总写进 Ledger_monthly（内容没变就不写，避免每次打开都产生一次写操作）
function writeMonthly(ss, monthly, monthCats, monthEnd, force) {
  var sh = ss.getSheetByName("Ledger_monthly") || ss.getSheetByName("Ledger-monthly");
  if (!sh) sh = ss.insertSheet("Ledger_monthly");
  var head = ["年月", "收入", "支出", "净收入", "投资转出", "本金回流", "月末流动现金",
              "Payroll", "Bonus", "HSA 收入", "HSA 支出"].concat(CATS).concat(["未匹配"]);
  var rows = [head];
  Object.keys(monthly).sort().forEach(function (ym) {
    var m = monthly[ym];
    var c = monthCats[ym] || {};
    var r = [ym, r2(m.income), r2(m.expense), r2(m.income - m.expense),
             r2(m.transfer), r2(m.redeem),
             (monthEnd[ym] == null ? "" : r2(monthEnd[ym])),
             r2(m.payroll), r2(m.bonus), r2(m.hsaIn), r2(m.hsaOut)];
    CATS.forEach(function (k) { r.push(r2(c[k] || 0)); });
    r.push(r2(c["未匹配"] || 0));
    rows.push(r);
  });
  if (!force) {
    var cur = sh.getDataRange().getValues();
    if (JSON.stringify(cur) === JSON.stringify(rows)) return;
  }
  sh.clear();
  sh.getRange(1, 1, rows.length, head.length).setValues(rows);
}
function r2(n) { return Math.round((n || 0) * 100) / 100; }

function ymOf(d) { return Utilities.formatDate(d, TZ, "yyyy-MM"); }

// ==================== 月度支出汇总 ====================
// 把 Ledger 全部流水按年月汇总，写进 Monthly 表并返回 {"2026-08":4123.45, ...}
// 小程序据此按月扣现金，跨月不打开也不会漏扣。
// 通用读表：第一行当表头，返回对象数组。表不存在或为空时返回 []
function readTab(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) return [];
  var v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  var head = v[0].map(function (h) { return (h || "").toString().trim(); });
  var out = [];
  for (var i = 1; i < v.length; i++) {
    if (!v[i][0]) continue;
    var o = { row: i + 1 };
    for (var c = 0; c < head.length; c++) {
      if (!head[c]) continue;
      var cell = v[i][c];
      if (Object.prototype.toString.call(cell) === '[object Date]') {
        cell = Utilities.formatDate(cell, TZ, "yyyy-MM-dd");
      }
      o[head[c]] = cell;
    }
    out.push(o);
  }
  return out;
}

// ==================== 工具 ====================
// 单个模块出错不该拖垮整个 doGet（否则股票、支出会一起读不出来）
function safeRun(fn, fallback) {
  try { return fn(); }
  catch (e) { Logger.log("模块出错，已跳过: " + e.toString()); return fallback; }
}
// 把返回对象序列化成 JSON 响应。所有 doGet / doPost 出口都依赖它。
function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==================== 自检（在编辑器里手动运行一次）====================
function selfTest() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var r = readAll();
  Logger.log("Stock 行数: " + r.stock.length);
  Logger.log("当月类别: " + JSON.stringify(r.expense));
  Logger.log("可编辑流水: " + r.ledger.length + " 条");
  Logger.log("月度汇总: " + JSON.stringify(r.monthly));
  var sv = r.savings || [];
  Logger.log("Savings: " + sv.length + " 个账户");
  if (sv.length) {
    Logger.log("  首个账户字段: " + JSON.stringify(sv[0]));
    var need = ["id","name","type","balance","rate","lastPost","nextUpdate","maturity","status"];
    var miss = need.filter(function (k) { return !(k in sv[0]); });
    Logger.log(miss.length ? "  ❌ 缺少字段: " + miss.join(",") : "  ✅ 字段完整");
  }
  Logger.log("Bond/HSA/Retire: " + r.bond.length + "/" + r.hsa.length + "/" + r.retire.length);
}
