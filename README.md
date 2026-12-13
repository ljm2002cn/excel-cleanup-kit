# excel-cleanup-kit

**Three honest table-cleaning commands. No GUI, no cloud, no account.** — 三个表格清洗命令，本地跑，不改你的原表。

给谁用：经常从后台导出几张 Excel 或 CSV，然后手工对齐列、去重复、两本账对不上的卖家、运营、财务、小团队文员。三条命令解决三种最常见的活，跑完给你一个 xlsx（含数据页 + 说明页），原始文件一个字节都不动。

---

## 安装

只用标准库 + `openpyxl`（一个依赖）：

```bash
pip install openpyxl
git clone https://github.com/ljm2002cn/excel-cleanup-kit.git
cd excel-cleanup-kit
```

Python 3.8 以上。Windows / macOS / Linux 都一样。

---

## 用法一 · merge：多张表按表头对齐合并

场景：这个月导出了三张订单表，列名不完全一样、还多出一列备注，你要把它们并成一张。

```bash
python3 clean.py merge --in samples/merge/in --out /tmp/merged.xlsx
```

**真实输出（本仓库 `samples/` 跑的，不是"应该能跑"）：**

```
[merge] 文件 2 个 → 输入 6 行 → 输出 6 行 / 7 列
  - 第一批订单.csv: 3 行
  - 第二批订单.xlsx: 3 行
[merge] 写出 /tmp/merged.xlsx
```

生成的 xlsx 有两页：`合并总表`（表头取并集，最后加一列「来源文件」，方便回头抽查哪行来自哪张表）和 `合并说明`（文件数、输入行数、输出行数、表头并集都列出来）。

合并后顺手去重：

```bash
python3 clean.py merge --in samples/merge/in --out /tmp/merged.xlsx --dedupe-on 订单号
```

```
[merge] 按列去重删掉 1 行（键：订单号）
```

---

## 用法二 · dedupe：按指定列去重，输出重复明细

场景：同一批数据导了两次，里面混着重复；或者你只想按「订单号」判重，不看其它列。

```bash
python3 clean.py dedupe --in samples/dedupe/in/orders.csv --keys 订单号 --out /tmp/deduped.xlsx
```

**真实输出：**

```
[dedupe] 输入 7 行 → 输出 4 行，删掉重复 3 行（判重键：订单号）
[dedupe] 写出 /tmp/deduped.xlsx
```

输出三页：`去重后`、`重复明细`（每条被删的行 + 行号 + 它重复的是哪一行）、`去重说明`。

**判重前会先标准化键值**，所以下面这三种写法会被当成同一个订单号：

| 原始写法 | 标准化后 |
|---|---|
| `A1001` | `A1001` |
| ` A1001 `（前后带空格） | `A1001` |
| `Ａ1002`（全角） | `A1002` |
| `a1002`（小写） | `A1002` |

不给 `--keys` 就是全部列一起比。

---

## 用法三 · recon：两张表按 key 对账

场景：平台账单和后台订单对不上，你要知道具体差在哪几单。

```bash
python3 clean.py recon \
  --left  samples/recon/in/platform.xlsx \
  --right samples/recon/in/backend.xlsx \
  --key 订单号 --amount 金额 \
  --out /tmp/recon.xlsx
```

**真实输出：**

```
[recon] 左侧 5 个键 / 右侧 6 个键 → 差异表 7 行
[recon] 一致 2 · 金额不符 2 · 仅左侧 1 · 仅右侧 2
[recon] 写出 /tmp/recon.xlsx
```

差异表长这样（`samples/recon/expected/recon.xlsx` 里的真实内容）：

| 订单号 | 差异类型 | 左侧金额 | 右侧金额 | 差额(左-右) |
|---|---|---|---|---|
| A1001 | 金额不符 | 104.82 | 118.00 | -13.18 |
| A1002 | 一致 | 78.41 | 78.41 | 0.00 |
| A1003 | 仅左侧有 | 51.92 | — | — |
| A1004 | 仅右侧有 | — | 96.00 | — |
| A1005 | 金额不符 | 132.90 | 0.00 | 132.90 |
| A1007 | 一致 | 66.00 | 66.00 | 0.00 |
| A1008 | 仅右侧有 | — | 55.00 | — |

**口径是死的，写在汇总页里：**
- 差额一律「左侧 − 右侧」，负数=左侧少，正数=左侧多；
- 差额绝对值 ≤ `--tol`（默认 0.01）算一致，浮点误差不算差异；
- 一边没有的金额填「—」不填 0，填 0 会让「仅一边有」看起来像「金额不符」；
- 只标注差异，**不擅自改任何一方金额**。

---

## 金额/日期的清洗口径

脚本会顺手把金额列里这些写法清成数字：`¥1,299.00`、`860元`、`1 599`、`￥0.00`、`+86 13812345680` 里的非数字部分。清不动的不猜，原值保留在输出里。

**日期不自动推断**。`05/01/2026` 是 1 月 5 日还是 5 月 1 日，脚本不知道也不替你决定——这类歧义必须你自己确认。这是有意为之的取舍：宁可不动，也不猜错。

---

## 三条命令的共同点

| | 说明 |
|---|---|
| 原表不动 | 只读输入，输出到 `--out` 指定的新文件 |
| 有说明页 | 每个输出 xlsx 都带一页「说明」，写清做了什么、输入几行、输出几行 |
| 异常不静默丢 | 去重删掉的行、对账差异的行，全部单独列出来给你核对 |
| 无网络 | 不联网、不上传、不登录任何账号；你的数据不离开本机 |

---

## 不想跑脚本，想要成品报表

上面三件事我都接人工单，**¥9 单表清洗 / ¥28 多表合并 / ¥48 对账差异表**，当天交，交付件是 xlsx（数据页 + 处理规则 + 说明）：

**https://afdian.com/item/c5765deaf6af11f199da52540083324c**

样例数据全部自造、人名只留姓，非客户交付，可放心看：

- `samples/merge/expected/merged.xlsx`
- `samples/dedupe/expected/deduped.xlsx`
- `samples/recon/expected/recon.xlsx`

---

---

## 在线版（浏览器本地跑，不上传）

不想装 Python？这五个页面打开就能用，全部在你浏览器里本地算、文件不上传服务器：

| 工具 | 对准的问题 | 链接 |
|---|---|---|
| 在线合并多个 Excel 表 | 几张表列名不一样，要并成一张 | [merge/](https://ljm2002cn.github.io/excel-cleanup-kit/merge/) |
| Excel 去重且保持顺序 | 导重了，要按列去重但不打乱顺序 | [dedupe/](https://ljm2002cn.github.io/excel-cleanup-kit/dedupe/) |
| 两张表对账差异 | 平台账单和后台订单对不上 | [recon/](https://ljm2002cn.github.io/excel-cleanup-kit/recon/) |
| 批量清洗格式与空行 | 前后空格、全角半角、空行、金额格式 | [clean/](https://ljm2002cn.github.io/excel-cleanup-kit/clean/) |
| 身份证 / 手机号脱敏 | 名单要发出去，先打码 | [mask/](https://ljm2002cn.github.io/excel-cleanup-kit/mask/) |

每个页面都有入口回到 [工具箱首页](https://ljm2002cn.github.io/excel-cleanup-kit/)。

## License

MIT. 拿去改、拿去用，不用问我。
