---
name: kctb-direct-report
description: "全国地质勘查成果直报系统（kctb.cgs.gov.cn）填报自动化。当用户要把 Excel 里的年报/半年报数据批量填进直报系统、或排查该系统的接口与字段时使用。只保存草稿，绝不提交上报。触发词：直报系统、成果直报、kctb、附表填报、年报填报、批量填报。"
---

# 全国地质勘查成果直报系统填报

把 Excel 模板里的数据批量写进 https://kctb.cgs.gov.cn 的附表，**只保存草稿**，提交上报必须人工在系统里点。

## 铁律

🔴 **1. 绝不调用 `/flowpath/tjsb`**。那是「提交上报」，提交后数据锁定、要上级退回才能改。脚本里没有这个接口，也不要加。

🔴 **2. 先 dry-run，再 `--apply`**。默认 dry-run 只校验不写库，输出参数个数和矩阵行号。看到 `dry-run 通过` 才能加 `--apply`。

🔴 **3. 试写用可识别的名字**（如「验证用项目」），确认后 `delete --record <id> --yes` 清掉，别留在生产库里。

🔴 **4. 凭证不落盘**：账号密码走 `KCTB_USER` / `KCTB_PASSWORD` 环境变量，不要写进任何文件。

## 快速上手

```bash
pip install requests lxml openpyxl

# 1. 登录（验证码需人工输入；或 --ocr 传一个识别命令）
KCTB_USER=<账号> KCTB_PASSWORD=<密码> python3 scripts/kctb.py login

# 2. 看本期哪些表开放（bbstatus 0/1/2 才可填）
KCTB_DWCODE=<单位码> python3 scripts/kctb.py sheets --year 2026 --tbtype 1

# 3. 先校验，再写入
KCTB_DWCODE=<单位码> python3 scripts/kctb.py save 7 --xlsx 模板.xlsx --year 2026 --tbtype 1
KCTB_DWCODE=<单位码> python3 scripts/kctb.py save 7 --xlsx 模板.xlsx --year 2026 --tbtype 1 --apply

# 4. 回读；试写记录用完即删
KCTB_DWCODE=<单位码> python3 scripts/kctb.py list 7 --year 2026 --tbtype 1
KCTB_DWCODE=<单位码> python3 scripts/kctb.py delete 7 --year 2026 --tbtype 1 --record <id> --yes
```

`--tbtype`：`0` 半年报 / `1` 年报 / `2` 一季报 / `3` 三季报。
`--project "<项目名>"` 只处理指定的一条，批量失败后用它单条重跑。

## 表与模块

| 附表 | `save` 表号 | 模块 | 结构 | 关键约束 |
|---|---|---|---|---|
| 1 基础地质调查 | `1` | `/jcdzdc` | 项目 + 资金 + 31 行矩阵 | 资金指向必须落在有数据的那一行 |
| 1-1 基础地质附表 | `11` | `/jcdzfb` | 单行项目 | 资金大类只能 08/09/11 |
| 2 矿产勘查资金 | `2` | `/tb02` | 项目 + 9 类投资主体 + 两套矿种行 + 附件 | 附件脚本不处理，需手工上传 |
| 6 水工环 | `6` | `/sgh` | 项目 + 资金 + 15 行矩阵 | 坐标 ≥4 点且首尾闭合；面积非负整数；图幅号不能空 |
| 7 自然资源综合调查 | `7` | `/zrzydc` | 单行项目 | 无矩阵无坐标 |
| 9 境外矿产 | `9` | `/jwkczykc` | 项目 + 国家字典 + 两套矿种行 | 部分期次保存接口返回 500（服务端问题） |
| 10 地质资料信息 | `10` | `/dzzlxxgl` | 单位级单条 | 不能全空；删除会把状态重置为 0 |

附表 3/4/5 由系统按 2/9 派生，没有填报入口。

## 失败模式：看到 X 就做 Y

| 现象 | 原因 | 处理 |
|---|---|---|
| 一启动就 `SSLError: UNSAFE_LEGACY_RENEGOTIATION_DISABLED` | 站点是老 TLS 栈，Python 3.10+/OpenSSL 3 默认禁用 | 脚本已默认挂 legacy 适配器；站点升级后设 `KCTB_LEGACY_TLS=0` 关闭 |
| 登录成功但下一个命令报「会话已过期」 | 会话约 30 分钟，过期返回登录页 HTML | 重新 `login`，批量大时按批分段 |
| `FileNotFoundError: .../cache/cookie.json` | 新装没有 cache 目录 | `save_session` 已自动建目录 |
| 批量导入只有第一条成功，其余「保存失败」 | 单行表（7、11）的隐藏主键每次新取表单才有效 | 脚本已改为每个项目重取表单 |
| 保存全报成功，但 `list` 条数少于提交数 | **同名项目被系统静默去重** | 脚本会自动比对并告警；先查 Excel 是否完全重名 |
| 删除返回 `????` 或 500 | 服务端编码/参数名问题；附表 7 参数名是 `zrzyid` 不是 `ids` | 脚本已按表声明参数名；**删除结果只信 list 回读** |
| `list` 显示 200 条但实际更多 | 旧版固定 pageSize=200 | 已改 1000 并取接口 `total` |
| 管道/日志里中文乱码 | Windows 非终端按 cp936 编码 | 脚本已在非 tty 时切 UTF-8 |
| 附表 9 保存 500 | 服务端问题，与载荷无关 | 见 `references/已知问题.md`，只能手工填 |

## 三个系统侧陷阱（工具无法解决）

1. **重名静默去重**：同一项目名第二次提交，接口仍返回「保存成功」但不新增记录。批量前先查重，保存后核对 `list` 的 `total`。
2. **负责人不落库**：附表 1-1、7 提交的 `fzrxm`/`fzrdh` 保存后回读为空，历史年度记录同样为空——服务端未持久化，需人工在页面维护。
3. **区县字典陈旧**：绍兴只有「绍兴县/上虞市」，舟山没有「高新区」，北京给的是各区。附表 7、1-1 遇缺失只告警留空继续；附表 1、6 要求严格（该字段必填），会报错。

## 环境与兼容

- **验证码**是硬门槛，字符带干扰线和重影。`--ocr` 接任意能输出验证码的命令；Windows 可用 `Windows.Media.Ocr`，失败换图重试，实测第 8 张通过。
- 响应编码混用：保存返回纯文本可能是 GBK 或 UTF-8，解码先 UTF-8 后 GBK。
- 矩阵/矿种行靠** DOM 顺序**对齐，未填行必须传空串占位——不要改动成「只提交非空行」。

## 文件

- `references/接口清单.md` — 鉴权、各表端点、状态字段
- `references/字段映射.md` — 每个字段的中文名、类型、取值
- `references/枚举对照.md` — 码值对照（类别/阶段/规模/币种等）
- `references/已知问题.md` — 附表 9 保存 500 的排查记录
- `scripts/kctb.py` — CLI 主程序
- `scripts/build_template.py` — 重新生成 Excel 模板
- `templates/kctb_填报模板.xlsx` — 7 张表 + 矿种明细 + 字典页 + 列映射
- `dicts/` — 码表，`refresh-dicts` 可重抓
