---
name: kctb-direct-report
description: "全国地质勘查成果直报系统（kctb.cgs.gov.cn）填报自动化。当用户要把 Excel 里的年度/半年报数据批量填进直报系统、或排查该系统的接口与字段时使用。只保存草稿，绝不提交上报。"
---

# 全国地质勘查成果直报系统填报

把 Excel 模板里的数据批量写进 https://kctb.cgs.gov.cn 的附表，**只保存草稿**，提交上报必须人工在系统里点。

## 铁律

1. **绝不调用 `/flowpath/tjsb`**。那是「提交上报」，提交后数据锁定、要上级退回才能改。脚本里没有这个接口，也不要加。
2. **先 dry-run 再加 --apply**。默认 dry-run 只校验不写库，输出参数个数和矩阵行号供核对。
3. **写入前往返核对一次**：`save --apply` 之后立刻 `list` 回读，确认项目名、条数、状态。
4. **试写用可识别的名字**（如「验证用项目」），确认后 `delete --yes` 清掉，别留在生产库里。
5. **凭证不落盘**：账号密码走 `KCTB_USER` / `KCTB_PASSWORD` 环境变量，不要写进任何文件或命令历史。

## 快速上手

```bash
pip install requests lxml openpyxl

# 1. 登录（验证码需人工输入；也可用 --ocr 传一个识别命令）
KCTB_USER=<账号> KCTB_PASSWORD=<密码> python3 scripts/kctb.py login

# 2. 看本期哪些表开放（bbstatus 0/1/2 才可填）
KCTB_DWCODE=<单位码> python3 scripts/kctb.py sheets --year 2026 --tbtype 1

# 3. 先校验，再写入
KCTB_DWCODE=<单位码> python3 scripts/kctb.py save 1 --xlsx 模板.xlsx --year 2026 --tbtype 1
KCTB_DWCODE=<单位码> python3 scripts/kctb.py save 1 --xlsx 模板.xlsx --year 2026 --tbtype 1 --apply

# 4. 回读；试写记录用完即删
KCTB_DWCODE=<单位码> python3 scripts/kctb.py list 1 --year 2026 --tbtype 1
KCTB_DWCODE=<单位码> python3 scripts/kctb.py delete 1 --year 2026 --tbtype 1 --record <id> --yes
```

`--tbtype`：`0` 半年报 / `1` 年报 / `2` 一季报 / `3` 三季报。

## 表与模块

| 附表 | 模块 | 结构 | 关键约束 |
|---|---|---|---|
| 1 基础地质调查 | `/jcdzdc` | 项目 + 资金 + 31 行矩阵 | 资金指向必须落在有数据的那一行 |
| 1-1 基础地质附表 | `/jcdzfb` | 单行项目 | 最简单；**CLI 未接入保存**，模板已备好 |
| 2 矿产勘查资金 | `/tb02` | 项目 + 9 类投资主体 + 两套矿种行 + 附件 | 附件触发条件脚本不处理，需手工上传 |
| 6 水工环 | `/sgh` | 项目 + 资金 + 15 行矩阵 | 坐标 ≥4 点且首尾闭合；面积非负整数；图幅号不能空 |
| 7 自然资源综合调查 | `/zrzydc` | 单行项目 | 无矩阵无坐标 |
| 9 境外矿产 | `/jwkczykc` | 项目 + 国家字典 + 两套矿种行 | 部分期次保存接口返回 500（服务端问题） |
| 10 地质资料信息 | `/dzzlxxgl` | 单位级单条 | 不能全空；删除会把状态重置为 0 |

附表 3/4/5 由系统按附表 2/9 自动派生，没有填报入口。

## 最容易踩的坑

- **同名字段按 DOM 位置对齐**：矩阵表 31 行（或 15 行）的 `gzxlcode/bnwctfs/...` 在表单里重名，服务端按顺序解析。脚本按 DOM 顺序生成参数并给未填行传空串占位——**不要改成只提交非空行**，会整行错位。
- **资金全 0** 时前端需要确认，等价于置 `sfzjtr=1`，脚本已处理。
- **响应编码混用**：保存返回纯文本，可能是 GBK 也可能是 UTF-8，解码要先 UTF-8 后 GBK。
- **会话约 30 分钟**过期，批量大时按批重新登录。
- **登录验证码**是硬门槛，字符带干扰线，OCR 成功率不高，失败重试即可（错码不消耗密码次数）。

## 文件

- `scripts/kctb.py` — CLI 主程序
- `scripts/build_template.py` — 重新生成 Excel 模板
- `templates/kctb_填报模板.xlsx` — 7 张可填表 + 矿种明细 + 字典页 + 列映射，含示例行
- `dicts/` — 码表（省市区在用到时实时查询）
- `references/` — 接口清单、字段映射、校验规则
