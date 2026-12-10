# 全国地质勘查成果直报系统 · 填报工具

把 Excel 里的年报/半年报数据批量填进 [全国地质勘查成果直报系统](https://kctb.cgs.gov.cn)，省掉逐张附表逐条录入的重复劳动。

**只保存草稿，不提交上报。**「提交」这一步必须由人在系统里点，提交后数据锁定、需上级退回才能改。

同时提供一个 Claude Code / 智能体技能包（`SKILL.md`）：把模板丢给智能体，它自己按字段映射填好、dry-run 校验、再问你要不要写入。

## 为什么做这个

这套系统是若依（RuoYi）后台，全部是 Ajax 表单提交，没有对外文档。每张附表的字段、矩阵行序、校验规则、码表都得从页面里一个个扒出来。本项目把这些摸清后固化成了：

- 一份带下拉校验和示例的 Excel 模板（7 张可填附表 + 矿种明细）
- 一个能读模板、按表单 DOM 顺序对齐、直接调保存接口的 CLI
- 一份字段映射与接口清单，方便二次开发

## 安装

```bash
git clone <this repo> kctb-direct-report
cd kctb-direct-report
pip install requests lxml openpyxl
```

Python 3.8+，Windows / macOS 均可。

## 使用

### 1. 登录

系统登录要图形验证码。两种方式：

```bash
# 人工输入
KCTB_USER=你的账号 KCTB_PASSWORD=你的密码 python3 scripts/kctb.py login

# 或用 OCR 命令（参数为验证码图片路径，stdout 输出验证码）
python3 scripts/kctb.py login --ocr /path/to/your/ocr
```

会话存在 `cache/cookie.json`，约 30 分钟过期。

macOS 可以用系统自带的 Vision 做验证码识别（成功率一般，脚本会自动重试）：

```swift
// ocr.swift -> swiftc -O ocr.swift -o ocr
import Foundation, Vision, AppKit
let img = NSImage(contentsOfFile: CommandLine.arguments[1])!
var rect = NSRect(origin: .zero, size: img.size)
let cg = img.cgImage(forProposedRect: &rect, context: nil, hints: nil)!
let req = VNRecognizeTextRequest()
req.recognitionLanguages = ["en-US"]
try VNImageRequestHandler(cgImage: cg).perform([req])
print((req.results ?? []).compactMap { $0.topCandidates(1).first?.string }.joined())
```

### 2. 看哪些表开放

```bash
KCTB_DWCODE=你的单位码 python3 scripts/kctb.py sheets --year 2026 --tbtype 1
```

`--tbtype`：`0` 半年报、`1` 年报、`2` 一季报、`3` 三季报。状态 `bbstatus` 为 `0/1/2` 才可填。

### 3. 填模板

打开 `templates/kctb_填报模板.xlsx`：

- 每张表的**第 3 行是浅黄色示例**，照着改；导入时会自动跳过【示例】行
- 表头带 `*` 的是必填，灰底批注写着格式要求
- 省份、资金类别、矿种、国家等列有下拉校验
- 「说明」页有完整填写规则，「列映射」页列出每列对应的系统字段名

### 4. 导入

```bash
# 先 dry-run，只校验不写库，输出参数个数和矩阵行号
python3 scripts/kctb.py save 1 --xlsx 我的数据.xlsx --year 2026 --tbtype 1

# 确认无误再加 --apply
python3 scripts/kctb.py save 1 --xlsx 我的数据.xlsx --year 2026 --tbtype 1 --apply

# 回读核对
python3 scripts/kctb.py list 1 --year 2026 --tbtype 1
```

`save` 后面跟表号：`1`、`2`、`6`、`7`、`9`、`10`、`11`（11 就是附表 1-1）。批量失败后用 `--project "项目名"` 单条重跑。

### 5. 出错了要回滚

```bash
python3 scripts/kctb.py delete 1 --year 2026 --tbtype 1 --record <记录ID> --yes
```

`list` 会打印每条的记录 ID。

## 表格支持情况

| 附表 | 导入 | 说明 |
|---|---|---|
| 1 基础地质调查 | ✅ | 项目 + 31 行工作类别矩阵 |
| 1-1 基础地质附表 | ✅ | 单行项目；表号用 `11` |
| 2 矿产勘查资金 | ✅ | 9 类投资主体 + 两套矿种行；**附件需手工上传** |
| 6 水工环 | ✅ | 15 行矩阵 + 4 点闭合坐标 |
| 7 自然资源综合调查 | ✅ | 无矩阵 |
| 9 境外矿产 | ✅ | 两套矿种行；**部分期次保存接口返回 500（服务端问题）** |
| 10 地质资料信息 | ✅ | 单位级单条 |
| 3 / 4 / 5 | — | 系统按 2/9 派生，无填报入口 |

各自验证过的参数规模：附表1 281 个、附表6 147 个、附表7 24 个、附表10 37 个、附表2 105 个、附表9 52 个。

## 已知问题

- **同名项目被静默去重**：同一项目名第二次提交仍返回「保存成功」，但库里不新增。`--apply` 后会回读条数并告警，发现少的先查 Excel 是否完全重名。
- **负责人姓名/手机不落库**：附表 1-1、7 提交后回读为空，历史年度同样为空，属服务端未持久化，需人工在页面维护。
- **区县字典陈旧**：绍兴缺「柯桥区」、舟山缺「高新区」、北京无「市辖区」。附表 7、1-1 遇缺失会告警并留空继续；附表 1、6 因该字段必填会报错。
- **老式 TLS**：站点需 legacy 重协商，Python 3.10+/OpenSSL 3 下默认失败。脚本已自动挂适配器，站点升级后设 `KCTB_LEGACY_TLS=0` 关闭。
- **附表9 保存接口偶发 500**：2026 年 12 月实测，该接口对任何载荷（包括浏览器原生序列化）都返回 500，多个期次复现。判断为服务端问题，非本工具缺陷。详见 `references/接口清单.md`。
- **附件**：附表2 在「本年完成阶段性勘查矿产地」或「重要成果项目」为「是」时必须上传 .doc/.docx 附件，脚本暂不处理，会直接报错让你先在系统里传。
- **验证码**：无 OCR 时需人工输入，批量大时要多次交互。
- **码表时效**：`dicts/` 是某一时点的导出，系统增删码值后请重新抓取：`python3 scripts/kctb.py refresh-dicts`。
- **会话约 30 分钟**过期，过期后脚本会提示「会话已过期，请重新运行 login」，不再抛堆栈。
- **删除结果不可信**：服务端有时返回乱码或 500，务必用 `list` 回读确认。

## 作为智能体技能使用

把本仓库放到技能目录即可：

```bash
cp -r kctb-direct-report ~/.claude/skills/kctb-direct-report
```

之后对智能体说「把这份 Excel 填进直报系统」，它会读 `SKILL.md` 按流程走。

## 合规与免责

- 本工具是对**你自己有权限的系统**做数据录入，只保存草稿、不触发上报。
- 使用前请确认符合你单位与该系统的管理规定；批量填报的数据准确性由填写人负责。
- 项目不含任何账号、密码、单位码或个人联系方式；请勿在 issue 中粘贴生产数据。
- 抓到的是页面里的公开字段与码表，随系统升级可能失效。

## 许可

MIT，见 [LICENSE](LICENSE)。
