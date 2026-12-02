# 订单报告快速生成工具

一个 Windows 桌面小工具：把**订单详情文本**和**订单备注**粘贴进来，自动解析 7 个关键字段，
按测试报告模板生成 Excel（首次生成 / 版本更新两种模式）。

> 当前版本：**V1.0**（2026-11-27）  
> 仓库里的模板是**空白模板**，不含任何客户数据；实际使用时请替换成你们自己的测试报告模板。

![界面截图](docs/screenshot.png)

## 功能

- 从订单详情文本中解析：生产单编号、客户编号、产品型号、硬件版本、MPU 文件名、EPU 文件名、型号功能号
- 支持从剪贴板粘贴，也支持拖放 Excel 模板
- 两种生成模式：
  - **模式 1（首次生成）**：起始/结束/测试日期都填当天，不改版本区
  - **模式 2（版本更新）**：在 V1.0 下方插入新版本行，版本号顺延，起始日期保持
- 订单备注按行写入「测试详情」sheet 的「功能模块」列，保留模板边框/换行/行高
- 解析结果可手工修正；生成前校验 7 个字段非空
- 生成完成后可直接打开文件或文件夹

## 技术栈

| 层 | 说明 |
|---|---|
| UI | PySide6（Qt Widgets） |
| Excel | openpyxl（读写、合并单元格、样式） |
| 解析 | 正则 + 规则集（默认 `default`） |
| 打包 | PyInstaller（`_build/build.py`） |
| 运行环境 | Python 3.10+（开发环境 3.12） |

## 目录结构

```
main.py                     程序入口
app/
  core/                     数据模型、校验、工作流、输出文件名
  parser/                   文本解析、规则集、规则注册中心
  excel/                    模板处理、Excel 写入、样式工具
  ui/                       PySide6 主窗口
  utils/                    日志、文件打开
_build/
  build.py                  PyInstaller 打包脚本
  build.bat                 Windows 双击打包
  make_blank_template.py    生成空白模板（维护用）
resources/icons/            应用图标
测试报告模板.xlsx            空白模板（无客户数据）
requirements.txt
```

## 快速开始

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

启动后：

1. 程序会自动加载根目录的 `测试报告模板.xlsx`；也可以点「打开模板」换成自己的模板
2. 左边粘贴**订单详情文本**，点「解析」；右边粘贴**订单备注文本**
3. 检查/修正「解析结果」里的 7 个字段
4. 选择「模式 1」或「模式 2」，点「生成报告」，选择保存位置
5. 生成完成后点「打开文件」或「打开文件夹」

## 模板要求

模板必须是 `.xlsx`（虽然文件选择框也显示 `.xls`，但代码目前只支持 `.xlsx`），并包含：

- 工作表 `测试报告`
- 工作表 `测试详情`，其中有一列表头为 `功能模块`
- `测试报告` 中至少包含这些合并区域：
  `A1:L1`、`C3:C4`、`F2:L2`、`E3:G3`、`E4:G4`、`H3:I4`
- C 列有一个值为 `V1.0` 的版本行

`测试报告模板.xlsx` 是一个满足上述要求的最小空白模板，可直接用来试用。
正式使用时把它替换成公司的报告模板即可（模板结构要一致）。

> 模式 2 建议用**已经生成过的真实报告**作为模板（F2 里已有真实起始日期），
> 不要拿空白模板直接跑模式 2，否则起始日期会保留 `YYYY/MM/DD` 占位符。

## 解析规则

默认规则集是 `default`，见 `app/parser/rule_sets_default.py`。

新增产品/项目时，按 `RuleSet` / `ParseRule` 增加一个规则集，并注册到
`RuleSetRegistry` 即可；不需要改 UI 和 Excel 写入逻辑。

```bash
python main.py --list-rules
```

> 已知问题：`--list-rules` 目前只打印标题、不显示规则集（懒加载时注册表还是空的）；
> 直接运行 GUI 不受影响。修复方式是在该分支先 `import app.parser.text_parser`。

## 打包

```bash
pip install -r requirements.txt pyinstaller
python _build/build.py
```

输出在 `release/订单报告快速生成工具/`。

> `_build_spec/` 是 PyInstaller 生成的中间文件，里面可能有本机绝对路径，
> 已在 `.gitignore` 中排除；不要提交。

## 已知限制

- 内置规则集只有默认规则集，其他产品需要自行补规则
- 模板结构强耦合（sheet 名、合并区域、单元格位置），换模板需要保持结构
- 没有自动化测试和 CI；`_build/` 只有打包脚本
- 日志默认 DEBUG 级写入 `logs/app.log`，会包含订单号/客户号/文件名等业务信息；
  生产使用建议脱敏、关闭 DEBUG 或定期清理
- PyInstaller 包约 150 MB，未做代码签名，Windows 可能提示未知发布者
- 模式 2 依赖模板中已有的真实起始日期，空白模板下会保留占位符

## 数据与隐私

仓库中**不包含**：

- 原项目的 `release/`、`_build_work/` 构建产物
- `logs/` 运行日志
- 带客户信息的测试报告 xlsx
- 任何账号、token、密钥

请不要把真实客户订单、测试报告、日志提交到公开仓库；`.gitignore` 已默认忽略
`logs/`、`release/`、`_build_work/`、`_build_spec/`、`*.xlsx`（空白模板除外）。

## License

未声明 License。默认保留所有权利；如需开源协议，请仓库维护者补充。
