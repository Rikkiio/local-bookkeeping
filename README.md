# Local Bookkeeping · 本地记账助手

[![Windows · Python 3.12 自动测试](https://github.com/Rikkiio/local-bookkeeping/actions/workflows/tests.yml/badge.svg?branch=main&event=push)](https://github.com/Rikkiio/local-bookkeeping/actions/workflows/tests.yml)

把银行流水、平台订单和单据整理成日记账导入表、凭证草稿和人工复核清单。面向中文 Excel、PDF 和拍照单据，支持在本机调用视觉模型。当前是可复现实验的 Python 原型，输出需要人工核对。

**公开演示仅使用虚构数据。** 下图节选自 [demo.py](demo.py) 生成的表格，金额单位为元。可直接[运行演示](#快速运行)查看完整文件。

## 一笔付款为什么要拆成三行？

公司向三家卖家合并付款，支付平台只记一笔 320 元。日记账需要分别列出收款人。程序从付款时间前后十分钟内的未占用订单中筛选组合，以分为单位核对总额，按卖家汇总并检查拆分后的余额。

支付宝账户的期初余额为 1,000 元。

| 付款 | 候选订单 | 程序处理 | 付款后余额 |
| --- | --- | --- | ---: |
| 09:00 · 320 元 | 甲 120、乙 150、丙 50 | 写入三行 | 680 元 |
| 11:00 · 100 元 | 甲 60、乙 40、丙 60 | 甲和丙都有可能，列出暂定组合并提示复核 | 580 元 |
| 15:00 · 80 元 | 丙 30 | 保留整笔，提示补查订单 | 500 元 |

### 日记账导入表

第 2 至 4 行来自同一笔 320 元付款。三行支出合计 320 元，余额从 1,000 元降到 680 元。底色标出了每笔待确认付款的起始行。

![支付宝日记账中，三笔付款拆成六行，期末余额为 500 元，第 5、7 行是待确认付款的起始行](docs/ledger.svg)

### 余额对上了，为什么还要复核？

第 5 行开始的 100 元付款有两种拆法。乙的 40 元可以确定，另外 60 元可能付给甲，也可能付给丙。第 7 行的 80 元付款只找到一张 30 元订单，程序保留整笔金额，留待补查。

![支付宝待确认表列出第 5 行的两种卖家组合和第 7 行缺少足额订单的原因](docs/review.svg)

### 银行流水

另一个示例从银行对账单 PDF 读取四笔交易。最后一笔收款恰好为 12,345 元，触发了演示配置中的保证金复核规则。是否属于保证金，仍需核对原始单据。

![银行流水解析结果，最后一笔 12,345 元收款触发复核，账户余额为 25,662.50 元](docs/bank.svg)

部门、明细科目编号及保证金提示金额均为虚构配置。使用自己的数据前，请先在本地适配这些规则。

## 快速运行

开发和验证环境为 Windows、Python 3.12。安装依赖后可离线运行演示，无需准备账单、显卡、Ollama 或模型。下载并解压源码，进入项目目录，在 PowerShell 中执行以下命令。

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -E -X utf8 demo.py
```

配置好环境后也可双击 `demo.cmd`。每次运行都会在 `演示运行/<时间>/` 生成独立的源码副本和虚构输入，调用月度入口，再核对金额、余额和待确认行。

- 查看 `data/raw/batch2/阿里平台/示例订单明细.xlsx` 中的七笔订单。
- 对照 `out/亿企导入_支付宝_2026-12.xlsx` 和 `out/亿企导入_支付宝_待确认_2026-12.xlsx`。三笔付款对应六行导入记录，其中两笔付款需复核。
- 打开 `out/抽查表_2026-12.xlsx` 查看复核入口。完整执行记录保存在本次演示目录下的 `运行记录.txt`。

模拟数据用于验证处理逻辑，不能据此估算新企业的记账准确率。本例不含照片和当月会计序时簿，因此不会执行照片识别或事后对账。

## 月度流程

| 环节 | 主要模块 | 作用 |
| --- | --- | --- |
| 收件与解析 | [intake](src/intake.py)、[parse](src/parse.py) | 识别表格和 PDF，按月份归档，检查余额连续性 |
| 识别单据 | [vision_ocr](src/vision_ocr.py)、[delivery_ocr](src/delivery_ocr.py) | 可选的本地图片识别，核对明细、大小写合计和单价 |
| 关联交易 | [ali](src/ali.py)、[link](src/link.py)、[meituan](src/meituan.py) | 关联平台付款、订单和供应商，提示金额或候选歧义 |
| 生成草稿 | [yiqi_export](src/yiqi_export.py)、[alipay_import](src/alipay_import.py) | 生成七列日记账导入表，另按资料情况生成费用、入库和收入草稿 |
| 复核和归档 | [bundle](src/bundle.py)、[spotcheck](src/spotcheck.py)、[reconcile](src/reconcile.py) | 整理附件、抽查未标记记录，取得会计序时簿后对比差异 |

上下游系统的导出格式、会计科目和摘要习惯各不相同。请先在独立的测试目录中用虚构资料适配规则。可参考 [样例生成代码](demo.py) 和 [表格及银行 PDF 构造器](tests/repro/a1/bank_case.py)。

1. 在 `data/raw/` 下准备 `会计科目表.xlsx` 和 `往来单位名单.xls`。示例采用 XML Spreadsheet 格式的名单和特定排版的银行对账单。需要提供目标月份的银行流水。
2. 如需测试本企业名称匹配，可在本机设置环境变量 `BOOKKEEPING_COMPANY`。默认名称为虚构企业。科目、供应商别名和特殊业务规则仍需自行适配。
3. 在测试项目根目录运行月度命令。输入可以是资料文件、文件夹或 ZIP，请仅使用来源可信的资料。

```powershell
.\.venv\Scripts\python.exe -E -X utf8 run_month.py 2026-12 "当月资料.zip" --no-vision
```

先阅读 `out/运行提示_2026-12.txt` 和待确认表。程序写入本地文件，不连接正式账套。重跑会归档旧结果，请对输入和历史结果另行备份。

### 可选的本地视觉识别

先准备本机 Ollama 和 `qwen3-vl:4b`。确认本地模型可用后去掉 `--no-vision`。模型接口限定在本机 `127.0.0.1:11434`。若本机服务尚未启动，程序会尝试通过 PATH 中的 Ollama 启动，运行结束时仅关闭自己启动的进程。模型权重与第三方软件不随仓库发布。

## 测试与数据保护

提交到 `main` 或向其发起拉取请求时，[GitHub Actions](.github/workflows/tests.yml) 会在 Windows 和 Python 3.12 上运行回归测试、执行虚构数据演示并核对上面的三张预览图。在本地运行以下命令可执行测试、重新生成预览图并查看差异。

```powershell
.\.venv\Scripts\python.exe -E -X utf8 tests/run_all.py
.\.venv\Scripts\python.exe -E -X utf8 docs/previews.py
git diff -- docs/bank.svg docs/ledger.svg docs/review.svg
```

测试使用虚构样例。请勿提交原始输入、运行输出、单据截图、模型日志或本地配置。即使文件名不含公司名称，工作表、PDF 元数据和异常信息也可能包含业务数据。提交问题和修改前请阅读[贡献说明](CONTRIBUTING.md)。

## 许可证

项目代码采用 [GNU AGPL-3.0-only](LICENSE)。第三方依赖和模型遵循各自的许可条款。可参阅 [PyMuPDF 的许可说明](https://pymupdf.readthedocs.io/en/latest/about.html)。
