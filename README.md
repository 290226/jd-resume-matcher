# 简历定制

按岗位 JD 微调你的 Word 简历，固定输出一页，同时生成 PDF。

[下载 exe](https://github.com/290226/jd-resume-matcher/releases/latest) · [反馈问题](https://github.com/290226/jd-resume-matcher/issues)

投不同岗位要改简历，这件事本身不难，难的是每次改完都担心两件事：格式乱了，内容编了。这个工具只做一件事，把已有的经历用目标岗位的语言重讲一遍，不新增任何事实，也不动你排好的版式。

## 它做什么

给它一段 JD 和一份原版 docx，它输出一份针对该岗位调整过的简历：

| 原版 | 定制版 |
|---|---|
| 负责车载激光雷达镜头脏污检测模块的算法开发与数据闭环。 | 搭建雷达镜头脏污检测的数据闭环，覆盖采集、初筛到模型迭代。 |
| 使用 Qwen-VL 对采集图像做初筛，配合规则过滤把模型调用量降低约 90%。 | 用 Qwen-VL 做图像初筛，规则过滤后再调用模型，把调用量降低 90%。 |
| 在 PyBullet 仿真环境搭建抓取任务，用行为克隆训练 6 自由度机械臂策略。 | 在 PyBullet 搭建抓取任务，用模仿学习训练 6 自由度机械臂策略。 |

第三条最能说明它在干什么。行为克隆和模仿学习是同一件事，但 JD 写的是模仿学习，机器筛简历时只认字面。工具做的事情就是这种对齐，而不是替你编一段机器人项目。

## 看一眼

粘 JD、选简历，点开始。

![输入界面](docs/screenshots/01_input.png)

跑完给页数、匹配评分、简历缺口。缺口那栏列的是你确实没有的东西，用来准备面试，不是让模型糊过去。

![结果界面](docs/screenshots/02_result.png)

成品仍然是原来的版式，还是原来那一页。

![输出简历](docs/screenshots/03_output.png)

以上截图来自仓库里的示例数据，人名和公司都是编的。

## 快速开始

需要 Python 3.10 以上，Windows 环境，装了 Word 或 WPS（转 PDF 用）。

```
pip install -r requirements.txt
python app.py
```

不想用命令行的话，双击 `启动界面.bat`。

第一次打开会弹设置框，让你填 API Key。填一次就存在本机，之后不再问。

## 不想装 Python

去 [Releases](https://github.com/290226/jd-resume-matcher/releases/latest) 下载 `ResumeAgent.exe`，双击就能用，约 23MB。功能和自己运行完全一样。

两个前提：系统要有 WebView2 运行时（Win10 和 Win11 自带），转 PDF 要有 Word 或 WPS。

自己打包的话，双击 `打包exe.bat`，或者：

```
python -m PyInstaller --noconfirm --clean --windowed --onefile --name ResumeAgent ^
  --icon assets/icon.ico --add-data "ui;ui" --collect-all webview --collect-data docx app.py
```

打完后运行 `ResumeAgent.exe --selftest` 会做一次自检，检查 python-docx、Word COM、界面文件、pywebview 四项，结果写在 `文档\ResumeAgent\selftest.log`。

## 填 API Key

工具本身不带模型，改写要靠大模型。Key 用自己的，存在 `C:\Users\<你的用户名>\.resume_agent\config.json`，不会上传到任何地方。

这个文件是明文的，不要把 config.json 发给别人，也不要截图贴到公开的地方。项目目录里没有它，`git` 也看不到它，所以不会被误提交。

默认配置指向 DeepSeek，去 [platform.deepseek.com](https://platform.deepseek.com) 申请，新用户有免费额度。

想用别家也行，任何 OpenAI 兼容接口都能接，改这两个字段：

| 字段 | 说明 | 例子 |
|---|---|---|
| `api_base` | 接口地址 | `https://api.deepseek.com/v1` |
| `model` | 模型名 | `deepseek-chat` |

配置也能在界面右上角的设置里改，不用手动编辑文件。

## 用法

**界面版**：粘 JD，选简历，点开始。跑完可以直接打开 PDF 或结果文件夹。

**命令行版**：

```
python run.py --jd jd.txt --resume 简历.docx
```

不带参数就是交互式，粘完 JD 输入 END 结束。

每次运行在 `runs/时间戳/` 下生成一个目录，里面除了成品还有中间产物：JD 画像、改写补丁、评分明细。改坏了能看出是哪一步的问题。

## 三个机制保证不改坏简历

**事实冻结**。提示词里锁死公司、职位、时间、技术栈、数字、学历不许动。允许的动作只有换词、调语序、合并、删无关内容。

**数字白名单**。模型输出的每个数字，都必须在原文里出现过，否则整条补丁作废，段落回退原文。这条在代码层做，不依赖模型自觉。编造一段听起来合理的项目经历，是这类工具最容易翻车的地方，用户拿去面试会当场穿帮。

**缺口如实报告**。简历缺哪块能力直接列出来，不让模型偷偷补上。知道短板在哪，面试才好准备。

## 一页怎么保证

模型估不准一页能装多少字，字体、行距、页边距都会影响。所以篇幅分两道关。

第一道在提示词里，给一个字数预算，让它按「删无关经历、合并重复条目、压缩情境、缩短结果」的顺序腾空间，但不许删命中岗位硬性要求的成果。

第二道在代码里，docx 写完用 Word 打开实测页数，超过一页就带着实际页数让它重新压，最多两轮。两轮还超，就把超了什么显示出来，让你自己决定删哪块。

字数预算不按通用经验估，直接拿原简历当尺子：原总字数除以原页数，再乘 0.95。你自己排好版的单页文本量，就是天然上限。

## 格式为什么不会乱

不重建文档，只替换段落里的文字。新文本写进段落中第一个不加粗的文本块，其余清空，字体、字号、项目符号、缩进全部继承。表格排版的模板也能处理，扫描时会把单元格里的段落一并编号。

## 工作原理

拆成三段，各管一件事，出问题能定位到具体环节。

```
JD ──► P1 解析 ──► 岗位画像（硬性要求、关键词、隐含偏好）
                        │
简历 ──► 段落扫描 ──────┼──► P2 改写 ──► 补丁（只改需要改的段落）
                        │                    │
                        │              数字校验 ──► 回写 docx
                        │                    │
                        └──► P3 评审 ◄──── 页数实测 ──► 超页则压缩轮
                                  │
                              五维评分 + 缺口报告
```

提示词全文和设计取舍在 [docs/prompt-design.md](docs/prompt-design.md)。

## 目录结构

```
resume-agent/
├── app.py                  界面入口
├── run.py                  命令行入口
├── resume_agent/
│   ├── prompts.py          三段提示词
│   ├── llm.py              模型调用
│   ├── docx_io.py          段落扫描、回写、数字校验、导出
│   ├── pipeline.py         主流程
│   ├── config.py           配置与输出目录
│   ├── mock.py             离线演示用的预置响应
│   └── cli.py              命令行交互
├── ui/index.html           界面
├── assets/icon.ico         应用图标
├── examples/               示例 JD、示例简历、离线演示响应
├── docs/prompt-design.md   提示词设计文档
└── tools/                  示例生成、图标生成、冒烟测试、离线演示
```

## 没有 API Key 也想看效果

```
python app.py --demo
```

界面会自动填入示例 JD 和示例简历，用预置的模型响应跑完整链路，不调接口，几秒钟出结果。想只跑命令行版的话：

```
python tools/offline_demo.py
```

输出在 `demo_runs/`。可以先用这个看看成品长什么样，再决定要不要配 Key。

## 常见问题

**支持 .doc 吗**。不支持，先用 Word 另存为 .docx。

**PDF 没生成**。转 PDF 走 Word 的 COM 接口，机器上要装 Word 或 WPS。只出 Word 不影响使用。

**改完发现某段没变**。说明模型判断这段不需要改，或者补丁定位失败。`runs/时间戳/report.json` 里有 `missed` 字段，能看出是哪种。

**能用本地模型吗**。能，任何 OpenAI 兼容接口都行，Ollama、vLLM 都可以，改 `api_base` 指向本地端口即可。

## 许可

MIT
