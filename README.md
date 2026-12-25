# Excel 配表导出工具（excel-exporter）

一款面向游戏研发团队（策划 / 设计师 + 程序）的**跨平台 Excel 配表导出工具**。  
基于 Python 开发，可将 `DataTables/` 目录下的 `.xlsm` 配表高效导出为**跨平台字节级一致的 `.csv`** 以及 **C++ / C# / GDScript / Lua / JavaScript** 五种语言的表格读取协议。

---

## 核心特性

- **配置驱动**：在 [`configs.py`](configs.py) 中集中管理要导出的工作簿、工作表、协议语言与扩展校验规则。
- **跨平台一致**：支持 Windows / Linux / macOS，导出产物统一采用 `UTF-8（无 BOM）+ LF`、规范化数值格式、不含时间戳与绝对路径，三端输出逐字节一致。
- **多语言协议**：一键生成带中文注释、字段默认值及 CSV 行解析方法的协议代码：
  - `C++` (`Protocols/Cpp/*.h`)
  - `C#` (`Protocols/CSharp/*.cs`)
  - `GDScript` (`Protocols/GDScript/*.gd`)
  - `Lua` (`Protocols/Lua/*.lua`)
  - `JavaScript` (`Protocols/JavaScript/*.js`)
- **精准增量导出**：基于源文件 SHA-256 + 配置指纹 + 校验器源码指纹 + 输出完整性检查，未修改的表格毫秒级跳过，改过配表或校验规则自动重导。
- **内置校验 + 独立扩展校验**：
  - 内置校验：表头锚点、同名列、非 ASCII 命名、第 4 行协议名公式强制校验、类型转换、默认值校验、跨表重名检测、Excel 公式错误值拦截；
  - 扩展校验：独立编写在 [`validators.py`](validators.py) 中，按表绑定，不污染核心导出逻辑；
  - **失败安全隔离**：校验未通过的表格给出醒目单元格级报错，**原子跳过不覆盖上次成功结果**，并继续导出其余表格。
- **非程序员 & AI Agent 双友好**：内置官方 Python 下载跳转页、三平台自动建 `.venv` 装依赖脚本、设计师零基础指南与 AI Agent 专用部署指南。

---

## 快速开始

### 1. 首次配置环境（只需做一次）

- **设计师 / 策划**：查看 [`env_setup/环境安装指南（设计师版）.md`](env_setup/环境安装指南（设计师版）.md)
  1. 打开 `env_setup/Python官方下载跳转.html` 安装 Python 3.12（Windows 务必勾选 `Add python.exe to PATH`）；
  2. 运行对应系统的 `env_setup/安装依赖（<OS>）.*`。
- **AI Agent 自动化部署**：直接读取 [`env_setup/AGENT_SETUP_GUIDE.md`](env_setup/AGENT_SETUP_GUIDE.md)。

### 2. 一键导出配表

- **Windows**：双击 `一键导出（Windows）.bat`
- **macOS**：双击 `一键导出（MacOS）.command`
- **Linux**：运行 `./一键导出（Linux）.sh`

命令行高级用法：
```bash
python export.py               # 默认增量导出（跳过未修改表）
python export.py --force       # 强制全量重新导出
python export.py --verbose     # 输出每个生成的 CSV 与协议文件路径
```

---

## 目录结构

```text
excel-exporter/
├── 一键导出（Windows）.bat        # Windows 双击一键导出
├── 一键导出（Linux）.sh           # Linux 一键导出
├── 一键导出（MacOS）.command      # macOS 双击一键导出
├── configs.py                    # 总配置：导出表清单、协议语言、扩展校验绑定
├── validators.py                 # 扩展业务校验模块（按表扩展）
├── export.py                     # 导出命令行入口
├── exporter/                     # 核心导出逻辑包
├── DataTables/
│   └── Example.xlsm              # 标准示例配表（含公式、多工作表、默认值、注释行列）
├── Data/                         # 导出的 .csv 文件
├── Protocols/                    # 导出的五语言读取协议代码
├── env_setup/                    # Python 下载跳转、一键装依赖脚本、设计师与 AI Agent 指南
├── docs/
│   ├── 需求调整与设计说明.md       # 对原需求模糊/矛盾点的调整记录与设计依据
│   └── Excel配表制作规范.md       # 策划配表格式与公式填写手册
├── scripts/
│   └── generate_example_xlsm.py  # 可复现重建 Example.xlsm 的脚本
├── tests/
│   └── test_exporter.py          # 单元测试与端到端集成测试
└── requirements.txt              # Python 依赖列表
```

---

## 文档导航

- 需求模糊/矛盾点调整记录：[`docs/需求调整与设计说明.md`](docs/需求调整与设计说明.md)
- 配表格式与公式规范：[`docs/Excel配表制作规范.md`](docs/Excel配表制作规范.md)
- 设计师环境安装指南：[`env_setup/环境安装指南（设计师版）.md`](env_setup/环境安装指南（设计师版）.md)
- AI Agent 环境配置指南：[`env_setup/AGENT_SETUP_GUIDE.md`](env_setup/AGENT_SETUP_GUIDE.md)
