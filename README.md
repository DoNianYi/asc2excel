# asc2excel —— CAN 报文日志转 Excel 效率工具

将 ZLG 导出的 **.asc（ASCII）CAN 报文日志**，一键转换为**带专业格式、便于数据分析的 Excel 表格**。

- 纯本地运行，无需联网，数据不出本机
- Python + PySide6（Qt 官方 Python 绑定）
- 流式解析 + 直写 xlsx，内存 O(1)，100 万行级日志约 10 秒完成

## 功能

1. 点击「添加文件」或直接把 `.asc` 文件/文件夹**拖入**窗口（文件夹会递归查找所有 .asc）
2. 默认转换结果输出到每个 .asc 所在的源目录；也可勾选「指定输出目录」统一输出
3. 点击「一键转换」，自动生成格式化 Excel

### 生成的 Excel

- **数据表**：时间(s) / 通道 / ID / 方向 / 类型 / 长度 / byte0~byteN
  - 表头仅加粗、无底色；全部单元格文字居中
  - 冻结首行、自动筛选、列宽自适应
  - 时间戳保留 6 位小数，字节列保持文本（不丢前导 0）
  - 列数随文件自动扩展，支持 CAN FD 最长 64 字节
- **统计表**：文件信息 + 各 ID 帧数 / Rx·Tx 分布 / 平均·最小·最大周期（ms）
- 文件命名：`原名称.asc` → `#原名称.xlsx`

### 界面

![asc2excel 界面](static/UI2.png)

- 简约低饱和工业风：浅灰 / 深灰 / 低饱和中性蓝
- 文件列表支持拖拽文件/文件夹；单击文件实时预览前 100 条帧
- **ID 分表**：在右侧「格式选项」输入要分表的 ID（仅支持 16 进制，默认不带 `0x`，逗号分隔，最多 16 个），
  转换时会按这些 ID 生成对应 Sheet（仅生成实际存在的 ID），并保留总表，全部放在同一工作簿中
- 统计表（勾选时）位于总表左侧，打开文件默认聚焦总表
- 总进度 + 单文件进度；运行日志面板 + 文件日志（`logs/`）
- 并发线程数启动时根据本机 CPU / 内存 / GPU 自动建议，可在 1-32 之间调整

## 快速开始

```bat
:: 首次安装依赖
SETUP.bat

:: 启动
RUN.bat
```

或手动：

```bat
pip install -r requirements.txt
cd src
python win.py       :: Qt 版
python win_tk.py    :: tkinter 版(更轻量)
```

## 目录结构

```
asc2excel/
├── config.json          # 日志 / 界面 / 转换选项
├── src/
│   ├── win.py           # 程序入口（PySide6 / Qt 版）
│   ├── win_tk.py        # 程序入口（tkinter 版）
│   ├── core/
│   │   ├── asc_parser.py     # CAN .asc 流式解析器
│   │   ├── fast_xlsx.py      # 高性能 xlsx 直写器
│   │   ├── pipeline.py       # 单文件/批量转换流水线
│   │   ├── hardware.py       # 硬件检测与最优并发计算
│   │   └── config.py         # 配置加载
│   └── ui/
│       ├── main_window.py    # 主窗口（Qt 版）
│       ├── tk_app.py         # 主窗口（tkinter 版）
│       ├── worker.py         # 后台线程(转换/预览/日志桥接)
│       └── theme.py          # 低饱和工业风 QSS
├── samples/             # 示例 .asc 报文
├── static/              # 图标等图片资源
└── logs/                # 运行日志(AM/PM 分文件)
```