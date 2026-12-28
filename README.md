# Excel 批量清洗工具

在本机用窗口选择一个文件夹，批量清洗里面的 Excel，并生成统计报告。程序只在本地运行，没有后端，也不使用数据库。

## 功能

- 选择一个文件夹，读取其中所有 `.xlsx`、`.xls` 文件（不进入子文件夹）
- 删除整行都为空的记录
- 删除完全重复的行，保留第一次出现的那一行
- 填充剩余空值：数字填 `0`，文本填 `无`
- 每个文件记录原始行数、清洗后行数、缺失单元格数量、重复行数
- 在所选文件夹下新建 `output`，保存清洗结果和 `report.xlsx`
- 文件损坏、不是表格、没有权限时弹出提示，并继续处理其他文件

## 目录

```text
excel_batch_cleaner/
├── app.py              # 窗口程序，从这里启动
├── cleaner.py          # 读取、清洗、统计、保存
├── requirements.txt    # 依赖
└── README.md
```

## 环境

- Windows、macOS 或 Linux
- Python 3.10 或更高版本
- 下面的步骤以 Windows PowerShell 为例

## 运行步骤

在项目目录打开终端，依次执行：

```powershell
cd C:\Users\31074\excel_batch_cleaner
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python app.py
```

如果 PowerShell 禁止运行脚本，可以改用：

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

macOS / Linux：

```bash
cd excel_batch_cleaner
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python app.py
```

启动后：

1. 点击「选择文件夹并开始」
2. 选中放有 Excel 的文件夹
3. 等待日志出现每个工作表的统计
4. 到该文件夹的 `output` 中查看清洗后的表格和 `report.xlsx`

关闭窗口即退出程序。

## 清洗规则

处理每一张工作表时按这个顺序：

1. 第一行当作表头
2. 文本列中只有空格的单元格视为空值
3. 删除所有列都为空的行
4. 比较整行内容，删除重复行
5. 数字列的空值填 `0`；如果这一列原来都是整数，结果仍保存为整数
6. 文本列的空值填 `无`
7. 日期列里的空日期保持为空，不会写成 `无`

`.xls` 读入后会另存为 `.xlsx`。同一文件夹里如果同时存在同名的 `.xls` 和 `.xlsx`，后处理的那个文件名会带上原扩展名，避免覆盖。

以 `~$` 开头的 Excel 临时文件会跳过。`output` 在所选文件夹里面，程序只读取这一层文件，所以不会把上次的结果再次清洗。

再次运行时，同名输出文件会被覆盖。如果结果正被 Excel 打开，程序会提示权限错误，先关闭那个文件再运行即可。

## 统计口径

| 指标 | 含义 |
| --- | --- |
| 原始行数 | 读入的数据行数，不含表头 |
| 清洗后行数 | 删除空行和重复行之后写出的行数 |
| 缺失单元格数量 | 去掉空行之后、填充之前仍然为空的单元格数量 |
| 重复行数 | 被删除的多余重复行数量，第一行会保留 |
| 删除空行数 | 整行都为空、因而被删除的行数 |

`report.xlsx` 有两张表：

- `汇总`：每个文件一行，末尾有成功文件的合计
- `明细`：每个工作表一行

## 异常提示

| 情况 | 提示 |
| --- | --- |
| 文件损坏、压缩包不完整、加密无法读取 | 文件损坏 |
| 扩展名是表格，但内容不是 Excel | 不是表格 |
| 没有读取、写入权限，或结果文件正被占用 | 权限错误 |
| 文件夹里没有 `.xlsx` / `.xls` | 没有找到表格 |

某一个文件失败时，其余文件继续处理。失败原因会写入 `report.xlsx` 的「说明」列。
