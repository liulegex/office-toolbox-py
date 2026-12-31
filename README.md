# Office 批量处理工具箱（office-toolbox-py）

批量替换 Word/Excel 内容、拆分与重命名工作表、解除工作表保护、查看/修改文档属性、旧格式转换及 Office/图片转 PDF。一个菜单入口，六项常用办公文档批量处理功能，全部代码合并在单个文件 `office_toolbox.py` 中。

当前版本：**V2.0.1**（单文件整合版）

## 功能列表

运行后在菜单中选择：

| 菜单 | 功能 | 说明 |
| --- | --- | --- |
| 1 | Word/Excel 批量查找替换 | 按 Excel 规则表批量替换 .docx/.xlsx 内容（段落、表格、单元格）；.doc/.xls 自动转换后处理；自动备份原文件到 `_backup` 目录 |
| 2 | Excel/Word 文档拆分 | Excel 按工作表拆分、按行数拆分（每文件约 N 页，每页按 50 行估算）；Word 按段落/表格元素个数拆分。仅支持 .xlsx/.docx |
| 3 | 解除 Excel 工作表保护 | 移除 .xlsx/.xlsm 的工作表保护（编辑限制）；.xls 为实验性支持；操作前自动备份 |
| 4 | 批量重命名 Excel 工作表 | 前缀/后缀/字符串替换、指定位置增删字符；保存前校验非法字符、31 字符上限与重名，并同步更新公式与定义名中的工作表引用 |
| 5 | Office 元数据与旧格式转换 | 查看/修改 .docx/.xlsx 的作者与最后修改者；.doc/.xls 自动转换为新格式（Office/WPS COM 或 LibreOffice），支持单个与批量文件夹处理 |
| 6 | Office/图片转 PDF | Word/Excel 单个或按 Excel 列表批量转 PDF（优先 WPS，其次 Microsoft Office、LibreOffice）；图片转 PDF 支持长图自动分页、大图自动压缩 |
| 0 | 退出 | |

## 安装

需要 Python 3.10 或更高版本。

```bash
pip install -r requirements.txt
```

依赖说明：

- `openpyxl`、`python-docx`：Excel/Word 读写（菜单 1、2、5，及菜单 6 的批量列表/模板）。
- `Pillow`：图片转 PDF（菜单 6）。
- `pywin32`：仅 Windows，用于调用本机 Microsoft Office / WPS 进行格式转换与转 PDF；`requirements.txt` 已用平台条件标注，非 Windows 不会安装。
- 可选 `aspose-words-foss`：菜单 1 中 .doc 转 .docx 时无需安装 Word 的备选方案，默认不安装，需要时取消 `requirements.txt` 中该行注释。

缺少某个库时主菜单仍可打开，选到对应功能时会提示安装命令。

## 运行

```bash
python office_toolbox.py
```

在菜单中输入编号进入功能，子功能结束后自动返回主菜单，输入 `0` 退出。输入文件路径时可直接把文件拖拽到终端窗口。

## 菜单 1：批量替换规则表格式

先自行创建一个 .xlsx 规则文件，第 1 行为标题，数据从第 2 行开始：

| 列 | 内容 |
| --- | --- |
| A 列 | 待修改文件路径（支持绝对路径和相对路径，相对路径以规则文件所在目录为基准） |
| B 列 | 查找内容 |
| C 列 | 替换内容 |

仓库中的 `文件信息.xlsx` 是示例规则表，可参照填写。处理前原文件会自动备份到规则文件同目录的 `_backup` 文件夹。

## 注意事项

- **旧格式转换与转 PDF 依赖本机软件**：.doc/.xls 转换（菜单 1、5）和 Office 转 PDF（菜单 6）在 Windows 上调用本机 Microsoft Office 或 WPS（需安装 pywin32）；没有时可安装 [LibreOffice](https://www.libreoffice.org/) 作为备用引擎（Windows/macOS/Linux 均可）。转换结果的排版保真度取决于所用引擎，重要文件请核对。
- **文档拆分（菜单 2）**只支持 .xlsx/.docx，.xls/.doc 请先用菜单 5 转换为新格式。Excel 按行拆分以每页约 50 行估算；Word 页数取决于排版渲染，无法精确按页拆分，故按段落/表格元素个数拆分。拆分生成的新文件不保留图片、图表、批注等复杂对象，公式以原样复制（跨表引用可能失效）。
- **解除工作表保护（菜单 3）**仅移除工作表保护标签，不处理文件打开密码/加密。.xlsb 为二进制格式不支持，请先另存为 .xlsx/.xlsm。.xls 为实验性字节扫描方式，虽有自动备份，仍建议先复制一份再处理。
- **工作表重命名（菜单 4）**会同步更新公式与定义名中的工作表引用，但图表、数据透视表等复杂引用建议保存后打开文件核对。保存前会自动生成 `_backup` 备份文件。
- **元数据修改（菜单 5）**在未指定输出目录与后缀时直接改写原文件，重要文件请先自行备份；批量处理同理。

## V2.0.1 更新说明

- 单文件整合版：六项功能的全部代码合并进 `office_toolbox.py` 一个文件，不再需要 `tools/` 包；同时删除旧版 V1 脚本，仓库只保留 `office_toolbox.py`、`README.md`、`requirements.txt`、`文件信息.xlsx` 四个文件。
- 功能与 V2.0.0 完全一致，仅文件结构整合，运行方式不变：`python office_toolbox.py`。

## V2.0.0 更新说明

- 项目更名为 **Office 批量处理工具箱（office-toolbox-py）**，新增统一菜单入口 `office_toolbox.py`。
- 合并原有批量替换脚本与五个独立脚本：文档拆分、解除工作表保护、批量重命名工作表、元数据与旧格式转换、Office/图片转 PDF。
- 修复多个已知问题，包括：修改 .xlsx 最后修改者时变量名错误必然报错；文档拆分的“每 N 页”参数不生效；解除保护漏检 `<sheetProtection/>` 且文案与 .xls/.xlsb 支持情况矛盾；工作表重命名不校验非法字符/超长/重名、公式引用不更新、插入方向参数无效；转 PDF 的 LibreOffice 备用路径在非 Windows 上找不到、不校验 PDF 是否生成；缺依赖时程序在启动阶段直接退出等。
- 新增 `requirements.txt`，可选依赖改为惰性导入，缺库时主菜单仍可打开。

## 文件说明

仓库只保留四个文件：

- `office_toolbox.py`：全部功能代码（单文件），运行入口。
- `README.md`：本说明。
- `requirements.txt`：依赖列表。
- `文件信息.xlsx`：批量替换规则表示例。
