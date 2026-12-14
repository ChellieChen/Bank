# Bank Tool

银行单据批量处理工具（图形界面），作者 designed by ChellieChen。

包含三个页签：

| 页签 | 功能 |
| --- | --- |
| HSBC综合回单 | 批量解密汇丰安全信封 HTML 回单，导出 PDF 并按 OpCo / 月份归档 |
| HSBC手续费发票 | 扫描文件名含 20 位发票号的 PDF，按文件创建时间归档到 `手续费发票/YYYYMM` |
| ARC TH回单 | 扫描 Payment Advice 类回单，按文件创建时间归档到 `ARC SIAM/YYYYMM` |

成功后文件移动到网络归档路径 `\\172.16.210.26\Groups\DBS\01_AP\07-Bank reconciliation\03_Bank slip\`，并删除原始文件。

## 使用

### 直接运行（需本机已装 Python）

1. 安装依赖：`pip install requests`
2. 双击 `run.bat`，或命令行运行 `python "Bank Tool.py"`

## 操作说明

- 每个页签先在「选择原始路径」里浏览选中文件夹
- HSBC综合回单页签还需输入回单密码
- 点击「开始处理」，运行日志默认折叠，可点击展开查看进度
- 归档月份默认按文件创建时间，也可切换为修改时间
- 目标已存在同名文件时默认跳过，可在选项中取消
