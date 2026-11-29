# 表格合并清洗器

> 把十几个格式不一的 Excel / CSV，一键合成一张能直接用的干净表格。
> 列名不一样也能对齐，空格空行自动清掉，双击运行，不需要装 Python。

**[⬇ 下载 TableMerger（Windows 免安装）](https://github.com/Convallaria-majalis1/table-merger/releases/latest)**　·　Win10 / Win11 64 位　·　不需要装 Python

<!-- 截图：截好后把图片放进 docs/ 目录，再删掉这两行注释符号
![主界面](docs/main.png)
![合并结果](docs/result.png)
-->

---

## 它解决什么问题

月底对账、门店汇总、多个部门交报表的时候，最耗时的从来不是"算"，而是这些：

| 场景 | 手工的痛苦 |
|---|---|
| 十几个文件，列名不一样（有的叫"客户名称"，有的叫"客户"） | 一列列手工对齐，改到最后自己都乱了 |
| 每个格子前后带空格，看着一样其实匹配不上 | 肉眼看不出来，筛选结果就是缺人 |
| 表头中间夹着空行、空列 | 粘进一张表后整张表错位 |
| 同一个订单在两个月里重复出现 | 只能靠 Excel 的"删除重复项"一个个试 |
| CSV 打开是乱码（GBK / UTF-8 编码不一致） | 双击打开乱码，导入又丢前导零 |

人工做一遍两三个小时，还容易漏。这个工具做一遍几十秒。

**处理后的效果**：所有文件纵向合并成一张宽表，缺的列自动留空，自动加上"来源文件 / 来源Sheet"两列方便追溯，空格清掉，空行空列删掉，可选按整行去重。

---

## 下载与使用

1. 到 [Releases](https://github.com/Convallaria-majalis1/table-merger/releases/latest) 下载 zip，解压
2. 双击 `TableMerger.exe`，不需要安装，也不需要装 Python
3. 首次启动会慢 10 秒左右（要把 pandas 解压出来），属正常现象

> 首次运行 Windows 可能弹"Windows 已保护你的电脑"（exe 没有代码签名证书）。点"更多信息" → "仍要运行"即可，这是所有未签名小程序的正常现象。
> 程序完全本地运行，不联网、不上传文件，可以断网测试。

用仓库里的 `示例数据/` 三个文件练一遍：

1. 添加 `1月订单.xlsx`、`2月订单.csv`、`3月订单.xlsx`
2. 勾上"读取全部 Sheet"和"去掉重复行"
3. 点"开始合并"

**验收标准**：13 行原始数据 → **11 行**干净数据（去掉 1 行重复、1 行空行），共 **7 列**，订单号保持文本格式不变成科学计数法。

结果默认存在程序目录下的 `合并结果.xlsx`，界面上点"另存为"可以改位置。

---

## 从源码运行

```bat
python -m pip install -r requirements.txt
python main.py
```

或双击 `运行.bat`（会自动检查依赖）。

依赖三个包：`pandas`（处理表格）、`openpyxl`（读写 xlsx）、`xlrd`（读老式 xls）。

命令行也能用，方便放进批处理或定时任务：

```bat
python core.py 示例数据\1月订单.xlsx 示例数据\2月订单.csv -o 结果.xlsx --dedupe
```

打包 exe：双击 `build.bat`，产物在 `dist\TableMerger.exe`。

---

## 功能

- **多文件纵向合并**：xlsx / xls / csv 混着来也行，一次加十几个
- **列名自动对齐**：按列名取并集，缺的列留空，不会错位
- **读取全部 Sheet**：一个工作簿多个表也能一起并进来
- **清洗**：去前后空格、删空行、删空列、按整行去重
- **自动溯源**：加上"来源文件""来源Sheet"两列，知道每行从哪来
- **编码自动识别**：CSV 依次尝试 utf-8-sig / gb18030 / utf-8
- **长数字保护**：订单号、身份证这类长数字按文本存，不会变成科学计数法

---

## 能做什么 / 不做什么

| 能做 | 不做 |
|---|---|
| Excel / CSV 纵向合并 | 跨表按字段关联（VLOOKUP 那种匹配） |
| 列名不一致时自动取并集 | 复杂的多级表头识别 |
| 清理空格、空行、空列 | 自动纠正错误的业务数据（比如金额写反） |
| 按整行去重 | 图片、图表、公式的保留 |
| 长数字按文本存储 | 加密文件、需要密码的表格 |

客户问的时候把右边这列说清楚，后面就不会扯皮。

---

## 常见问题

| 现象 | 原因 | 解决 |
|---|---|---|
| `ModuleNotFoundError: pandas` | 依赖没装 | `python -m pip install -r requirements.txt` |
| 双击 exe 闪一下就没了 | 有异常但窗口关了 | 打开 CMD 进到 exe 目录，命令行运行看报错 |
| `UnicodeDecodeError` | CSV 编码特殊 | 已自动尝试三种编码，仍失败请提 Issue |
| `xlrd` 相关报错 | 读 .xls 缺依赖 | `python -m pip install xlrd` |
| 合并后列错位 | 表头不在第一行 | 属已知限制，需要定制可提 Issue |
| 打包后启动很慢 | onefile 模式解压 | 正常现象，或把 `--onefile` 改成 `--onedir` |

---

## 代码结构

```
table-merger/
├── main.py              # 图形界面（tkinter）
├── core.py              # 核心逻辑，可命令行单独跑，也可作为库调用
├── generate_samples.py  # 生成测试数据
├── 示例数据/            # 三个故意做脏的测试文件
├── requirements.txt     # pandas + openpyxl + xlrd
├── build.bat            # 一键打包 exe
├── 运行.bat             # 双击运行
└── README.md
```

界面和逻辑分开写，是为了以后做网页版、或当成包月服务每天自动跑时，`core.py` 能直接复用。

---

## 同系列

- [file-renamer](https://github.com/Convallaria-majalis1/file-renamer) —— 批量重命名 / 归档器
- [pdf-toolbox](https://github.com/Convallaria-majalis1/pdf-toolbox) —— PDF 合并 / 拆分 / 加水印 / 提取文字

---

## 版权

源码公开用于展示与学习，版权归作者所有。
未经书面许可，不得用于商业转售、二次分发，或作为付费产品交付给第三方。

有定制需求（横向合并、指定表头行、合并后自动出汇总透视表等）可在 [Issues](https://github.com/Convallaria-majalis1/table-merger/issues) 留言。
