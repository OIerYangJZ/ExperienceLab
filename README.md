# 大物实验可视化工作台

一个本地运行的单页实验软件，覆盖：

- 多列测量数据录入、增删行列、常用物理常数快速填充
- 平均值、残差、标准偏差、A/B 类不确定度、合成不确定度自动计算
- “只进不舍”与“四舍六入五凑偶”修约，并自动位对齐
- SVG 物理绘图、线性/多项式/对数拟合、误差棒、SVG/PNG/PDF 导出
- Markdown 报告编辑与 `{{alias.result}}` 形式的动态变量替换
- Markdown / HTML / DOCX / PDF 文档导出

## 运行

直接启动本地静态服务：

```bash
python3 run_local.py --open
```

如果不希望自动打开浏览器：

```bash
python3 run_local.py
```

然后访问：

```text
http://127.0.0.1:8000/index.html
```

如果 `8000` 端口已被占用，启动脚本会自动切换到下一个可用端口，并在终端里打印实际访问地址。

### 一键启动

在 macOS 上可以直接双击项目根目录下的 [start_workbench.command](/Users/yangjinsey/Desktop/Experience/start_workbench.command)。

- 双击后会自动启动本地服务
- 会自动打开浏览器到工作台页面
- 第一次如果被系统拦截，可以右键该文件后选择“打开”

### 原生应用构建

当前项目也支持打包为原生启动器：

```bash
./build_native_apps.sh
```

构建产物位置：

- macOS app: `dist/大物实验可视化工作台.app`
- Windows exe: `dist/windows/physics-lab-workbench.exe`
- Windows zip: `dist/physics-lab-workbench-windows.zip`

这两个原生启动器都会自动拉起内置本地服务并打开浏览器，不再依赖 `python3 run_local.py`。

补充说明：

- 原生启动器已经把网页资源嵌进二进制里，分发时不需要再额外附带 `index.html`、`app.js` 等文件
- 启动器默认会在空闲约 2 分钟后自动退出；如果你刷新页面发现本地页已关闭，重新双击一次即可
- 如果项目根目录下存在 `icon.png`，构建脚本会自动把它转换成 macOS app 的 `.icns` 图标，并在 Windows zip 里附带一份 `icon.ico`
- Windows 构建时也会把生成出来的 `icon.ico` 嵌入 `physics-lab-workbench.exe` 本体

## 文件

- `index.html`: 页面结构
- `styles.css`: 界面样式
- `app.js`: 核心计算、绘图、导出与交互逻辑
- `run_local.py`: 本地启动脚本
- `start_workbench.command`: macOS 双击启动脚本
- `native_launcher.go`: 原生启动器源码
- `build_native_apps.sh`: 原生应用构建脚本

## 已实现说明

当前版本优先保证本地可运行和核心实验链路完整。

- 文档区支持动态变量，例如 `{{voltage.mean}}`、`{{current.result}}`
- 文档区支持插入块级内容：
  - `{{table.data}}`：当前原始数据表
  - `{{table.summary}}`：当前统计汇总表
  - `{{plot.current}}`：当前绘图
- 文档区支持保存多个图表快照并重复插入：
  - `保存数据表快照`
  - `保存统计表快照`
  - `保存绘图快照`
- 当前绘图也提供动态变量：
  - `{{plot.equation}}`
  - `{{plot.r2}}`
  - `{{plot.x_min}}` / `{{plot.x_max}}`
  - `{{plot.y_min}}` / `{{plot.y_max}}`
- `DOCX` 导出现在直接生成 `word/document.xml`，正文、标题、列表、表格和插入的绘图都会写入文档，不再依赖兼容性较差的 HTML `altChunk`
- `DOCX` 导出统一使用 `Microsoft YaHei` 字体；文档中的 LaTeX 公式会优先导出为 Word 原生可编辑的 `OMML` 公式对象，常见分式、根号、上下标、括号组和矩阵会直接以公式对象写入文档

## DOCX 模板映射

页面文档区支持：

- `导入 DOCX 模板`
- `按模板导出`

推荐在学校提供的 `.docx` 模板里直接放这些占位符：

- `{{doc.title}}`：实验标题
- `{{doc.body}}`：当前整篇 Markdown / LaTeX 文档主体
- `{{voltage.mean}}`、`{{current.result}}` 这类统计变量
- `{{plot.current}}`、`{{table.data}}`、`{{table.summary}}` 这类块级内容

模板使用规则：

- `{{doc.body}}`、`{{plot.current}}`、`{{table.data}}`、`{{table.summary}}` 这类块级占位符，建议单独放在一行单独一个段落中
- 行内变量可直接写在正文中，例如 `测得电压平均值为 {{voltage.mean}} V`
- 页眉、页脚、脚注等文本部件里的行内变量也会替换；块级内容仍建议只放正文
- 模板正文里的段落样式会尽量保留；块级内容会按模板当前位置插入

## DOCX 公式导出

- 文档中的 `$...$` 和 `$$...$$` 会优先转成 Word 原生 `OMML` 公式，导出后可在 Word / WPS 中继续编辑
- 少量超出当前支持范围的复杂写法，会自动回退到图片或普通文本，避免整份文档导出失败
