# 课表导出 → WakeUp CSV

把教务系统导出的 Word / Excel / 网页课表，转成 **WakeUp 课程表** 可以直接导入的 CSV 和同模板 xlsx。

![Python](https://img.shields.io/badge/Python-3.10%2B-blue)
![License](https://img.shields.io/badge/License-MIT-green)

支持三种输入，挑你手上有的一种就行：

| 输入 | 工具 | 产物 |
|---|---|---|
| 教务系统导出的 Word `.docx` | `docx2wakeup.py`（或拖拽 `转课表.bat`） | CSV + xlsx |
| 教务系统导出的 Excel `.xlsx` | `xlsx2wakeup_csv.py` | CSV |
| 浏览器里正在看的课表页面（正方 / 强智 / 正方 jwapp） | `jwxt_extract.js` | 直接下载 CSV |
| 自己手写的 JSON | `build_timetable_csv.py` | CSV |

---

## 效果

生成的 CSV 表头与 WakeUp 官方模板一致：

```csv
课程名称,星期,开始节数,结束节数,老师,地点,周数
高等数学,1,1,2,小明,逸夫楼201,1-5、7-11单、12-16双
线性代数,2,3,4,小红,理工楼110,1-16
大学英语,2,3,4,小红,文成楼125,2、5、8
```

命令行输出：

```
[回填] jwapp_courses.json 里 12 条课程，补全 1 条
  · 劳动教育与实践（1） → 周数 9-16、老师 陈老师、地点 E5105
高等数学（一） | 1 | 1 | 2 | 张老师 | E5125 | 1-16
程序设计基础 | 1 | 6 | 7 | 李老师 | E5207 | 1-2、4-16
...
16 条上课记录，11 门课
CSV  → 课表.csv
XLSX → 课表.xlsx
```

---

## 快速开始

### 环境

```bash
pip install python-docx openpyxl
```

Python 3.10+。浏览器脚本不需要任何依赖，F12 直接粘。

### 一、Word 课表（最常用）

把教务系统导出的 `.docx` 丢给脚本：

```bash
python docx2wakeup.py 学生课表.docx
```

同目录生成 `学生课表.xlsx` + `学生课表.csv`。只要 CSV：

```bash
python docx2wakeup.py 学生课表.docx --csv-only
```

Windows 下不想敲命令：双击 `转课表.bat`，或把 `.docx` 直接拖到 bat 图标上。

### 二、Excel 课表

```bash
python xlsx2wakeup_csv.py 课表.xlsx -o 课表_wakeup.csv
```

自动识别两种版式：清单型（一行一门课）和格子型（列 = 星期、行 = 节次），合并单元格一并处理。认不出表头时手动指定：

```bash
python xlsx2wakeup_csv.py 课表.xlsx --header-row 3 --sheet 课表
```

### 三、浏览器控制台（教务系统页面）

1. 在 Edge / Chrome 里打开课表页，确认表格已经渲染出来
2. `F12` → Console
3. 粘贴 `jwxt_extract.js` 全文 → 回车（首次粘贴被拦，先手输 `allow pasting`）
4. 自动下载 `课表_wakeup.csv`

控制台会打印 `console.table` 预览和星期分布，先核对再导入。

脚本自带可用接口：

```js
__wakeup.rows()              // 看解析结果（数组）
__wakeup.csv()               // 重新下载 CSV
__wakeup.json()              // 导出完整字段 JSON（用于回填 Word 截断的课）
__wakeup.dump()              // 抓不到时导出诊断：复制到剪贴板 + 下载 jwxt_probe2.txt
```

### 四、自己手写 JSON

```json
[
  {"name":"高等数学","weekday":1,"start":1,"end":2,"teacher":"小明","place":"逸夫楼201","weeks":"1-5、7-11单、12-16双"}
]
```

```bash
python build_timetable_csv.py -i courses.json -o 课表_wakeup.csv
python build_timetable_csv.py --weeks-compact -i courses.json   # 1、2、3 → 1-3
```

---

## 导入 WakeUp

**WakeUp 课程表 → 右上角 ⋯ → 导入课表 → 选 CSV** → 选中生成的 `.csv`。

节次时间（第 1 节几点上课）在 WakeUp 的「课表设置 → 时间设置」里配，CSV 只管节序。

> 别用 Excel 打开 CSV 再另存 —— Excel 会把 `1-16` 认成日期。直接拿原文件导入。

---

## CSV 格式规范

| 列 | 取值 | 说明 |
|---|---|---|
| 课程名称 | 文本 | 同天同节同地点的重复条目自动合并周次 |
| 星期 | 1–7 | 周一 = 1，周日 = 7 |
| 开始节数 / 结束节数 | 整数 | 第 1 节 → 1，第 2 节 → 2 |
| 老师 | 文本 | 可为空，但 WakeUp 要求填「无」 |
| 地点 | 文本 | 同上 |
| 周数 | 见下 | 多段用中文顿号分隔 |

周次写法（脚本都会归一化成 WakeUp 官方写法）：

- `1-16`
- `1-5、7-11单、12-16双`
- `2、5、8`
- `1-16周(双)` → `1-16双`
- `第1-8周` → `1-8`

输出编码：**UTF-8 BOM，CRLF 换行**，逗号分隔 —— Excel 和手机端都不会乱码。

---

## 能解析哪些教务系统

### 正方 jwapp 新版（`/jwapp/sys/kbapp/...`）

课表是 React 渲染的 div 网格，一个 `<table>` 都没有。专用解析路径：

- 课程块：`[class*="CourseItem"]` 最内层节点
- 字段切分：按形态识别 —— `1-16周` 周次、2–4 字汉字教师名、`E5125` 式地点、`第1节-第2节` 节次
- 星期：课程块矩形中心 x 对齐 7 个「星期一…星期日」表头；退化时按 `Column` 祖先兄弟索引
- 节次：文本里的节次为准；缺失时按矩形覆盖的节次标签行推算
- 自动穿透同源 iframe

### 传统表格型

| 风格 | 特征 | 解析方式 |
|---|---|---|
| 正方老版 | 表头「星期一」，行首「第一大节 01,02节」，`rowspan` 跨行 | 展开网格，行标签 = 节次区间 |
| 强智 | 表头「周一」，行首「1-2节」，`周次: 1-8周` | 同上 |
| 通用 div 网格 | 表头 + 节次标签 + 课程块 | 几何定位：矩形落格 |

### Word `.docx` 格子表

教务系统「导出 Word」导出的表格有三个坑，脚本都处理了：

- 单元格里有**三个并列的 `w:tcPr`**，`vMerge` 藏在第二个 —— 只查第一个会丢所有跨节
- 列号是 1..n（第 0 列是节次标签），按 `range(len())` 循环会漏掉最后一列
- 一格能塞好几门课，靠 `课程名[课程代码] X.X学分` 切块；一门课换老师换周次拆成独立记录

周次解析：`6-12周(双)` → `6-12双`，`2周,4-7周,9-16周` → `2、4-7、9-16`。

---

## 常见问题

**Q：Word 导出的课表里某门课被截断成 `...`，没周次怎么办？**

教务系统按格截断导致的。脚本会保留该行（星期/节次照算），周数留空并打印行号：

```
[待补] 第 7 行 劳动教育与实践（1）（周2 第1-3 节）：导出件里这门课被截断成「...」
```

两种补法：

```bash
# 知道周次，直接喂给脚本
python docx2wakeup.py 学生课表.docx --set-weeks "劳动教育与实践=1-16"

# 从网页版抓完整数据自动回填（网页 DOM 不截断）
# 1) 课表页控制台跑 jwxt_extract.js，然后 __wakeup.json() 下载 jwapp_courses.json
python docx2wakeup.py 学生课表.docx --fill-from jwapp_courses.json

# 或者跳过这门，要一份立刻能导入的
python docx2wakeup.py 学生课表.docx --strict
```

**Q：导入报「第 N 行数据有问题」？**

WakeUp 的硬规则：老师、地点可为空但**必须填「无」**，留白会校验失败。脚本默认已填。

**Q：周数在 Excel 里变成日期（1月16日）？**

Excel 的类型自动识别，脚本生成的 xlsx 已把周数列锁成文本 `@`。CSV 直接导入即可，不用管。

**Q：浏览器脚本抓不到课表？**

1. 确认停在课表页，表格已经渲染
2. 同源 iframe 自动穿透；跨域 frame 要在 F12 左上角 context 下拉里切到那个 frame 再粘
3. 跑 `__wakeup.dump()` 导出诊断，把内容贴出来

**Q：解析出的周数/星期明显不对？**

控制台会打印星期分布（`周一:x 周二:x …`），某一列全挤在一起就是列定位错了。跑 `__wakeup.dump()` 给诊断。

---

## 已知限制

- **只解析格子型课表**（列 = 星期、行 = 节次）。清单型的 Word 暂不支持
- 教务系统截断成 `...` 的课无法从 Word 恢复，需要网页数据或手工补
- 浏览器脚本只适配同源 iframe，跨域 iframe 需手动切 frame
- 节次时间（几点上课）不写进 CSV，在 WakeUp 里设置
- 教务系统改版可能让选择器失效，用 `__wakeup.dump()` 定位

---

## 项目结构

```
.
├── docx2wakeup.py            # Word 课表 → 模板 xlsx + WakeUp CSV
├── 转课表.bat                # Windows 拖拽/双击入口
├── xlsx2wakeup_csv.py        # Excel 课表 → CSV（清单型 / 格子型）
├── jwxt_extract.js           # 浏览器控制台课表抓取脚本
├── build_timetable_csv.py    # JSON → CSV
├── 课表示例.csv               # 可直接导入的示例
├── test/
│   ├── selftest_jwxt.mjs     # 解析脚本自测（Node，最小 DOM stub）
│   ├── from_template.csv     # 模板 xlsx 转换结果
│   ├── from_grid.csv         # 格子型样例转换结果
│   └── jwapp_courses_sample.json
└── README.md
```

> ⚠️ 个人课表文件（`学生课表.*`）包含真实课程信息，已在 `.gitignore` 里排除，提交前确认没带上。

---

## 测试

```bash
node test/selftest_jwxt.mjs                       # 浏览器解析逻辑自测
python xlsx2wakeup_csv.py test/fixture_grid.xlsx  # Excel 格子型样例
```

---

## License

MIT
