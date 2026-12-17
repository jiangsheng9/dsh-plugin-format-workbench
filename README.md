# dsh-plugin-format-workbench

探明平台「格式排版」能力的 DeepSeek Harness **工作台**插件：在左侧导航出现一个带完整界面的「格式排版」入口，把报告格式识别与套用做成可视化的三步流程。

当前版本：**1.2.0**（DeepSeek Harness `^0.3.0-rc.2`）。

## 安装

### 通过 DSH 插件索引搜索安装（推荐）

1. 在 DSH 的插件管理中启用 **Custom plugin indexes（自定义插件索引 / Discover 发现页）** 功能（如果当前 profile 尚未启用）。
2. 在索引设置中添加本仓库的插件索引地址（jsDelivr 镜像的固定提交版本，已验证可被 DSH 内置 Node 直接获取）：

   ```text
   https://fastly.jsdelivr.net/gh/jiangsheng9/dsh-plugin-format-workbench@6dfe477175c3a5f869ad2981566dca323db345d3/index.json
   ```

   如果 fastly 节点不可用，可改用 `https://gcore.jsdelivr.net/gh/jiangsheng9/dsh-plugin-format-workbench@6dfe477175c3a5f869ad2981566dca323db345d3/index.json`。

   > 请使用上面带 `@6dfe477…` 的固定版本链接。jsDelivr 的 `@main` 分支缓存可能仍短暂返回旧的 Git 源索引；固定提交链接可立即绕过该旧缓存。

   > 某些网络环境中 Node 访问 `raw.githubusercontent.com` / `github.com` 会报 `unable to verify the first certificate`；索引源因此使用 jsDelivr 镜像。索引指向一个固定版本的源码 tarball 静态镜像（同样由 jsDelivr 提供），由 DSH 自带的 pnpm 安装，不依赖本机另行安装 Git。

3. 打开「插件 → 发现」，搜索 **格式排版 / format-workbench**，选择「格式排版工作台」并安装。

索引格式为 DSH plugin market format 1；版本 `1.2.0` 的包元数据、sha1/sha512 与源码 tarball 均固定在仓库提交中，安装时由 DSH 官方插件管理器执行。GitHub 仓库与 Release 仍作为源码主站保留。

### 直接安装 Git 仓库

已经配置好 GitHub 凭据的插件管理器可以使用索引里的固定提交，或在信任本仓库后从 GitHub 地址安装：

```text
git+https://github.com/jiangsheng9/dsh-plugin-format-workbench.git
```

### 本地开发安装

克隆/下载本仓库后，把仓库目录作为 local bundle 交给 DSH 插件管理器安装；修改 Python 引擎或 Host 代码后按 DSH 的插件重载/重启方式生效。本插件只用 DSH 自带的 Node/Python 运行时和 Python 包（`lxml` 等），不需要额外 `npm install` 或构建步骤。

## 与 dsh-plugin-report-format 的关系

- `dsh-plugin-report-format`：把 `report-format` **技能**（SKILL.md + Python 引擎）注册给 Agent 会话，让模型在对话里替你排版。
- 本插件：把同一套引擎封装成**带 GUI 的工作台**，像「上下文洞察」那样在左侧导航栏显示，自己点、自己上传、自己下载，不需要通过对话。

两者共享同一套 Python 引擎（`_lib` 主要依赖 `lxml`），互不冲突，可同时安装。

## 能力

- **模板排版（按报告分部识别与套用）**：上传一份已排版的范本 docx → 识别角色格式与报告分部格式 → 可编辑 → 上传待排版 docx → 套用重排 → 校验 → 下载。
- **报告分部**（识别结果写入 `spec.parts`）：
  - 封面：识别封面段落格式并生成 `封面_标题1`、`封面_副标题1` 等样式；默认**不改目标封面版式**，只把目标封面各段另存为样式。可选“按范本封面重排”（要求目标/范本封面段落数一致）。
  - 目录：识别目录标题、章节目录条目、分级目录条目（toc 1/2/3 各级格式分别识别与套用）；支持目录整体放在 `w:sdt` 内容控件里的模板（真实模板常见）；目录样式默认**按模板分级格式**套用（可选对齐正文/保持原样）。
  - 图和表清单：目录之后、正文之前的“图清单/表清单”标题与条目识别、套用样式；清单本身可选（范本有则保留并重排）。
  - 正文：各级标题、正文、列表、公式等角色；章节自动另起页，附件/附录标题也单独起页。
  - 附件/附录：独立标题角色，识别范本格式并套用；缺省时按补充要求单独起页。
  - 图/表/公式：图题注、表题注、照片题注、表格文字、OMML 独立公式角色（公式不再被当成正文）；表格级格式（边框/对齐/表头重复/首行表头线）识别与套用；可选强制三线表。
  - 页面设置：纸张规格/方向、上下左右页边距、页眉页脚距、装订线；按正文所在节套用到正文起的各节，不动封面/目录前节；**保留目标文档已有横向节的页面方向**（大图/宽表用的横向页不再被统一改成纵向）。
  - 页眉页脚：识别奇数页/偶数页/首页的页眉页脚文本、段落格式、制表位、边框（下划线）、PAGE 等域；套用时生成对应页眉页脚部件并设置奇偶页不同/首页不同；页眉统一处理为**无缩进、居中、带下横线**；模板只有页脚没有页眉时按补充要求生成默认页眉。
- **补充要求（模板优先）**：`scripts/_lib/requirements.py` 收录了用户 2026-12-17 整理的《排版要求整理.docx》中的要求（页面设置、页眉页脚、目录分级、标题/正文/题注/公式字号等）。它的定位是**补充/兜底**：
  - 范本里实际识别到的格式永远优先；
  - 只有范本没有的格式（角色、目录层级、页眉页脚等）才用补充要求补齐，并在格式档案和提示中明确列出；
  - 其中的数值可在界面/格式档案中继续修改，后续可直接替换为正式版要求。
  - 提取前可在“提取格式”旁关闭“缺失项用补充要求补齐”；关闭后只使用范本里实际识别到的格式。
- **自定义格式**：手动录入（或载入常用地质报告预设）各结构角色的字体/字号/加粗/对齐/行距/缩进 → 生成格式档案 → 套用。
- **我的方案**：把格式档案（含分部信息）保存到本地（localStorage），下次一键选用。
- **校验**：排版后自动给出逐角色合规率、目录分级合规率、结构保留证据；并校验页面设置、页眉页脚内容、表格级格式等分部（可按套用选项跳过）。
- **自动编号**：一级~四级标题的自动编号方案**从模板的 Heading 样式提取**（真实模板为第一章 / 第一节 / 一、 / （1）；也支持第一章 / 1.1 / 1.1.1 / 1.1.1.1 等数字路径），清除相应手打编号；模板中有样式的一级标题“前言/序言”保留一级标题格式但不参与章号编号。图/表/照片题注用 `SEQ` 自动序号，题注前缀的层级与分隔符**从模板题注样式识别**（如模板是 `图2.1-1` 则按二级标题编号 2.1 + `-` + 序号；`图3.1.1` 则是 3.1 + `.` + 序号；`图3-1` 按一级标题章号）。正文交叉引用使用 REF 序号书签；校验会额外检查标题/题注是否真正使用自动编号、是否仍有手打编号。
- **表格**：套用模板边框/对齐等表格级格式时，**保留目标表格原有的表格宽度、固定/自动布局、列宽、行高和单元格边距**；数据表默认给第一行加“跨页重复标题行”（模板已标记 1~2 行表头的保留原标记）。
- **安全与可靠性**：未登录访问由路由鉴权拒绝；上传/中间/产出文件分目录保存，支持重复提取、重复套用、重复校验和校验后下载。

## 目录结构

```
dsh-plugin-format-workbench/
├── package.json           声明 dsh.bundle.patch、dsh.client、engines.dsh
├── cordis.patch.yml       向 profile 插入 Host 半边
├── icon.svg / locale/     Plugins 页面显示元数据
├── lib/index.js           Host 半边：/tanming-format 静态页 + Python 引擎 API
├── lib/client.js          浏览器半边：左侧导航入口 + 主区 iframe
├── web/                   工作台 GUI（index.html / style.css / app.js）
└── scripts/               report-format 引擎（extract / apply / verify + _lib）
    ├── apply_format.py / extract_format.py / verify_format.py
    └── _lib/
        ├── roles.py        角色识别（含公式/清单/附件/附录）
        ├── profile.py      角色格式画像 + 分部提取入口
        ├── writer.py       样式/分节/编号/题注套用
        ├── parts.py        报告分部识别与套用（页面/页眉页脚/封面/表格）
        ├── requirements.py 补充要求（缺失兜底，模板优先）
        ├── ooxml.py        OOXML 底层（含 run 级直接格式与公式文本）
        └── ...             编号、题注、图片、列表、单位等
```

## 常用选项

界面「排版选项」与对应 CLI 参数：

| 功能 | 界面选项 | CLI 参数 | 默认 |
|---|---|---|---|
| 套用范围 | 全文/目录起/目录后 | `--scope all\|from-toc\|after-toc` | all（界面）/from-toc（引擎） |
| 封面 | 保留原封面（另存样式）/按范本封面重排 | `--cover-mode preserve\|template` | preserve |
| 封面另存样式 | 开/关 | `--no-cover-styles` | 开 |
| 页面设置 | 开/关 | `--no-apply-page-setup` | 开 |
| 页眉页脚 | 开/关 | `--no-apply-header-footer` | 开 |
| 提取时补齐缺失项 | 提取按钮旁开关 | `--no-supplements` | 开 |
| 奇数/偶数页页眉文字 | 文本框（留空沿用范本/补充默认） | `--header-odd-text` / `--header-even-text` | 范本文字 |
| 表格级格式 | 开/关 | `--no-apply-table-format` | 开 |
| 表格样式 | 按范本/三线表/保持原样 | `--table-style template\|three-line\|keep` | template |
| 目录样式 | 按模板分级/对齐正文/保持原样 | `--toc-style template\|body-like\|keep` | template |
| 标题/题注自动编号 | 开/关 | `--number-headings` / `--number-captions` | 开 |
| 题注上级编号 | 按模板自动域/固定编号 | `--caption-chapter auto\|literal` | auto |
| 正文两端对齐 | 开/关（开启时强制 both） | `--body-align both` | 开（界面） |
| 页码从正文起 | 开/关 | `--page-number-from-body` | 开 |
| 题注格式/西文字体 | 目前走格式档案/API | `--caption-style center-bold\|keep`、`--en-font` | center-bold / Times New Roman |

API 的 `options` 对象支持同名 camelCase 字段：`coverMode`、`captureCoverStyles`、`applyPageSetup`、`applyHeaderFooter`、`applyTableFormat`、`tableStyle`、`headerOddText`、`headerEvenText`、`captionStyle`、`enFont` 等。

## 引擎接口

```text
extract_format.py <src.docx> -o spec.json [--kind document|template]
apply_format.py   <target.docx> --spec spec.json [选项...] -o out.docx
verify_format.py  <out.docx> --spec spec.json [--json report.json] [选项...]
```

- 模板优先：`extract_format.py` 识别出的 `roles`、`parts` 直接来自范本；范本里没有的角色/分部才由 `requirements.py` 补齐（`spec.supplement.applied` 和 `spec.warnings` 中逐条列出）。
- 公式识别为 `公式` 角色：独立 OMML 公式段（正文中只剩公式或公式编号）会被识别；行内公式仍留在正文。
- 套用页眉页脚时：只按文本/域/边框/制表位重绘，页眉页脚里如果有图片或表格会在识别时给出警告（当前版本不搬运图片/表格）。
- 校验会输出 `parts.checks`（页面设置/页眉页脚/表格格式），并在 `problems` 中报告不一致。
- 校验会输出 `numbering.checks`（标题自动编号、题注 SEQ/上级编号域），发现仍需手打编号或没有自动编号的标题/题注会在 `problems` 中列出。

## 依赖

- Python 3.10+ 与 `lxml`。DSH 内置 Python 已自带 `lxml`，无需额外安装。
- 套用阶段固定加 `--no-refresh-fields`：DSH 内置 Python 没有 `pywin32`，关闭 COM 刷新后仍会置 `updateFields`，由 Word/WPS 打开时自动刷新目录与页码。
- `.doc` 旧格式请先用 Word/WPS 另存为 `.docx`（`.doc → .docx` 需要 COM + pywin32）；界面已在上传前拒绝 `.doc` 并给出提示。

## 当前限制

- 页眉页脚中的图片/图形、表格不会重绘，只生成文本段落；遇到时会给出提示。
- 图和表清单目前是“范本/文档已有则识别并套用格式”，不会在目标文档中凭空新建清单；是否保留由目标文档内容决定。
- 公式的编号/对齐主要沿用范本格式；不会自动生成公式编号或自动排版复杂公式（OMML 内容原样保留）。
- “按范本封面重排”按段落顺序匹配，要求目标封面与范本封面段落数一致；不一致时保留原封面并提示。
- 目录/题注域的真正页码更新仍依赖 Word/WPS 打开时刷新（DSH 内置 Python 无 COM）。
- 正文交叉引用的编号前缀仍按套用时的编号写入（WPS 在含 REF 域段落里不重新应用 STYLEREF 的 `\* ARABIC`）；插入/删除章、节后建议重新套用。题注本身的上级编号已使用 STYLEREF 自动域。
- 篇/章两级结构或关闭“标题自动编号”时，题注上级编号会回退为固定值并给出提示；也可显式选择 `literal`。
- 题注样式按模板识别：模板的 `图2.1-1`（二级标题前缀 + `-`）与 `图3.1.1`（二级标题前缀 + `.`）都支持；模板识别不到的旧规范默认按章 `图1-1`。当模板的二级及以下标题使用中文编号（第一节/一、）时，为避免 WPS 对 STYLEREF 的阿拉伯数字转换失真，题注的**数字前缀（如 1.1）按套用时的编号固定写入，SEQ 序号仍自动**；插删章节后建议重新套用。
- 已含域的题注不会被再次改写（避免破坏已有交叉引用）；需要修复时请从仍为手打编号的源文档重新套用。
- 图表清单条目、附件/附录标题和公式编号目前不是自动域，保留原文写法。
- 补充要求来自整理稿，仍是不完整版本；界面会标明哪些项来自补充要求，便于后续替换为正式规范。

## 安装与生效

把本插件安装进 DSH profile 后（`package.json` 的 `dependencies` 加 `link:` 依赖、`dsh.profile.bundles` 加包名），重启 DSH 即可在左侧导航看到「格式排版」。

- `scripts/` 下的 Python 引擎每次请求由 Host 重新启动解释器，修改后通常下一次点击即生效。
- `lib/index.js` 的 Host 路由/文件目录/新选项需要 DSH 重启（或 Host 热重载生效）；`web/app.js`、`web/style.css` 由 `/tanming-format` 直接读取，刷新页面/重新打开工作台即可看到界面更新。
