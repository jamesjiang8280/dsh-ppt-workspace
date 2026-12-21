# dsh-ppt-workspace

[GitHub 仓库](https://github.com/jamesjiang8280/dsh-ppt-workspace) · [问题反馈](https://github.com/jamesjiang8280/dsh-ppt-workspace/issues)

**对话式演示文稿工作台** — 在 DeepSeek Harness 里用聊天生成、修改并导出一份可编辑的 PPTX。

它把“豆包式”的演示文稿体验拆成两个互相配合的部分：

- **对话**仍由 DSH 原有聊天窗口承担。插件注册 `ppt_deck` 工具，模型在聊天中直接创建、改页、换版式、调整配色和导出。
- **工作台**出现在右侧栏。它实时显示同一份演示文稿：左侧缩略图、中间 16:9 画布、下方页面操作、顶部导出；双击或聚焦后按 Enter/F2 即可直接编辑文字。输入框里的“告诉 AI 你想怎么改”会把指令发回当前对话，AI 的修改会立刻反映到画布。

## 打开方式

1. 安装并在 **插件** 页启用本插件后，打开任意会话。
2. 点击右侧栏顶部的 **＋** 后再选 **演示文稿**。输入框下方不再显示常驻的演示文稿入口。
3. 在左侧对话里说“帮我做一份 … 的 PPT”，或直接在工作台底部输入要求。当该页面的工作台监视到本会话出现了新演示文稿、且右侧还没有打开本工作台时，会自动打开它；手动关闭后不会反复弹出，可从右侧栏入口再次打开。

工作台中的操作：

- 双击标题、正文、卡片、时间线、数据、对比栏或署名文字直接编辑，也可以 Tab 聚焦后按 Enter/F2；标题、小标题、标签等单行字段按 Enter 提交，正文等多行字段按 Enter 换行；点击别处提交，Esc 取消。
- `＋` 选择版式新增一页，另有复制、删除、上移、下移。
- 缩略图支持多选：单击选中一页，Shift 连选连续范围，Ctrl（Windows）/⌘（macOS）逐项切换；选中多页后，垃圾桶按钮会批量删除选中的页面。多选时复制、上移、下移会暂时禁用。
- 拖动缩略图即可调整页面位置；从已选中的任意一页开始拖动时，会一起移动当前多选的所有页面，并在目标位置显示插入线。
- 顶部切换配色、进入演示（← / → 翻页，Esc 退出）、导出 PPTX。
- 导出会写入当前工作目录的 `<演示文稿标题>.pptx`，并通过浏览器下载。

## 输入框技能入口

输入框工具栏（加号与工作区模式选择器之后）新增 **技能** 按钮。单击它会打开 DSH 内置的技能候选菜单（与输入 `/` 后出现的“技能”分组相同），列出当前会话可用的全部技能；选择一项后会在输入框中插入 `/技能名 `，按回车发送即调用。命令、技能与引用仍使用 DSH 原生机制。

## 模型侧工具

`ppt_deck` 的动作：`create`、`read`、`update_slide`、`add_slide`、`delete_slide`、`delete_slides`、`duplicate_slide`、`move_slide`、`reorder_slides`、`set_theme`、`set_title`、`export`。批量删除使用 `delete_slides`，并传入 1 起始的 `slide_numbers` 数组；整份重排使用 `reorder_slides` 并传入全部页面 ID 的新顺序。演示文稿以结构化的版式描述，而不是整页截图，因此导出的文本和形状在 PowerPoint、Keynote 或 WPS 中仍可编辑。

九种版式：

| 版式 | 用途 | 主要字段 |
| --- | --- | --- |
| `cover` | 封面 | `eyebrow`、`title`、`subtitle`、`meta` |
| `section` | 章节页 | `eyebrow`、`title`、`subtitle` |
| `bullets` | 边缘留白的要点页 | `title`、`subtitle`、`bullets[]` |
| `cards` | 2–4 个并列模块 | `cards[{tag,title,body}]` |
| `timeline` | 2–5 步时间线 | `steps[{tag,title,body}]` |
| `metrics` | 2–4 个大数字 | `stats[{value,label,note}]` |
| `two-column` | 左右对比 | `left/right{title,bullets[]}` |
| `quote` | 引言页 | `quote`、`attribution` |
| `closing` | 结束页 | `title`、`subtitle` |

可用的配色主题：`forest`（默认）、`navy`、`sand`、`ink`。所有页面共用一个主题，保证整套演示文稿一致。

## 数据与位置

- 会话内的当前演示文稿保存在会话原工作区的 `.dsh/ppt/<sessionId>/deck.json`，这样切换会话工作目录不会丢失文稿。它是可重建的中间状态，不是用户文档；需要分享时导出 PPTX。
- 导出的 PPTX 位于当前工作目录或工具 `export` 指定的工作区内路径。
- 工作台、工具和 HTTP API 共用同一个服务实现与同一份磁盘状态，因此直接改字和 AI 改页不会相互覆盖：界面改动带版本校验，发生冲突会刷新到最新版本。
- 没有任何内容发往外部文档服务。发给 AI 的修改指令与其他 DSH 对话一样，会经过当前配置的模型提供商。

## 限制

- 只有九种结构化版式，不提供任意形状的拖拽画布、图片排版、图表对象或动画编辑。
- 每个会话只有一份当前演示文稿；新建会替换当前文稿。
- 预览由同一结构在浏览器中用 HTML/CSS 绘制，PPTX 由 pptxgenjs 绘制；两者版式一致但字体回退和行距可能因本机字体略有差异。长文本在预览中可能被裁切，工具侧会尽量收缩字号。
- 工作台的空白新建和“添加页”会用当前界面语言生成起始内容；模型通过 `ppt_deck` 新增且未提供文案时使用的兜底占位文字以中文为主。
- 需要 DSH 0.3.0-rc.2 的右侧栏标签 API 与 `ctx.sessionController.prompt`。

## 安装

### 从 GitHub 克隆

```sh
git clone https://github.com/jamesjiang8280/dsh-ppt-workspace.git
cd dsh-ppt-workspace
npm install
```

然后在 DSH 的 **插件** 页选择 **添加插件** 并指向该目录，或让支持插件的 Harness 以 bundle 方式安装。`cordis.patch.yml` 会插入一行 `ppt-workspace`。

### 本地目录

在插件目录运行 `npm install`，再在 DSH 的 **插件** 页添加这个目录。

## 构建与验证

项目没有前端打包步骤，`index.js` / `client.js` 直接由 DSH 加载。

```sh
npm install
npm run verify        # 语法检查 + 7 项自动化测试
npm pack              # 可选：生成 dsh-ppt-workspace-0.1.0.tgz 安装包
```

## 示例

[examples/demo-deck.pptx](examples/demo-deck.pptx) 是插件生成的 9 页示例，覆盖全部九种版式。它同时也是一份可编辑的 PowerPoint 文件。

## 配置

`config` 目前支持：

```yaml
autoExportCreate: true   # create 动作完成后顺带导出一次；默认 true
```

该配置只能通过 profile 的 `cordis.patch.yml` 覆盖；插件没有独立的设置页面。关闭后，首次创建不会生成 `.pptx`，仍可随时在工作台点击导出或让模型调用 `ppt_deck` 的 `export`。

## 已验证范围

- 在 DSH 0.3.0-rc.2 的本机 web profile 上安装并启用（插件行 `ppt-workspace` 为 active）。
- `ppt_deck` 的 create/read/add_slide/delete_slide/delete_slides/reorder_slides/set_theme/export 已实际调用或在自动化测试中执行；工具描述与路由在自动化测试中覆盖。
- 自动化测试覆盖：工具与 HTTP 路由共用状态、版本冲突、主题切换、页面增删与批量删除、整份重排、提示转发、导出、下载和工作区路径限制（`npm test`）。`npm run verify` 同时运行语法检查与测试。
- 右侧栏标签、侧栏入口和输入框入口均已注册到运行中的 Client 槽位。
- 九种版式的 PPTX 写入与 LibreOffice 本地渲染已检查。
- 运行中浏览器里的视觉/交互细节需要在刷新页面后确认；本机没有可用浏览器控制，因此没有做截图式验收。
