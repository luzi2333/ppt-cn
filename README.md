# ppt-cn

一个 Claude/DSH 技能：**做中文 PPT 时，别写成 AI 那种腔。**

产出物是真的 `.pptx`——在你自己的 PowerPoint 里开着，逐页能改，能直接发出去。

不是网页 PPT，不是 HTML 翻页，不是把十几张图拼成一个文件。

---

## 它解决什么

AI 做出来的 PPT，问题很少在"唔，这词儿不对"。多数是这四种：

| 症状 | 长什么样 |
|---|---|
| 每页都在制造记忆点 | 13 页 13 个金句，读起来像广告文案 |
| 反转句式用上瘾 | 「不是选错了服务端，而是根本没装对 Java」 |
| 凑数字 | 标题写「七个坑」，你数不出七个 |
| 编细节 | 「照着 2019 年那篇教程装的」——当事人一眼看出这不是他 |

这个技能把上面这些写成了可执行的规矩，外加一套自查流程。

**最能说明它立场的一句话：** 去 AI 味的正确动作不是删，是换成真的。

---

## 它长什么样

![三张卡片](docs/screenshots/01-cards.png)

![代码页](docs/screenshots/02-code.png)

![链路图](docs/screenshots/03-canvas.png)

![四宫格](docs/screenshots/04-grid.png)

（图来自用这个技能做的两份真实稿子：《如何开我的世界服务器》和《Python 入门》。都是六种预设主题里的成品，没另做美化。）

---

## 装

这个仓库有两种身份，装法看你有没有用 DSH：

### A. DSH 里当插件装（推荐）

```bash
# npm 源
dsh plugin --profile desktop add dsh-ppt-cn
# 或 GitHub 源
dsh plugin --profile desktop add github:<你的名字>/ppt-cn#v0.1.0
```

装完**退出并重新打开 DSH 桌面版**。技能会随插件一起注册，和内置技能一样能被自动调用。

在 DSH 插件市场里搜 `ppt-cn` 也行（收录后）。

### B. 当裸技能装（不装插件时）

```bash
cd ~/.dsh/skills                              # Windows: C:\Users\<你>\.dsh\skills
git clone https://github.com/<你的名字>/ppt-cn.git _ppt-cn-tmp
mv _ppt-cn-tmp/skills/ppt-cn ./ppt-cn
rm -rf _ppt-cn-tmp
```

说人话：**克隆下来，把 `skills/ppt-cn/` 那个文件夹单独拷进 `~/.dsh/skills/`**，其余文件（`lib/`、`package.json`）不需要。

用户自己装的技能优先级高于插件带的（rank 不同），两个都装也不冲突，用你自己那份。

### 验证

新建一个会话，说「帮我做一份 PPT」，看它有没有先问你「这份给谁看」。问了就是装上了。

---

## 前置要求

这一条得说清楚，不然你装完发现不能用：

| 需要 | 说明 |
|---|---|
| **DSH 桌面版** | 技能调的是 `office_*` 工具（office_open / office_edit / office_render / office_save），这些工具直接驱动你机器上真实的 PowerPoint。别的 harness 里没有这套工具。 |
| **Microsoft PowerPoint** | Windows 或 macOS 都行，得是能装 Office 插件的正经版本。WPS 名义上兼容，没实测。 |
| **Python 3.9+** | 只有 `scripts/scan.py` 用到，需要 `pip install python-pptx`。不跑扫描的话可以不装。 |

**用不了的情况**：Claude Code / Cursor / 网页版 ChatGPT 里没有 `office_*` 工具，这套工作流跑不起来。但 `references/text-rules.md` 和 `references/mistakes.md` 是纯文字规矩，那些环境里可以只读这两个文件，让模型自己遵守。

---

## 怎么用

不用记触发词。说到这些它就自己来：

> 做一份 PPT / 幻灯片 / 演示文稿 / 汇报 / 分享 / 讲义 / 复盘
> 这文案 AI 味太重 / 像人写的 / 标题太刻意

它会先问一句「这份给谁看」，因为三种答案对应三套写法：

- **发出去给人照着做**（教程、分享、论坛）→ 标题全是名词，一个"我"都不要
- **自己的复盘**（内部复盘会）→ 标题可以有判断，"我"是全部价值
- **汇报 / 答辩 / 提案** → 结论式陈述句，「客运量超过 2019 年高点」

然后定主题、出页、写文案、渲染自查、保存。

---

## 里面有什么

```
package.json            插件清单：dsh.bundle.patch 指向 cordis.patch.yml
cordis.patch.yml        Host 半边注册
lib/index.js            约 70 行，只做一件事：把 skills/ 注册进 ctx.skills
skills/ppt-cn/          ← 技能本体，裸技能装法只需要这一个目录
  SKILL.md              主流程：定主题 → 写标题 → 出页 → 写文案 → 自查 → 交付
  references/text-rules.md  13 条语言黑名单：词、句式、结构、节奏、判据
  references/mistakes.md    九个真实的翻车记录（越权改标题、把"下限"当"配比"）
  references/tooling.md     office_* 实操：kind 怎么选、canvas 坐标、删 callout 的坑
  scripts/scan.py           扫成品：AI 词、反转句式、字数是否太均匀、备注覆盖率
docs/screenshots/       市场详情页用的四张图（screenshots.json 列了顺序）
icon.png / icon-180.png 图标
```

### scan.py

```bash
pip install python-pptx
python skills/ppt-cn/scripts/scan.py 你的文件.pptx
```

输出示例：

```
[L1 绝对禁用] 0 处  ✓
[句式] 0 处  ✓
[标题]
    p7   七个坑   ← 含数字 → 真能数出来吗
[字数] 均值 144 标准差 56 变异系数 0.39  ✓ 有起伏
[备注] 13/13 页（100%）  ← 超过 60%，不是每页都值得说
[占位符] 3 处  ← 交付前列给用户
```

最后那两条是它最有用的地方——这两个毛病肉眼很难发现，因为它俩都**看起来很正常**。上一份稿子就是 100% 每页都有备注，被扫出来的。

---

## 上架 DSH 插件市场（维护者看）

市场是 [dsh-m](https://github.com/iasiv5/dsh-m)，但**投稿不是投给它**——它的社区目录来自 [awesome-dsh-plugin](https://github.com/awesome-dsh-plugin/awesome-dsh-plugin)，一个插件一个 YAML。

三步，缺一步就搜不到：

**1. 仓库准备**（一次性）

- GitHub 仓库的 About → Topics 加上 **`dsh-plugin`**（CI 会查，没有直接挡）
- 仓库存在满 1 天再投（CI 自动查）
- `icon-180.png` 要是 GitHub 托管的位图，别用 SVG 别用第三方图床
- 根目录的 `screenshots.json` 里列的图都得真实存在

**2. 发版**（两条路市场都吃）

```bash
# A. npm：市场条目 source=npm，装时装最新精确版
npm publish --access public

# B. 只发 GitHub：市场条目 source=github，装时锁 commit SHA
git tag v0.1.0 && git push origin v0.1.0
```

不发 npm 也能收录，只是市场里没有下载量数字。

**3. 提收录 PR**

`docs/awesome-dsh-plugin/USERNAME__ppt-cn.yml` 已经备好了，把 `<你的GitHub用户名>` 换掉，然后：

- 文件放进 awesome-dsh-plugin 的 `data/plugins/`，名字必须是 `<owner>__<repo>.yml`
- 一个 PR 只加这一个文件（每个 PR 最多 3 条）
- 描述会被维护者对着代码核，别写营销词

合并后 dsh-m 下次同步就能搜到。**别拿市场页面判断发布成不成功**——PR 合并、目录重建都有延迟，以 `npm view dsh-ppt-cn version` 为准。

---

## 这份东西的边界

- **只管中文 PPT。** 英文 PPT 的"AI 味"是另一套特征（`delve into`、`In today's fast-paced world`、三段式排比），这里没收。
- **规矩是从两个真实项目里磨出来的**，一个 Minecraft 开服复盘、一个 Python 入门。样本不多，可能还有没覆盖到的坑。
- **主题是预设的六个**（academic / slate / ink / paper / night / graphite）。要别的风格得改 `references/tooling.md` 里的 theme 参数。
- **不负责"好看"。** 它管的是别写假话。版式能不能上台面，取决于主题和你调的重点色。

---

## 参考

- 语言规矩的源头：用户自己攒的一份「AI 腔黑名单」，这份技能是它的可执行版
- 反面教材：`references/mistakes.md` 里九条，全是真的踩过

## License

MIT。随便用、随便改、商用也行，出事别找我。
