# office_* 做 PPT 的实操手册

工具是 `office_open / office_read / office_edit / office_render / office_save`。
**不要**用 python-pptx、不要用 Univer、不要写 HTML——文件在用户真实的 PowerPoint 里打开，改动实时可见。

---

## 基本节奏

```python
office_open({app:"ppt", path:"D:\\out\\名字.pptx"})        # 不存在的路径会创建
office_edit({app:"ppt", ops:[{op:"theme", ...}]})          # 只设一次
office_edit({app:"ppt", ops:[{op:"slide",...}, {...}]})    # 一次 6–7 页
office_render({app:"ppt", overview:true})                  # 看整体
office_render({app:"ppt", slide:7})                        # 看单页
office_save({app:"ppt"})                                   # 不存等于没做
```

一次 ops 最多 7–8 条比较稳，太多容易超时。

---

## theme（开头设一次，之后不能改）

```python
{op:"theme", name:"academic", primary:"#306998", accent:"#B45309",
 corners:"square", cards:"outline", marks:"square", transition:"fade"}
```

| 参数 | 取值 | 说明 |
|---|---|---|
| `name` | academic / slate / ink / paper / night / graphite / ocean / forest / crimson / sepia / chalk / plum | 见 SKILL.md 主题表 |
| `primary` | `#RRGGBB` | 标题、序号、主色块 |
| `accent` | `#RRGGBB` | 强调、第二个序号。**白底上必须压暗**，亮黄只能当色块 |
| `corners` | soft / square / round / pill | square = 学术、工程 |
| `cards` | soft / outline / shadow | outline = 细边框、干净 |
| `marks` | square / dot / dash / triangle | 要点前的小标记 |
| `section` | solid / side / band / number | 章节页样式，不写就随机 |

---

## slide kind 速查

每个 kind 都是一页成品：自动排版、配色、页码、动画。**不需要自己摆框。**

```python
{op:"slide", kind:"cover", kicker, title, subtitle, meta, note}     # note 会被忽略
{op:"slide", kind:"agenda", kicker, title, points:["..."]}
{op:"slide", kind:"bullets", points:[{head, text}]}                 # 最多 5 条
{op:"slide", kind:"cards", cards:[{head, text, icon, value}]}        # 2–6 张
{op:"slide", kind:"process", steps:[{head, text}], callout}          # 最多 5 步
{op:"slide", kind:"code", code, language, points:[{head,text}]}      # 8–16 行最好
{op:"slide", kind:"table", data:[[表头...],[行...]]}                 # ≤ 8 行
{op:"slide", kind:"grid", rows:[[part, part], [part]], edges, callout}
{op:"slide", kind:"canvas", items:[...], edges:[...]}                # 960×540 自由摆
{op:"slide", kind:"compare", left:{head, points}, right:{head, points}}
{op:"slide", kind:"summary", points:[{head, text}]}                  # 2–4 条，第一条突出
{op:"slide", kind:"stats", stats:[{value, unit, label}]}
{op:"slide", kind:"timeline", steps:[{when, head, text}]}
{op:"slide", kind:"quote", text, by}
{op:"slide", kind:"closing", title, subtitle}
```

通用字段：`kicker`（标题上方小字）、`notes`（演讲者备注）、`callout`（页脚一句）、`at`（插入位置）、`title`。

文字里 `**加粗**` 会上强调色，`$...$` 变公式。

**`compare` 的颜色语义**：左边是 primary（推荐做法），右边是 accent（警告）。别放反。

---

## grid：不写坐标的排版

```python
{kind:"grid", title:"四种容器", rows:[
  [{type:"card", head:"list　[1, 2, 3]", text:"..."},
   {type:"card", head:"tuple　(1, 2, 3)", text:"..."}],
  [{type:"card", head:"dict　{a: 1}", text:"..."},
   {type:"card", head:"set　{1, 2, 3}", text:"..."}]
]}
```

part 的 type：`text / heading / card / stat / chart / image / formula / table / bullets / steps / callout / quote / panel / node / icon / line / space / stack`。
`span` 控相对宽度（默认 1），`stack` 在格子里上下堆。

链路图用 `node` + `edges`：

```python
{kind:"grid", title:"四层链路", rows:[[
  {type:"node", id:"pc",  text:"朋友的电脑"},
  {type:"node", id:"nat", text:"路由器 NAT"},
  {type:"node", id:"fw",  text:"防火墙"},
  {type:"node", id:"sv",  text:"服务端"}]],
 edges:[{from:"pc",to:"nat",label:"连接"}, {from:"nat",to:"fw",label:"映射"},
        {from:"fw",to:"sv",label:"放行"}]}
```

---

## canvas：精确坐标（只在 grid 排不出来时用）

画布 960×540。标题占顶部 118，**内容区 x 48–912、y 130–494**。

```python
{kind:"canvas", title:"...", items:[
  {type:"text", box:[x,y,w,h], text, size, bold, color, align},
  {type:"node", id:"a", box:[48,180,150,68], text},
  {type:"edge", from:"a", to:"b", kind:"elbow", label:"..."}
]}
```

**踩过的坑**：`box` 是外框，`text` 溢出**不看** box 宽——"Windows 防火墙"塞进 150 宽的框会盖住旁边的"监听 25565"。
节点按 150×70 画，间隔 ≥ 50，同行同高。画完必须 render 看。

---

## 改已经做好的页

```python
office_read({slide:5})            # 拿到形状名："Title" / "Kicker" / "Callout" / "TextBox 18" ...
office_edit({ops:[{op:"set_text", slide:5, shape:"TextBox 18", text:"新文案"}]})
```

- `set_text` 只换文字，字号/位置不动；带 `size` / `bold` / `color` 可以一起改
- `set_shape` 改位置尺寸：`{op:"set_shape", slide:1, shape:"Title", top:160, height:68}`
- `delete_shape` 删形状——**callout 设成空串会留一个空色块，必须连底色板和竖条一起删**
- `delete_slide` / `move_slide` / `reuse_slide` / `set_notes`
- 重排一页的最快办法：`delete_slide` + 重新 `slide` 带 `at: n`。**从后往前改**，否则页号会错位。

**改完一页的模板位置**：`office_render({slide:n})` 看一眼再往下。标题变短了框会留空，副标题要跟着提上去。

---

## 故障

| 现象 | 处理 |
|---|---|
| `PowerPoint is not running. Open the file with office_open first.` | PowerPoint 被关了，重新 `office_open` |
| `0x80048240 Automation rights are not granted` | 连着操作太久，`taskkill /F /IM POWERPNT.EXE` 再 open |
| 渲染出来文字满出框 | 缩短文案，或 `set_shape` 放大框；不要靠缩字号 |
| 页面下半截空着 | 内容太薄——换 kind、加一页、或加 callout/图 |
| 卡片里字少显得空 | 给 text 补一句"什么时候用它"，或加 `value` |

`office_save` 不调用就没有文件。**每轮改完立刻存。**
