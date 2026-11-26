# SlidePlan 契约

使用现有的页面数组，或以 `{ "slides": [...] }` 包装。每页含 `type` 和 `data`。常用页型为 `cover`、`contents`、`section`、`content`、`reference`、`end`。有目录或章节导航时，目录项和章节标题保持一致。

| 内容 | 字段 |
|---|---|
| 标题和副标题 | `data.title`、`data.subtitle`。封面的英文副标题也接受 `englishTitle` |
| 封面信息 | `presenter`、`institution`、`supervisor`、`date`。模板已定义对应槽位时使用 |
| 目录 | `data.items` 为章节名数组 |
| 正文条目 | `data.items` 为条目数组，文本用 `{"title":"小标题","text":"来自资料的说明"}` |
| 论文原图 | `{"kind":"image","id":"figure-1","src":"figures/figure-1.png","alt":"图的说明","title":"图题","text":"来源支持的解释"}` |
| 表格 | `{"kind":"table","title":"表题","headers":["组别","结果"],"rows":[["A","12.4%"]]}` |
| 图表 | `{"kind":"chart","chartType":"column","title":"图题","labels":["A","B"],"series":[{"name":"读数","data":[12.4,16.2]}]}` |
| 备注 | 页对象的 `notes`，可记具体来源位置 |

图片 `src` 相对于 JSON 所在目录。旧 JSON 若用了论文服务地址，将实际原图准备到本地，再只改渲染副本的路径，保持同一图片 ID。使用能从来源核实的数值与对应单位。表格保留完整的行列，图表标签和每组数值一一对应。

选用三套既有模板时，原有中英文标签、主题配色、封面固定信息和 LOGO 行为继续由模板管理。严重容量问题沿用现有可编辑初稿和页级提示。
