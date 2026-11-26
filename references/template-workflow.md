# 参考稿制模板

引导用户上传有权复用的模板或参考 `.pptx`。已经确认过的 ThemePack 直接从保存目录复用。用代表页选定要保留的封面、目录、章节过渡、正文标题、页脚和结束页。参考稿中的正文表格、论文图和示例段落通常属于内容。正文沿用项目的可编辑图文、三点、表格和图表版式。

```text
node "<skill>/scripts/run-cli.mjs" template inspect --input "参考稿.pptx"
node "<skill>/scripts/run-cli.mjs" template build --input "参考稿.pptx" --mapping "my-theme.mapping.json" --out-dir "templates/my-theme"
```

从检查结果和参考页的本地预览准备映射。使用实际播放页号 `page`，用 `shapeId` 标记原生对象。按原有层级挑出需要的形状、文字、图片和组合。不要把整页预览图拿来做模板背景。标题、编号、章节行等动态文字应绑定到现有原生文本框。对于转曲文字或引擎无法复制的对象，使用原生文本／几何重建，或复用现有正文布局。保留的设计差异应随模板说明。

若安全检查报告外链、嵌入文件或其它不支持的关系，使用清理后的本地参考副本再检查。静态设计可以用同色、同位置的原生形状和文字重建。

## 处理 LOGO

- **参考稿有获准复制的 LOGO**。在原本出现的页面保留其原生对象和位置。独立对象或整个 LOGO 组合用 `keepShapeIds` 和 `brand.shapeId` 保存。继承自版式或母版的原生对象分别用 `layoutShapeIds` 或 `masterShapeIds` 保存。预览和正式渲染用 `--logo-mode template`，直接沿用。
- **参考稿没有可用 LOGO**。询问用户是否上传专属 LOGO，支持 PNG、JPEG、WebP 或 SVG，最大 5 MiB。与用户确认所需页面和位置，在映射中为这些页面写入 `brand.box`，用 `--logo-mode upload --logo "<文件>"` 预览。未经授权或用户要求更换、去掉的标识，应从保留对象中移除，包括母版和版式。标识与背景合成且无法单独移除时，重建受影响的背景区域。用户选择无 LOGO 时用 `--logo-mode none`。

## 编写映射

最小示例。实际 ID 以对应源文件的检查结果为准。

```json
{
  "id": "my-theme",
  "name": "我的学术汇报模板",
  "version": "1.0.0",
  "pages": {
    "cover": {
      "sourceSlide": 1,
      "keepShapeIds": [2, 3, 5],
      "bindings": { "title": { "shapeId": 3, "mode": "replace-entire" } },
      "brand": { "shapeId": 5 }
    },
    "body": {
      "sourceSlide": 4,
      "keepShapeIds": [7, 9, 13],
      "bindings": {
        "title": { "shapeId": 7, "mode": "replace-entire" },
        "page-number": { "shapeId": 13, "mode": "replace-entire" }
      }
    }
  }
}
```

- `cover`、`contents`、`section`、`body`、`end` 是通用页面角色。目录可提供 `contents-3` 等明确项数的版本。完整章节导航可提供 `section-3-active-1` 等带总项数和高亮行的版本，动态行用 `item-1`、`index-1` 绑定。其它数量使用通用章节页或现有确定性版式，保留内容。
- 通用槽位包括 `title`、`subtitle`、`guide`、`guide-label`、`institution`、`presenter`、`supervisor`、`date`、`section-index`、`section-label`、`navigator-heading`、`body-index` 和 `page-number`。可用 `descendantShapeId` 绑定组合内的文本对象。固定标签与动态文本在同一框时，可用零起始 `runIndex` 配合 `replace-run` 或 `replace-run-tail`。
- `layoutShapeIds` 和 `masterShapeIds` 只列获准保留的继承装饰。合并到同一母版或版式的对象会影响引用它的页面。动态品牌槽优先选独立的顶层对象，也可用 1280×720 逻辑画布中的 `brand.box` 声明空槽。需要换去母版里的原品牌时，避免把原品牌放进平台继承列表。
- 当前模板支持 16:9。可在映射的 `tokens` 提供完整样式，沿用 [样式结构示例](../runtime/themes/academic-neutral/tokens.json)，按参考稿设置字体、颜色、正文区域和标题安全区。没有显式 tokens 时，制模板命令从正文顶层标题提取标题框和首个文字样式，正文主题色使用随包的示例值。

## 提交预览并按反馈调整

构建后保留完整 ThemePack。可参照 [示例 SlidePlan](../examples/synthetic.slide-plan.json)，用预期语言的合成文字制作可编辑预览，覆盖有代表性的封面、章节、正文和结束页。按实际需求选择语言和 LOGO 选项。

```text
node "<skill>/scripts/run-cli.mjs" render --input "模板预览.slide-plan.json" --theme-pack "templates/my-theme" --output "模板预览.pptx" --language chinese --logo-mode template
```

重开核对原生对象和 LOGO 后，把预览交给用户，说明哪些元素沿用、哪些通过原生对象重建。用户提出修改时，调整映射和 LOGO，写入新的模板草稿目录并重新交预览，等待确认后再开始逐页内容拟稿。

用户确认后，交付核准的模板目录供后续直接使用。其 manifest 按相对路径引用净化对象壳，provenance 记录源页、绑定和哈希。参考稿和生成的模板资产留在用户的授权范围内。
