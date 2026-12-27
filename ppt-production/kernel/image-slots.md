# 图片槽与半自动填充

权威范围：图片槽 JSON 规范、半自动填充流程、自动化边界。
配图政策、许可、配额以 `asset-policy.md` 为准（本文只引用，不重复）。

## 什么时候做

**方案里定了要用图才做**（配图是可选美学项，见 `asset-policy.md` §1）；方案写「不用图」就跳过本文。

内容冻结后、Gate 3.5 美化 pass 前。先列槽（每页标 `无图 / 切图 / 图标 / 纹理`），再决定每页「加图 / 加图标 / 信息重构 / 留白」。

## 图片槽 JSON

```json
{
  "deck": "<成品文件名>.pptx",
  "slots": [
    {
      "slide": 0,
      "role": "cover",
      "asset": "images/scene/<asset_id>.jpg",
      "frame": [0, 0, 1280, 720],
      "opacity": 0.12,
      "z": "back",
      "caption": ""
    },
    {
      "slide": 7,
      "role": "closing",
      "asset": "images/scene/<asset_id>.jpg",
      "frame": [0, 0, 700, 720],
      "opacity": 0.25,
      "z": "above-first",
      "caption": ""
    }
  ]
}
```

字段：

- `slide`：0-based；
- `asset`：相对 `~/DesignAssets` 的路径（真实 id 查 `manifest.json` / `asset_search.py`）；
- `frame`：px；
- `opacity`：0–1；
- `z`：`back`（到最底层）或 `above-first`（深色底块之上、文字之下）；
- `caption`：需要图注时写；没有就空。

示例文件：`scripts/image_slots.example.json`。

## 半自动填充流程

1. 读取 slot JSON；
2. 对每个 slot 调 `put_image`（本地 approved 素材，不用网络 URL）；
3. 调 `apply_ops`：`setPictureOpacity` → `reorderElement back` → 若 `z=above-first` 再 `reorderElement forward` 一次；
4. 结构检查（`check_deck` 或 `audit()`）；
5. 渲染该页 PNG，人工看是否压字 / 过淡 / 像装饰边；
6. 不合格就换素材、降透明度或撤回，不整册重做。

## 硬规则（引用）

- 用到的外部图先核许可与署名（approved 素材或明确许可的外部图）→ `asset-policy.md` §3；
- 张数与透明度按方案阶段定的配图方案 → `asset-policy.md` §5；
- 生成图必须标「示意图」、**不得带文字**（不烧字 PNG）；不伪造实拍 / 人物 / 数据；
- 图片不能替代信息结构；空区 >30% 先信息重构；
- 插入后必须结构检查 + 渲染，不能只看插入成功。

## 自动化的边界

- 可以自动：读取 slot、插入、透明度、z-order、导出预览。
- 不能自动：判断「这张图是否合适」「是否像图库拼贴」「是否压住语义」。
- 因此是「半自动」：脚本做重复动作，主线做审美判断。
