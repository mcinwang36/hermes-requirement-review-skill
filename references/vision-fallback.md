# vision_analyze 失败时的降级策略

## 现象

在 DeepSeek v4 Pro 上，`vision_analyze` 对 PNG 图片（尤其是从 docx 提取的流程图）可能返回 400 错误：

```
Error code: 400 - {'error': {'message': 'Failed to deserialize the JSON body into the target type: messages[0]: unknown variant `image_url`, expected `text` at line 1 column 230194', 'type': 'invalid_request_error'}}
```

**根因：** DeepSeek v4 Pro 的 API 不支持 `image_url` 格式的消息体，只接受 `text` 类型。这不是图片格式/大小问题，是 provider 层面的限制。

## 应对策略（需求评审 skill 场景）

当 `vision_analyze` 失败时：

1. **不阻塞、不重试** — 这不是临时错误，是 provider 限制
2. **在"流程"维度标注工具限制** — 记录为"流程图存在但未能分析（模型限制）"
3. **继续基于文字评审** — 不要等待或反复尝试
4. **将流程图分析加入验证行动** — 作为后续验证项（如"补充流程图人工审查"）

## 通用降级规则

任何需要图片分析的场景，`vision_analyze` 失败时：

| 场景 | 降级方案 |
|------|----------|
| 需求评审中的流程图 | 继续文字评审，将流程图分析列为后续验证行动 |
| 截图/UI 评审 | 要求用户提供文字描述或使用浏览器工具重新获取页面结构 |
| 图表/数据可视化 | 从文档文字中提取数据表格，用文字分析替代 |

## 注意事项

- **不要把 `vision_analyze` 失败记录为"这个工具不能用"** — 这只对特定 provider/模型组合成立，换模型可能就好
- **不要硬编码重试次数** — provider 限制不会因重试改变
- **在评审报告中明确说明** — 让读者知道流程图未经过 AI 分析
