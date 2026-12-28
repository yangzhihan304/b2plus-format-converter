# postprocess（预留，v1 未启用）

这里是后处理管线接口，v1 注册列表为空：

- **不做任何 AI 功能**：图片描述、转写摘要、OCR 后处理、翻译、摘要卡片、AI 抠图、对话式操作。
- **不联网**、不保存 API key；设置页只有灰掉的“AI 服务（未启用）”占位。
- 以后要加：在本目录新建模块，继承 `PostProcessor`，实现 `available()` / `is_enabled(config)` / `run(outputs, options)`，用 `@register` 注册；需要联网的必须在设置里显式开启并写日志。
