# `commercial-pptx-studio` Promptfoo 回归评测骨架

本目录基于 [`promptfoo/promptfoo`](https://github.com/promptfoo/promptfoo)（MIT License）提供提示词与 `deck_spec.json` 回归评测基线：

- **`evals/assert_deck_spec.js`**：零外部依赖的确定性校验器，既可作为 Promptfoo JS 断言运行，也可单独对任意 `deck_spec.json` 跑本地校验：
  ```bash
  node evals/assert_deck_spec.js /path/to/deck_spec.json
  ```
- **`evals/promptfooconfig.yaml`**：针对 `S02-D` / `S07` / `S16` 与新增图解原子（`funnel` / `swimlane` / `cycle`）的提示词回归测试模板（不含任何 API Key）。如需完整运行 LLM 评测：
  ```bash
  npx promptfoo@latest eval -c evals/promptfooconfig.yaml
  ```
