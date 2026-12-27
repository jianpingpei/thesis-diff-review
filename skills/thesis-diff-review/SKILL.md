---
name: thesis-diff-review
description: 交互式论文 DOCX Diff 审阅流程。按轮次在隔离的 candidate.docx 上修改论文，打开侧边栏 Diff 审阅面板逐条核对字符级差异、通过/不通过/放弃修改，保护已通过段落不被误改，并在全部通过后备份写入正式论文。
---

# Thesis Diff Review

使用 `thesis-diff-review` 插件完成安全、可逐条确认的论文 DOCX 修订闭环。

## 标准工作流

1. **创建审阅会话（修改前必做）**
   调用 `prepare_review_session({ docx_path, title })`，获取 `session_dir`、`base_path` 和 `candidate_path`。
   不要直接修改正式论文 `.docx`，所有编辑都只针对 `candidate.docx`。

2. **编辑候选稿**
   在 `candidate.docx` 上完成指定修改，尽量保留原有公式（`<m:oMath>`）、书签、样式与三线表结构。

3. **同步差异并打开侧边栏审阅面板**
   调用 `open_diff_review({ session_dir, round_summary, reasons })`。
   - `round_summary` 用一句中文说明本轮修改范围。
   - `reasons` 可选，为每条修改提供简明理由（支持 `hunk_id` 或 `match` 关键词匹配）。
   - 如果用户只是想查看最近一次会话，直接调用 `open_diff_review({})`。

4. **根据用户反馈多轮迭代**
   用户提交反馈后，调用 `get_review_feedback({ session_dir })` 读取结果。
   - 若存在 `reverted`（放弃修改）项，先调用 `apply_reverted_hunks({ session_dir })` 将其安全还原为 `base.docx` 内容。若返回 `manual_reverts`，再按提示手工或用脚本定向处理。
   - 仅针对 `rejected`（不通过）项修改 `candidate.docx`，严禁改动 `approved`（已通过）项（同步时锁守卫会拦截）。
   - 再次调用 `open_diff_review({ session_dir, round_summary, reasons })` 进入下一轮核对。

5. **全部通过后写入正式论文**
   确认 `pending`、`rejected`、`reverted` 均为 0 后，调用 `finalize_review_session({ session_dir })`。
   工具会校验正式论文未被外部修改，自动备份原文档为 `备份_review_<session_id>_修改前.docx`（位于文档同级目录或 `修订稿/` 子目录），再原子覆盖正式文档。
   最后按返回的 `suggested_commands` 执行目录/PDF 同步与验收脚本。
