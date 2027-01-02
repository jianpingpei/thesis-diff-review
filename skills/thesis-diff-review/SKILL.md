---
name: thesis-diff-review
description: 当用户要逐条审阅 Word 论文修改、打开论文 Diff 面板、处理审阅批注或将已通过的候选稿定稿时使用。在独立 DOCX 副本上修改，展示文字、公式、表格和插图差异，按作者意见回退或返工。
---

# Thesis Diff Review

审阅决定由作者在面板里作出。保留工具返回的 `session_dir`，后续操作显式传入同一目录。作者提供会话编号时，核对编号和目标文档。已有的 Antigravity 会话可从项目的 `修订稿/.review_sessions/` 或 `.review_sessions/` 继续打开。

## 标准工作流

1. **创建审阅会话（修改前必做）**
   调用 `prepare_review_session({ docx_path, title })`，获取 `session_dir`、`base_path` 和 `candidate_path`。
   不要直接修改正式论文 `.docx`，所有编辑都只针对 `candidate.docx`。

2. **编辑候选稿**
   在 `candidate.docx` 上完成指定修改，尽量保留原有公式（`<m:oMath>`）、书签、样式与三线表结构。

3. **同步差异并打开审阅面板**
   调用 `open_diff_review({ session_dir, round_summary, reasons })`。
   - `round_summary` 用一句中文说明本轮修改范围。
   - `reasons` 可选，为每条修改提供简明理由（支持 `hunk_id` 或 `match` 关键词匹配）。
   - 编辑后显式传入 `sync: true`。查看历史或重新打开已审页面时用 `sync: false`。仅查看最近一次会话时可省略目录，Codex 与 Antigravity 各自记录最近会话。
   - Codex 返回 `review_url` 时，优先在内置浏览器中将该本机链接作为可见页面打开，保留页面供作者操作。没有内置浏览器时提供可点击的 Markdown 链接。链接仅供本机作者使用。若宿主已展示原生审阅面板，直接使用该面板。
   - 等待作者反馈。点击「重写」后，作者可直接编辑候选段落。「替换并通过」会写入候选稿并锁定该段。返工前重新读取当前候选稿，保留作者的修改。作者可在提交前编辑返工或定稿提示词。浏览器版需等作者复制并发送后再继续。仅在作者明确要求时定稿。禁止代作者调用 `app_*` 工具进行审批或重写。

4. **根据用户反馈多轮迭代**
   用户提交反馈后，调用 `get_review_feedback({ session_dir })` 读取结果。
   - 若存在 `reverted`（放弃修改）项，先调用 `apply_reverted_hunks({ session_dir })` 将其安全还原为 `base.docx` 内容。若返回 `manual_reverts`，再按提示手工或用脚本定向处理。
   - 仅针对 `rejected`（不通过）项修改 `candidate.docx`，严禁改动 `approved`（已通过）项（同步时锁守卫会拦截）。
   - 回退或返工后调用 `open_diff_review({ session_dir, sync: true, round_summary, reasons })` 进入下一轮核对。

5. **全部通过后写入正式论文**
   收到作者定稿指令后，先调用 `get_review_feedback` 核对会话编号、轮次及文件路径。仅当本轮 `status` 为 `approved`、所有修改均已通过时，调用 `finalize_review_session({ session_dir })`。遇到 `CANDIDATE_CHANGED` 时重新同步并交作者审阅。遇到 `MASTER_CHANGED_EXTERNALLY` 时保留现场，向作者说明原稿已变动。
   返回成功后核对 `backup_path` 和 `docx_path`，按当前项目要求执行目录、PDF 同步与验收脚本。
