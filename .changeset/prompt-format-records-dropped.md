---
'@docx-editor.dev/core': patch
---

Content that replaces a content control's prompt no longer keeps a pending format change on that prompt, so Accept All and Reject All leave no format pending, and a reject shows the prompt as it was before the format.
