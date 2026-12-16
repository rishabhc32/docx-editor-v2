---
'@docx-editor.dev/core': minor
---

An ordered collaboration client now follows its room to the room's next file and joins again after a takeover or a slow read, instead of stopping. It applies again the participant's changes that the room did not order and reports what it did with each through `onFileFollowed`.
