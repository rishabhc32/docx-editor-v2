---
'@docx-editor.dev/core': minor
---

An ordered room's close (`closeOrderedRoom`) saves its item list as checkpoint version 6, which names the room's base by SHA-256. The client reads the room's file through the `roomFile` option, which replaces `wordFile`, and the base through the new `wordBase` option; a room file of version 5 or older is refused.
