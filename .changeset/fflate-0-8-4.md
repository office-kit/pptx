---
'@office-kit/pptx': patch
'@office-kit/pptx-editor': patch
'@office-kit/pptx-dev': patch
---

Require fflate 0.8.4. It fixes a hang in `unzip` / `unzipSync` and a crash when decompressing into an undersized output buffer.
