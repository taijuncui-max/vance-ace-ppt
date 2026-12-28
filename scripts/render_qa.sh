#!/bin/bash
# Keynote → PDF → PNG 渲染回看（macOS）
# 用法: bash render_qa.sh "输出文件.pptx" [输出同名pdf]
set -e
F="$1"; OUTPDF="$2"
rm -rf /tmp/keynote_qa && mkdir -p /tmp/keynote_qa
cp "$F" /tmp/keynote_qa/in.pptx
rm -f /tmp/keynote_qa/out.pdf
osascript <<'APPLESCRIPT'
tell application "Keynote"
	set d to open POSIX file "/tmp/keynote_qa/in.pptx"
	delay 3
	export d to file (POSIX file "/tmp/keynote_qa/out.pdf") as PDF
	delay 1
	close d saving no
end tell
APPLESCRIPT

if [ -n "$OUTPDF" ]; then cp /tmp/keynote_qa/out.pdf "$OUTPDF"; fi

python3 - <<'PY'
import pymupdf
d = pymupdf.open('/tmp/keynote_qa/out.pdf')
for i in range(len(d)):
    d[i].get_pixmap(dpi=100).save('/tmp/f_p%02d.png' % (i + 1))
print('渲染完成：%d 页 → /tmp/f_p01.png … /tmp/f_p%02d.png' % (len(d), len(d)))
PY