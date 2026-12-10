#!/bin/sh
# 예제 전체 흐름: md -> docx (pandoc) -> 양식 채우기 -> 편집. 결과는 examples/out/
set -e
cd "$(dirname "$0")"
mkdir -p out
python3 -c "from PIL import Image, ImageDraw; im=Image.new('RGB',(1600,700),'#E9EEF6'); ImageDraw.Draw(im).rectangle([80,80,1520,620],outline='#C8025A',width=12); im.save('figure.png')"
pandoc content.md -o out/content.docx --resource-path=.
pandoc form.md -o out/form.docx
hwpx convert out/form.docx out/form.hwpx                       # 연습용 양식 (실제로는 기관 양식 .hwpx)
hwpx convert out/content.docx out/plain.hwpx                   # 그냥 변환 (DOCX 서식 유지)
hwpx convert out/content.docx out/styled.hwpx --preset hamchorom
hwpx fill-form out/content.docx out/form.hwpx out/filled.hwpx --preset hamchorom --profile form-profile.toml
hwpx replace out/filled.hwpx out/filled2.hwpx fixes.tsv
hwpx picture out/filled2.hwpx out/filled3.hwpx --caption "<그림 1>" --width 120
hwpx margin out/filled3.hwpx out/final.hwpx --bottom 1.5
hwpx check out/final.hwpx
