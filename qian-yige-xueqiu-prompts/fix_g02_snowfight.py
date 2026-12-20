# -*- coding: utf-8 -*-
import shutil
from docx import Document

TARGET = r"D:\豆包产物\短剧项目\欠一个雪球\03_分镜\分镜视频提示词汇总.docx"
BACKUP = r"C:\Users\temple\Doubao\chats\2026-12-07\new-chat\prompt_v3_work\SOURCE_分镜视频提示词汇总_v4.docx"
shutil.copy(TARGET, BACKUP)

doc = Document(TARGET)

NEW_SHOT2 = ("镜头二（2-5秒）：由特写拉开至全景，35mm，f/5.6，中等景深，拉开，炸开瞬间回到正常速度。"
             "铺满画面的雪沫在同一位置、同一形状炸开，一个雪球正砸中童年石头的旧棉帽，帽檐歪向一侧，雪渣四散；"
             "镜头拉开，暖黄逆光里雪仗打到最酣：童年石头在画面右侧被砸得偏头，随即弯腰抓雪、扬手回掷，笑喊着；"
             "三个农村孩子（红、灰、棕旧棉袄棉帽）在画面中后景分两路包抄，一个正把雪球掷出、一个抱头躲闪、一个蹲身团雪，"
             "雪球在半空交错横飞，雪沫在逆光里炸开，没有一个人站着不动。")

NEW_SOUND = ("声音：镜头一风声抽停近乎无声，只余极轻的高频空气声；"
             "镜头二雪球闷响与雪沫炸开同帧，孩子笑闹、尖叫、互相喊名字的声音由远及近浮现；无配乐。")

NEW_NOTE = ("【框外·制作备注】衔接：硬切连贯，本组终点＝童年石头回掷、雪仗正酣的全景，G03 起点＝双人中景。"
            "锚点：模式B·5秒技术补段（童年雪仗全员位置/朝向/服装/棉帽歪态/雪地状态），截末帧作 G03 参考，补段不进正片。")

OLD_FRAG = "呼出的白气与跺脚扬起的雪沫在逆光里发亮"
NEW_FRAG = "呼出的白气与扬手带起的雪沫在逆光里发亮"

def set_text(p, text):
    if not p.runs:
        p.add_run(text)
        return
    p.runs[0].text = text
    for r in p.runs[1:]:
        r.text = ""

done = {"shot2": 0, "sound": 0, "note": 0, "g03": 0}

for p in doc.paragraphs:
    t = p.text
    if t.startswith("镜头二（2-5秒）：由特写拉开至全景"):
        set_text(p, NEW_SHOT2); done["shot2"] += 1
    elif t.startswith("声音：镜头一风声抽停"):
        set_text(p, NEW_SOUND); done["sound"] += 1
    elif t.startswith("【框外·制作备注】衔接：硬切连贯，本组终点＝童年石头跺脚全景"):
        set_text(p, NEW_NOTE); done["note"] += 1
    elif OLD_FRAG in t:
        set_text(p, t.replace(OLD_FRAG, NEW_FRAG)); done["g03"] += 1

assert all(v == 1 for v in done.values()), done
doc.save(TARGET)
print("updated:", done)
