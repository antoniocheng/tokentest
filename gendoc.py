from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Create a new Document
doc = Document()

# Title
title = doc.add_heading('越南胡志明市 3天2場 高爾夫尊爵之旅 (更新版)', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

# Trip Overview
doc.add_heading('行程概要', level=1)
p = doc.add_paragraph()
p.add_run('日期：').bold = True
p.add_run('2025年12月21日 (日) - 12月23日 (二)\n')
p.add_run('人數：').bold = True
p.add_run('3人\n')
p.add_run('住宿：').bold = True
p.add_run('Diamond Hill Hotel (4星級)\n')
p.add_run('團費：').bold = True
p.add_run('17,300 台幣/人')

# Flight Info
doc.add_heading('航班資訊', level=1)
flight_table = doc.add_table(rows=1, cols=4)
flight_table.style = 'Table Grid'
hdr_cells = flight_table.rows[0].cells
hdr_cells[0].text = '乘客/群組'
hdr_cells[1].text = '航空公司'
hdr_cells[2].text = '去程 (12/21)'
hdr_cells[3].text = '回程 (12/23 或 12/24)'

# Flight Data
flights = [
    ('群組 A', '中華航空 (CI)', 'CI781 TPE 07:30 ➝ SGN 10:00', '12/23 CI784 SGN 17:50 ➝ TPE 22:10'),
    ('群組 B', '星宇航空 (JX)', 'JX711 TPE 07:40 ➝ SGN 10:30', '12/24 JX714 SGN 17:50 ➝ TPE 22:10'),
    ('FU, SHENGHO', 'Vietjet (VJ)', 'VJ854 CGK 13:30 ➝ SGN 16:35', '12/24 VJ855 SGN 09:35 ➝ CGK 12:30')
]

for grp, air, out, ret in flights:
    row_cells = flight_table.add_row().cells
    row_cells[0].text = grp
    row_cells[1].text = air
    row_cells[2].text = out
    row_cells[3].text = ret

# Daily Itinerary
doc.add_heading('每日詳細行程表', level=1)
itin_table = doc.add_table(rows=1, cols=4)
itin_table.style = 'Table Grid'
hdr_cells = itin_table.rows[0].cells
hdr_cells[0].text = '日期'
hdr_cells[1].text = '時間'
hdr_cells[2].text = '行程內容'
hdr_cells[3].text = '交通與備註'

# Itinerary Data
itinerary_data = [
    (
        '12/21 (日)', '上午/下午\n\n\n18:00', 
        '【抵達 & 換匯 & 按摩】\n'
        '1. 飯店 Check-in 後，前往「濱城市場」換錢。\n'
        '   ★ 推薦：Hà Tâm Jewelry (濱城市場西門對面)，匯率最佳。\n'
        '2. 18:00 回飯店接 Bryan。\n'
        '3. 前往第5郡 MASSAGE BLACKPINK。\n'
        '   ★ 周邊觀光/美食：\n'
        '   - 晚餐推薦：隔壁的「君建羊肉爐 (Lẩu Dê Quân Kiến)」，在地超人氣美食。\n'
        '   - 觀光：感受「堤岸 (Cho Lon)」唐人街夜生活，或至阮廌街 (Nguyen Trai) 逛街。', 
        '交通：\n- 機場接機 (需確認)\n- 市區用車：飯店➝換錢➝飯店接人➝按摩➝晚餐➝回飯店'
    ),
    (
        '12/22 (一)', '11:00\n(開球)\n\n晚上', 
        '【第一場球 & 日本街之夜】\n'
        '1. 松北高爾夫球場 (Song Be Golf Resort)\n'
        '2. 晚上：日本街 (Little Tokyo) 觀光。\n'
        '   ★ 地點：Le Thanh Ton 街與 Thai Van Lung 街周邊。\n'
        '   ★ 推薦行程：\n'
        '   - 探索 15A、8A 巷弄內的日式居酒屋與拉麵店 (如 Ramen Danbo)。\n'
        '   - 體驗越日融合的酒吧文化或足部按摩。', 
        '交通：\n- 飯店 ⭤ 球場 (來回接送)\n- 晚上市區觀光用車'
    ),
    (
        '12/23 (二)', '07:52\n(開球)', 
        '【第二場球 & 返程】\n'
        '1. 新山一高爾夫球場 (Tan Son Nhat Golf Course)\n'
        '   ★ 包含：打完18洞後，於球場享用午餐。\n'
        '2. 打完球用餐後，接送回飯店休息。\n'
        '3. 華航旅客準備前往機場 (CI784 17:50 起飛)。', 
        '交通：\n- 飯店 ➝ 球場 ➝ 飯店\n- 飯店 ➝ 機場送機 (華航)'
    ),
    (
        '12/24 (三)', '上午/下午', 
        '【其餘旅客 返程】\n● VJ855 (09:35起飛)\n● JX714 (17:50起飛)', 
        '備註：此日送機需確認'
    )
]

for date, time, activity, note in itinerary_data:
    row_cells = itin_table.add_row().cells
    row_cells[0].text = date
    row_cells[1].text = time
    row_cells[2].text = activity
    row_cells[3].text = note

# Inclusions
doc.add_heading('費用包含項目', level=1)
inclusions = [
    "住宿：Diamond Hill Hotel (4星級)",
    "球資：12/22 松北 (11:00)、12/23 新山一 (07:52, 含餐)",
    "配置：1人1桿弟、2人1球車",
    "交通：行程表內所列之接送車",
    "其他：司機小費、線上管家服務 (每日至21:00)"
]

for item in inclusions:
    doc.add_paragraph(item, style='List Bullet')

# Save file
file_path = 'Vietnam_Golf_Itinerary_Updated.docx'
doc.save(file_path)
print(file_path)