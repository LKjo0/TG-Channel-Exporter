import asyncio
from telethon import TelegramClient
from telethon.tl.types import Channel, Chat, User
from telethon.tl.functions.messages import GetDialogFiltersRequest
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ================= 必须修改的配置区域 =================

# 1. 官方通用 API
api_id = 17349
api_hash = '344583e45741c457fe1862106095a5eb'

# 2. 你的手机号
phone_number = '+8613800000000'

# 3. 你的两步验证密码
password = '这里填你的两步验证密码'

# 导出文件名
output_file = '我的Telegram清单.docx'
session_name = 'my_pro_export_session'


# ====================================================

# 清理标题文本
def get_clean_title(title_obj):
    if title_obj is None: return "未命名"
    if hasattr(title_obj, 'text'): return title_obj.text
    return str(title_obj)


# 设置表格背景色
def set_cell_bg(cell, color_hex):
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:val'), 'clear')
    shading_elm.set(qn('w:color'), 'auto')
    shading_elm.set(qn('w:fill'), color_hex)
    cell._element.tcPr.append(shading_elm)


# 辅助函数：获取ID用于文件夹匹配
def get_peer_id_from_input_peer(peer):
    if hasattr(peer, 'channel_id'): return peer.channel_id
    if hasattr(peer, 'chat_id'): return peer.chat_id
    if hasattr(peer, 'user_id'): return peer.user_id
    return 0


async def main():
    print("🚀 正在启动   ...")
    client = TelegramClient(session_name, api_id, api_hash)
    await client.start(phone=phone_number, password=password)
    print("✅ 登录成功！正在读取详细数据...")

    # 1. 获取所有对话
    dialogs = await client.get_dialogs(limit=None)

    # 2. 获取文件夹
    filters = []
    try:
        filters_response = await client(GetDialogFiltersRequest())
        if hasattr(filters_response, 'filters'):
            filters = filters_response.filters
        elif isinstance(filters_response, list):
            filters = filters_response
        else:
            filters = filters_response
    except Exception:
        pass

    # 3. 数据分类
    categorized_chats = {}
    categorized_chats["🤖 机器人"] = []
    categorized_chats["📂 未分类/其他"] = []

    if filters:
        for f in filters:
            if hasattr(f, 'title'):
                clean_name = get_clean_title(f.title)
                if clean_name: categorized_chats[clean_name] = []

    dialog_map = {d.entity.id: d for d in dialogs}
    processed_ids = set()

    # A. 归类文件夹
    if filters:
        for f in filters:
            if not hasattr(f, 'title') or not hasattr(f, 'include_peers'): continue
            clean_name = get_clean_title(f.title)
            if clean_name not in categorized_chats: categorized_chats[clean_name] = []

            for peer in f.include_peers:
                p_id = get_peer_id_from_input_peer(peer)
                target_dialog = None
                if p_id in dialog_map:
                    target_dialog = dialog_map[p_id]
                elif int(f"-100{p_id}") in dialog_map:
                    target_dialog = dialog_map[int(f"-100{p_id}")]

                if target_dialog:
                    categorized_chats[clean_name].append(target_dialog)
                    processed_ids.add(target_dialog.entity.id)

    # B. 归类机器人和未分类
    for d in dialogs:
        entity = d.entity
        is_bot = hasattr(entity, 'bot') and entity.bot
        if is_bot:
            if d not in categorized_chats["🤖 机器人"]:
                categorized_chats["🤖 机器人"].append(d)
        if d.entity.id not in processed_ids and not is_bot:
            categorized_chats["📂 未分类/其他"].append(d)

    print("📊 数据处理完成，正在绘制 Word 文档...")

    # === 创建 Word ===
    doc = Document()
    doc.styles['Normal'].font.name = 'Microsoft YaHei'
    doc.styles['Normal']._element.rPr.rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')

    title = doc.add_heading('Telegram 频道与群组清单', 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph('V5.0 终极版 | 支持 Fragment 用户名').alignment = WD_ALIGN_PARAGRAPH.CENTER

    sorted_keys = [k for k in categorized_chats.keys() if k not in ["🤖 机器人", "📂 未分类/其他"]]
    sorted_keys.append("📂 未分类/其他")
    sorted_keys.append("🤖 机器人")

    total_count = 0

    for folder_name in sorted_keys:
        chat_list = categorized_chats.get(folder_name, [])
        if not chat_list: continue

        doc.add_heading(f'{folder_name} ({len(chat_list)})', level=1)
        table = doc.add_table(rows=1, cols=4)
        table.style = 'Table Grid'
        table.autofit = False

        hdr_cells = table.rows[0].cells
        headers = ['类型', '名称', 'ID', '链接']
        for i, text in enumerate(headers):
            cell = hdr_cells[i]
            cell.text = text
            set_cell_bg(cell, "E8E8E8")
            cell.paragraphs[0].runs[0].font.bold = True

        for d in chat_list:
            entity = d.entity
            chat_type = "未知"
            link = "无"

            if isinstance(entity, Channel):
                chat_type = "频道" if not entity.megagroup else "群组"
            elif isinstance(entity, Chat):
                chat_type = "普通群组"
            elif isinstance(entity, User):
                chat_type = "机器人" if entity.bot else "私聊"

            # === 🔥 V5.0 核心改动：支持 Fragment 用户名 ===

            # 1. 先检查标准用户名
            if hasattr(entity, 'username') and entity.username:
                link = f"https://t.me/{entity.username}"

            # 2. 🔥 如果标准用户名没有，检查 "usernames" 列表 (Fragment/收藏用户名 藏在这里)
            elif hasattr(entity, 'usernames') and entity.usernames:
                # 取第一个活跃的收藏用户名
                # entity.usernames 是一个对象列表，我们需要里面的 .username 属性
                first_username = entity.usernames[0].username
                link = f"https://t.me/{first_username}"

            # 3. 如果都没有，才使用私有 ID 跳转链接
            else:
                link = f"https://t.me/c/{entity.id}/1"

            # 写入 Word
            row_cells = table.add_row().cells
            row_cells[0].text = chat_type
            row_cells[1].text = get_clean_title(entity.title) if hasattr(entity, 'title') else (
                        entity.first_name or "无名")
            row_cells[2].text = str(entity.id)
            row_cells[3].text = link

            total_count += 1
            if "papa" in str(row_cells[1].text).lower():
                print(f"✨ 发现收藏用户名: {row_cells[1].text} -> {link}")
            else:
                print(f"写入 [{folder_name}]: {row_cells[1].text}")

        doc.add_paragraph("\n")

    doc.save(output_file)
    print("-" * 30)
    print(f"🎉 成功！共导出 {total_count} 个条目。")
    print(f"📂 最终文件：{output_file}")

    await client.disconnect()


if __name__ == '__main__':
    asyncio.run(main())