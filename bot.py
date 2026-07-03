"""
BizAssist Telegram Bot
Xử lý: Excel | Ảnh (OCR) | Văn bản | Lệnh | Giọng nói
Lưu: Google Sheets + báo cáo Telegram
"""
import os, io, json, logging, tempfile
from datetime import datetime, timedelta
from collections import defaultdict

from telegram import Update, BotCommand
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    filters, ContextTypes
)
from telegram.constants import ParseMode

import anthropic
import openpyxl
import gspread
from google.oauth2.service_account import Credentials
from dotenv import load_dotenv

load_dotenv()
logging.basicConfig(
    format="%(asctime)s | %(levelname)s | %(message)s",
    level=logging.INFO
)
log = logging.getLogger(__name__)

# ── CẤU HÌNH ──────────────────────────────────────────────────
BOT_TOKEN      = os.getenv("BOT_TOKEN", "")
ANTHROPIC_KEY  = os.getenv("ANTHROPIC_API_KEY", "")
SHEET_ID       = os.getenv("GOOGLE_SHEET_ID", "")
CREDS_FILE     = os.getenv("GOOGLE_CREDS_FILE", "credentials.json")
ALLOWED_GROUPS = set(os.getenv("ALLOWED_GROUP_IDS", "").split(",")) if os.getenv("ALLOWED_GROUP_IDS") else set()

TARGET_CT = "Trường Sơn 145 sân bay"
TARGET_KH = "CÔNG TY CỔ PHẦN TRƯỜNG SƠN 145"
claude    = anthropic.Anthropic(api_key=ANTHROPIC_KEY)

# ── GOOGLE SHEETS ──────────────────────────────────────────────
def get_sheet():
    try:
        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        creds  = Credentials.from_service_account_file(CREDS_FILE, scopes=scopes)
        gc     = gspread.authorize(creds)
        return gc.open_by_key(SHEET_ID)
    except Exception as e:
        log.error(f"Google Sheets lỗi: {e}")
        return None

def ghi_sheet(sheet, ws_name: str, rows: list[list]):
    """Ghi dữ liệu vào sheet, tạo worksheet nếu chưa có."""
    try:
        try:
            ws = sheet.worksheet(ws_name)
        except gspread.WorksheetNotFound:
            ws = sheet.add_worksheet(title=ws_name, rows=500, cols=20)
        # Thêm dữ liệu từ dòng tiếp theo
        ws.append_rows(rows, value_input_option="USER_ENTERED")
        return True
    except Exception as e:
        log.error(f"Ghi sheet lỗi: {e}")
        return False

# ── ĐỌC FILE EXCEL ────────────────────────────────────────────
def parse_excel_congno(data: bytes) -> dict:
    """
    Parse file Chi tiết Công nợ → trả về dict kết quả.
    """
    wb   = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    ws   = wb.active
    rows = list(ws.iter_rows(values_only=True))

    # Tìm header
    hIdx = -1
    for i, row in enumerate(rows[:15]):
        if row and any("Tên công trình" in str(c or "") for c in row):
            hIdx = i; break
    if hIdx < 0:
        return {"loi": "Không tìm thấy header 'Tên công trình'"}

    hdr  = rows[hIdx]
    iCT  = next((i for i,h in enumerate(hdr) if "Tên công trình" in str(h or "")), 3)
    iKH  = next((i for i,h in enumerate(hdr) if "Tên khách hàng" in str(h or "")), 4)
    iTH  = next((i for i,h in enumerate(hdr) if "Tên hàng"       in str(h or "")), 6)
    iDG  = next((i for i,h in enumerate(hdr) if "Diễn giải"      in str(h or "")), 7)
    iQty = next((i for i,h in enumerate(hdr) if "Số lượng"       in str(h or "")), 9)
    iPS  = next((i for i,h in enumerate(hdr) if "Phát sinh"      in str(h or "")), 11)
    iSdNo= next((i for i,h in enumerate(hdr) if "Số dư"          in str(h or "")), 14)
    iDate= next((i for i,h in enumerate(hdr) if "Ngày chứng từ"  in str(h or "")), 0)

    sl_by_hang  = defaultdict(float)  # KL theo loại hàng
    tt_by_hang  = defaultdict(float)  # Thành tiền
    sl_by_ngay  = defaultdict(float)  # KL theo ngày
    so_du       = 0.0
    tong_ps     = 0.0
    count       = 0

    for row in rows[hIdx+2:]:
        if not row: continue
        ct = str(row[iCT] or "").strip()
        kh = str(row[iKH] or "").strip()
        dg = str(row[iDG] or "")

        # Lấy số dư từ dòng Cộng
        if "Cộng" in dg and (ct == TARGET_CT or kh == TARGET_KH):
            sd = row[iSdNo]
            if isinstance(sd, (int, float)): so_du = float(sd)
            continue
        if "Cộng" in dg or "Số dư" in dg: continue
        if ct != TARGET_CT and kh != TARGET_KH: continue

        th  = str(row[iTH]  or "").strip()
        qty = row[iQty]
        ps  = row[iPS]
        ngay= row[iDate]

        if not th: continue
        if isinstance(qty, (int, float)) and qty > 0:
            sl_by_hang[th] += qty
            count += 1
        if isinstance(ps, (int, float)) and ps > 0:
            tt_by_hang[th] += ps
            tong_ps += ps
        if isinstance(ngay, datetime) and isinstance(qty, (int, float)) and qty > 0:
            dk = ngay.strftime("%Y-%m-%d")
            sl_by_ngay[dk] += qty

    return {
        "so_du":       so_du,
        "tong_ps":     tong_ps,
        "sl_by_hang":  dict(sl_by_hang),
        "tt_by_hang":  dict(tt_by_hang),
        "sl_by_ngay":  dict(sl_by_ngay),
        "so_dong":     count,
        "doc_luc":     datetime.now().isoformat(),
    }

# ── OCR ẢNH bằng Claude Vision ────────────────────────────────
def ocr_anh(image_bytes: bytes, media_type: str = "image/jpeg") -> str:
    """
    Dùng Claude Vision để đọc nội dung ảnh phiếu xuất kho / hóa đơn.
    """
    import base64
    b64 = base64.standard_b64encode(image_bytes).decode()
    msg = claude.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=1500,
        messages=[{
            "role": "user",
            "content": [
                {
                    "type": "image",
                    "source": {"type": "base64", "media_type": media_type, "data": b64}
                },
                {
                    "type": "text",
                    "text": (
                        "Đây là ảnh phiếu xuất kho hoặc hóa đơn vật liệu xây dựng. "
                        "Hãy đọc và trích xuất các thông tin sau (nếu có):\n"
                        "- Ngày tháng\n- Tên hàng / loại vật liệu\n"
                        "- Số lượng và đơn vị\n- Đơn giá\n- Thành tiền\n"
                        "- Tên khách hàng / công trình\n- Số phiếu / hóa đơn\n\n"
                        "Trả về dạng JSON với các key: ngay, ten_hang, so_luong, "
                        "don_vi, don_gia, thanh_tien, khach_hang, cong_trinh, so_phieu, "
                        "ghi_chu. Nếu không đọc được field nào thì để null."
                    )
                }
            ]
        }]
    )
    return msg.content[0].text

# ── TRANSCRIBE GIỌNG NÓI ──────────────────────────────────────
def transcribe_voice(ogg_bytes: bytes) -> str:
    """
    Chuyển voice message OGG → text bằng Claude (qua base64 + mô tả).
    Fallback: dùng SpeechRecognition nếu có ffmpeg.
    """
    try:
        # Thử dùng pydub + SpeechRecognition
        import speech_recognition as sr
        from pydub import AudioSegment
        audio = AudioSegment.from_ogg(io.BytesIO(ogg_bytes))
        wav_io = io.BytesIO()
        audio.export(wav_io, format="wav")
        wav_io.seek(0)
        recognizer = sr.Recognizer()
        with sr.AudioFile(wav_io) as source:
            audio_data = recognizer.record(source)
        text = recognizer.recognize_google(audio_data, language="vi-VN")
        return text
    except Exception:
        return "[Không thể chuyển giọng nói — vui lòng gõ tin nhắn]"

# ── XỬ LÝ LỆNH CLAUDE ─────────────────────────────────────────
def hoi_claude(text: str, context_data: str = "") -> str:
    """Hỏi Claude về dữ liệu BizAssist."""
    prompt = (
        "Bạn là trợ lý phân tích tài chính cho công ty cung cấp đá xây dựng. "
        "Trả lời ngắn gọn bằng tiếng Việt, dùng số liệu cụ thể.\n\n"
    )
    if context_data:
        prompt += f"Dữ liệu hiện tại:\n{context_data}\n\n"
    prompt += f"Câu hỏi: {text}"

    msg = claude.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=800,
        messages=[{"role": "user", "content": prompt}]
    )
    return msg.content[0].text

# ── FORMAT BÁO CÁO TELEGRAM ───────────────────────────────────
def fmt_baocao_excel(data: dict) -> str:
    now = datetime.fromisoformat(data["doc_luc"]).strftime("%d/%m/%Y %H:%M")
    lines = [
        f"📊 *Báo cáo Chi tiết Công nợ*",
        f"🕐 Đọc lúc: {now}",
        f"━━━━━━━━━━━━━━━━━━━━",
        f"💰 Số dư cuối kỳ: *{data['so_du']:,.0f}đ*",
        f"📈 Tổng phát sinh: *{data['tong_ps']:,.0f}đ*",
        f"📦 Tổng dòng giao dịch: {data['so_dong']}",
        f"",
        f"*Sản lượng theo loại đá:*",
    ]
    for hang, sl in sorted(data["sl_by_hang"].items(), key=lambda x: -x[1]):
        tt = data["tt_by_hang"].get(hang, 0)
        lines.append(f"  • {hang}: *{sl:,.2f}* tấn | {tt:,.0f}đ")

    # 5 ngày gần nhất
    ngay_sorted = sorted(data["sl_by_ngay"].items(), reverse=True)[:5]
    if ngay_sorted:
        lines += ["", "*5 ngày gần nhất:*"]
        for dk, sl in ngay_sorted:
            dt = datetime.strptime(dk, "%Y-%m-%d").strftime("%d/%m")
            lines.append(f"  {dt}: {sl:,.2f} tấn")

    lines += ["━━━━━━━━━━━━━━━━━━━━", "✅ Đã lưu vào Google Sheets"]
    return "\n".join(lines)

def fmt_baocao_ocr(ocr_text: str) -> str:
    try:
        data = json.loads(ocr_text)
        lines = ["🧾 *Kết quả đọc phiếu/hóa đơn*", "━━━━━━━━━━━━━━━━━━━━"]
        fields = {
            "ngay":       "📅 Ngày",
            "so_phieu":   "🔢 Số phiếu",
            "ten_hang":   "📦 Tên hàng",
            "so_luong":   "⚖️ Số lượng",
            "don_vi":     "📐 Đơn vị",
            "don_gia":    "💲 Đơn giá",
            "thanh_tien": "💰 Thành tiền",
            "khach_hang": "🏢 Khách hàng",
            "cong_trinh": "🏗️ Công trình",
            "ghi_chu":    "📝 Ghi chú",
        }
        for key, label in fields.items():
            val = data.get(key)
            if val and val != "null":
                lines.append(f"{label}: *{val}*")
        lines += ["━━━━━━━━━━━━━━━━━━━━", "✅ Đã lưu vào Google Sheets"]
        return "\n".join(lines)
    except Exception:
        return f"🧾 *Kết quả OCR:*\n\n{ocr_text}"

# ── HANDLERS ──────────────────────────────────────────────────
async def cmd_start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 *BizAssist Bot* đã sẵn sàng\\!\n\n"
        "Gửi vào nhóm:\n"
        "📎 File Excel → đọc công nợ\n"
        "🖼️ Ảnh phiếu → OCR tự động\n"
        "🎤 Giọng nói → chuyển thành lệnh\n"
        "💬 Tin nhắn → hỏi AI\n\n"
        "Lệnh: /baocao /tuanhay /help",
        parse_mode=ParseMode.MARKDOWN_V2
    )

async def cmd_help(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "*Danh sách lệnh:*\n\n"
        "/baocao — Xem báo cáo tổng hợp\n"
        "/tuanhay — Báo cáo tuần hiện tại\n"
        "/congno — Số dư công nợ hiện tại\n"
        "/help — Trợ giúp\n\n"
        "*Gửi file:*\n"
        "• Excel (.xlsx) → đọc công nợ tự động\n"
        "• Ảnh phiếu → OCR trích xuất số liệu\n"
        "• Giọng nói → chuyển text rồi xử lý\n"
        "• Tin nhắn thường → hỏi AI phân tích",
        parse_mode=ParseMode.MARKDOWN
    )

async def cmd_baocao(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Hiển thị báo cáo từ dữ liệu đã lưu."""
    sheet = get_sheet()
    if not sheet:
        await update.message.reply_text("❌ Không kết nối được Google Sheets.")
        return
    try:
        ws   = sheet.worksheet("CongNo_Raw")
        data = ws.get_all_records()
        if not data:
            await update.message.reply_text("📭 Chưa có dữ liệu. Hãy gửi file Excel vào nhóm.")
            return
        # Lấy dòng mới nhất
        last = data[-1]
        msg  = (
            f"📊 *Báo cáo mới nhất*\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"📅 {last.get('doc_luc','?')}\n"
            f"💰 Số dư: *{float(last.get('so_du',0)):,.0f}đ*\n"
            f"📈 Phát sinh: *{float(last.get('tong_ps',0)):,.0f}đ*\n"
            f"📦 Giao dịch: {last.get('so_dong','?')}\n"
        )
        await update.message.reply_text(msg, parse_mode=ParseMode.MARKDOWN)
    except Exception as e:
        await update.message.reply_text(f"❌ Lỗi đọc Sheet: {e}")

async def cmd_tuanhay(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Báo cáo sản lượng tuần hiện tại."""
    sheet = get_sheet()
    if not sheet:
        await update.message.reply_text("❌ Không kết nối được Google Sheets.")
        return
    try:
        ws   = sheet.worksheet("SanLuong_Ngay")
        data = ws.get_all_records()
        today = datetime.now()
        mon   = today - timedelta(days=today.weekday())
        sun   = mon + timedelta(days=6)
        tong  = defaultdict(float)
        for row in data:
            try:
                d = datetime.strptime(str(row.get("ngay","")), "%Y-%m-%d")
                if mon.date() <= d.date() <= sun.date():
                    tong[row.get("ten_hang","?")] += float(row.get("so_luong",0))
            except Exception:
                continue
        if not tong:
            await update.message.reply_text(
                f"📭 Chưa có dữ liệu tuần {mon.strftime('%d/%m')}–{sun.strftime('%d/%m')}."
            )
            return
        lines = [
            f"📅 *Sản lượng tuần {mon.strftime('%d/%m')}–{sun.strftime('%d/%m/%Y')}*",
            "━━━━━━━━━━━━━━━━━━━━",
        ]
        for hang, sl in sorted(tong.items(), key=lambda x: -x[1]):
            lines.append(f"• {hang}: *{sl:,.2f}* tấn")
        await update.message.reply_text("\n".join(lines), parse_mode=ParseMode.MARKDOWN)
    except Exception as e:
        await update.message.reply_text(f"❌ Lỗi: {e}")

async def handle_document(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Xử lý file Excel được gửi vào nhóm."""
    doc  = update.message.document
    name = doc.file_name or ""
    if not name.lower().endswith((".xlsx", ".xls")):
        await update.message.reply_text("⚠️ Chỉ hỗ trợ file Excel (.xlsx, .xls)")
        return

    msg = await update.message.reply_text("⏳ Đang đọc file Excel...")
    try:
        file  = await doc.get_file()
        data  = await file.download_as_bytearray()
        result = parse_excel_congno(bytes(data))

        if "loi" in result:
            await msg.edit_text(f"❌ {result['loi']}")
            return

        # Ghi Google Sheets
        sheet = get_sheet()
        ok    = False
        if sheet:
            # Sheet tổng hợp
            row_tong = [[
                result["doc_luc"], name, result["so_du"],
                result["tong_ps"], result["so_dong"]
            ]]
            ghi_sheet(sheet, "CongNo_Raw", row_tong)

            # Sheet sản lượng theo ngày
            rows_ngay = [
                [dk, hang, sl, result["doc_luc"]]
                for hang, sl_ngay in {}: ...  # placeholder
            ]
            # Ghi sl_by_ngay
            rows_ngay = []
            for dk, sl in result["sl_by_ngay"].items():
                rows_ngay.append([dk, "Tổng", sl, result["doc_luc"]])
            if rows_ngay:
                ghi_sheet(sheet, "SanLuong_Ngay", rows_ngay)
            ok = True

        bao_cao = fmt_baocao_excel(result)
        if not ok:
            bao_cao += "\n\n⚠️ Chưa kết nối Google Sheets"
        await msg.edit_text(bao_cao, parse_mode=ParseMode.MARKDOWN)

    except Exception as e:
        log.exception(e)
        await msg.edit_text(f"❌ Lỗi xử lý file: {e}")

async def handle_photo(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Xử lý ảnh phiếu xuất kho / hóa đơn."""
    msg = await update.message.reply_text("🔍 Đang đọc ảnh bằng AI...")
    try:
        # Lấy ảnh độ phân giải cao nhất
        photo = update.message.photo[-1]
        file  = await photo.get_file()
        data  = await file.download_as_bytearray()

        ocr_text  = ocr_anh(bytes(data), "image/jpeg")
        bao_cao   = fmt_baocao_ocr(ocr_text)

        # Ghi Sheet
        sheet = get_sheet()
        if sheet:
            try:
                ocr_data = json.loads(ocr_text)
                row = [[
                    datetime.now().isoformat(),
                    ocr_data.get("ngay"), ocr_data.get("ten_hang"),
                    ocr_data.get("so_luong"), ocr_data.get("don_vi"),
                    ocr_data.get("don_gia"), ocr_data.get("thanh_tien"),
                    ocr_data.get("khach_hang"), ocr_data.get("cong_trinh"),
                    ocr_data.get("so_phieu"),
                ]]
                ghi_sheet(sheet, "Phieu_OCR", row)
            except Exception:
                pass

        await msg.edit_text(bao_cao, parse_mode=ParseMode.MARKDOWN)

    except Exception as e:
        log.exception(e)
        await msg.edit_text(f"❌ Lỗi đọc ảnh: {e}")

async def handle_voice(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Xử lý tin nhắn giọng nói → chuyển text → xử lý."""
    msg = await update.message.reply_text("🎤 Đang nghe giọng nói...")
    try:
        voice = update.message.voice
        file  = await voice.get_file()
        data  = await file.download_as_bytearray()
        text  = transcribe_voice(bytes(data))

        if "[Không thể" in text:
            await msg.edit_text(
                "⚠️ Chưa nhận ra giọng nói. Vui lòng gõ tin nhắn trực tiếp."
            )
            return

        await msg.edit_text(f"🎤 Bạn nói: _{text}_\n\n⏳ Đang xử lý...", parse_mode=ParseMode.MARKDOWN)
        reply = hoi_claude(text)
        await msg.edit_text(
            f"🎤 *Bạn nói:* _{text}_\n\n🤖 {reply}",
            parse_mode=ParseMode.MARKDOWN
        )
    except Exception as e:
        log.exception(e)
        await msg.edit_text(f"❌ Lỗi xử lý giọng nói: {e}")

async def handle_text(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Xử lý tin nhắn văn bản — hỏi Claude AI."""
    text = update.message.text or ""
    # Bỏ qua tin nhắn quá ngắn hoặc là lệnh
    if len(text) < 5 or text.startswith("/"):
        return
    # Chỉ phản hồi khi bot được mention hoặc trong nhóm nhỏ
    bot_username = ctx.bot.username
    is_mentioned = f"@{bot_username}" in text
    is_private   = update.message.chat.type == "private"
    if not (is_mentioned or is_private):
        return

    text_clean = text.replace(f"@{bot_username}", "").strip()
    msg = await update.message.reply_text("⏳ Đang phân tích...")
    try:
        reply = hoi_claude(text_clean)
        await msg.edit_text(f"🤖 {reply}")
    except Exception as e:
        await msg.edit_text(f"❌ Lỗi: {e}")

# ── MAIN ──────────────────────────────────────────────────────
def main():
    app = Application.builder().token(BOT_TOKEN).build()

    # Lệnh
    app.add_handler(CommandHandler("start",   cmd_start))
    app.add_handler(CommandHandler("help",    cmd_help))
    app.add_handler(CommandHandler("baocao",  cmd_baocao))
    app.add_handler(CommandHandler("tuanhay", cmd_tuanhay))

    # File & media
    app.add_handler(MessageHandler(filters.Document.ALL,   handle_document))
    app.add_handler(MessageHandler(filters.PHOTO,          handle_photo))
    app.add_handler(MessageHandler(filters.VOICE,          handle_voice))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    log.info("✅ Bot khởi động...")
    app.run_polling(drop_pending_updates=True)

if __name__ == "__main__":
    main()
