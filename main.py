import asyncio
import os
import logging
import uuid
import pandas as pd
import openpyxl
from copy import copy
from dotenv import load_dotenv
from aiogram import Bot, Dispatcher, F
from aiogram.types import Message, FSInputFile
from aiogram.filters import CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import StatesGroup, State
from aiogram.fsm.storage.memory import MemoryStorage
from buttons import asosiy_menyu, admin_menyu


load_dotenv()
TOKEN = os.getenv("BOT_TOKEN")

bot = Bot(token=TOKEN)
dp = Dispatcher(storage=MemoryStorage())


class CutExcel(StatesGroup):
    waiting_for_file = State()
    waiting_for_range = State()


@dp.message(CommandStart())
async def start_handler(message: Message, state: FSMContext):
    await message.answer(f"<b>Assalamu aleykum, {message.from_user.first_name} xush kelibsiz!\n\n"
                         "Menyulardan birini tanlang</b>", parse_mode="HTML", reply_markup=asosiy_menyu)
    await state.set_state(CutExcel.waiting_for_file)


@dp.message(F.text == "🗂 Excel faylni tuzatish")
async def admin_boglanish(message : Message, state: FSMContext):
    await message.answer("<b>📂 Excel (.xls yoki .xlsx) fayl yuboring</b>", parse_mode="HTML", reply_markup=asosiy_menyu)
    await state.set_state(CutExcel.waiting_for_file)


@dp.message(F.text == "👤 Admin bilan bog'lanish")
async def admin_boglanish(message : Message):
    await message.answer("""
<b>BOT bo'yicha tushunmovchiliklar yokida muammolar bo'lsa, adminga murojaat qilishingiz va yordam olishingiz mumkin!

Murojaatingizdan mamnunmiz! 😊</b>""", parse_mode="HTML", reply_markup=admin_menyu)


@dp.message(CutExcel.waiting_for_file, F.document)
async def handle_file(message: Message, state: FSMContext):
    file_name = message.document.file_name.lower()

    if not file_name.endswith((".xls", ".xlsx")):
        await message.answer(
            "<b>❌ Faqat .xls yoki .xlsx fayl yuboring</b>",
            parse_mode="HTML"
        )
        return

    file_extension = os.path.splitext(file_name)[1]
    os.makedirs("uploads", exist_ok=True)
    unique_name = f"uploads/{uuid.uuid4()}{file_extension}"

    file = await bot.get_file(message.document.file_id)
    await bot.download_file(file.file_path, unique_name)

    original_name = message.document.file_name
    if original_name.lower().endswith(".xls"):
        original_name = original_name[:-4] + ".xlsx"

    await state.update_data(file_path=unique_name, original_name=original_name)

    await message.answer(
        "<b>✂️ Qaysi qatordan qaysigacha?\n\n"
        "Masalan: Jami (Jami so'zi bor qatordan oxirigacha)\n\n"
        "Masalan: Jami Summa (Jami so'zi bor qatordan Summa so'zi bor qatorgacha)\n\n"
        "Iltimos, qirqish uchun kalit so'zni to'g'ri kiriting!</b>",
        parse_mode="HTML"
    )

    await state.set_state(CutExcel.waiting_for_range)


@dp.message(CutExcel.waiting_for_range)
async def process_range(message: Message, state: FSMContext):
    text = message.text.strip()
    parts = text.split()

    data = await state.get_data()
    file_path = data["file_path"]
    original_name = data.get("original_name", "result.xlsx")

    os.makedirs("cut_files", exist_ok=True)
    original_name = f"cut_files/{original_name}"

    try:
        if len(parts) == 0:
            raise ValueError("Noto'g'ri format")

        try:
            if file_path.endswith(".xls"):
                df = pd.read_excel(file_path, engine="xlrd")
                df.to_excel(file_path + "x", index=False)
                file_path = file_path + "x"
            wb = openpyxl.load_workbook(file_path)
        except Exception as e:
            logging.error(f"Excel o'qishda xato: {e}")
            await message.answer(
                "<b>❌ Faylni o'qib bo'lmadi. Faqat .xlsx format qabul qilinadi.</b>",
                parse_mode="HTML",
                reply_markup=asosiy_menyu
            )
            return

        ws = wb.active
        total_rows = ws.max_row

        start_keyword = parts[0]
        end_keyword = parts[1] if len(parts) >= 2 else None

        start_row = None
        for row in ws.iter_rows():
            for cell in row:
                if cell.value and start_keyword.lower() in str(cell.value).lower():
                    start_row = cell.row
                    break
            if start_row:
                break

        if start_row is None:
            await message.answer(
                f"<b>❌ '{start_keyword}' so'zi faylda topilmadi.</b>",
                parse_mode="HTML",
                reply_markup=asosiy_menyu
            )
            return


        end_row = total_rows
        if end_keyword:
            found_end = False
            for row in ws.iter_rows(min_row=start_row):
                for cell in row:
                    if cell.value and end_keyword.lower() in str(cell.value).lower():
                        end_row = cell.row + 1
                        found_end = True
                        break
                if found_end:
                    break

            if end_row == total_rows and end_keyword:

                found = False
                for row in ws.iter_rows(min_row=start_row):
                    for cell in row:
                        if cell.value and end_keyword.lower() in str(cell.value).lower():
                            found = True
                            break
                    if found:
                        break

                if not found:
                    await message.answer(
                        f"<b>❌ '{end_keyword}' so'zi faylda topilmadi.</b>",
                        parse_mode="HTML",
                        reply_markup=asosiy_menyu
                    )
                    return

        new_wb = openpyxl.Workbook()
        new_ws = new_wb.active
        new_ws.title = ws.title

        for col_letter, col_dim in ws.column_dimensions.items():
            new_ws.column_dimensions[col_letter].width = col_dim.width

        for row_num in range(start_row, end_row + 1):
            if row_num in ws.row_dimensions:
                new_row_num = row_num - start_row + 1
                new_ws.row_dimensions[new_row_num].height = ws.row_dimensions[row_num].height

        for row_idx, row in enumerate(
            ws.iter_rows(min_row=start_row, max_row=end_row), start=1
        ):
            for cell in row:
                new_cell = new_ws.cell(row=row_idx, column=cell.column, value=cell.value)
                if cell.has_style:
                    new_cell.font = copy(cell.font)
                    new_cell.border = copy(cell.border)
                    new_cell.fill = copy(cell.fill)
                    new_cell.number_format = cell.number_format
                    new_cell.alignment = copy(cell.alignment)

        for merge in ws.merged_cells.ranges:
            if merge.min_row >= start_row and merge.max_row <= end_row:
                new_min_row = merge.min_row - start_row + 1
                new_max_row = merge.max_row - start_row + 1
                new_ws.merge_cells(
                    start_row=new_min_row,
                    start_column=merge.min_col,
                    end_row=new_max_row,
                    end_column=merge.max_col
                )

        new_wb.save(original_name)
        await message.answer(
            f"<b>✅ '{start_keyword}' dan '{end_keyword if end_keyword else 'oxiri'}' gacha qirqildi.</b>",
            parse_mode="HTML"
        )
        await message.answer_document(FSInputFile(original_name, filename=original_name))

    except ValueError:
        await message.answer(
            "<b>❌ Xatolik! Format noto'g'ri.\n\n"
            "1 ta so'z: Jami  (Jami qatoridan oxirigacha)\n"
            "2 ta so'z: Jami Xulosa  (Jami dan Xulosa gacha)</b>",
            parse_mode="HTML",
            reply_markup=asosiy_menyu
        )

    except Exception as e:
        logging.error(f"process_range xato: {e}")
        await message.answer(
            "<b>❌ Kutilmagan xato yuz berdi. Qaytadan urinib ko'ring.</b>",
            parse_mode="HTML",
            reply_markup=asosiy_menyu
        )

    finally:
        await state.clear()
        paths_to_delete = [data.get("file_path"), file_path, original_name]

        for path in paths_to_delete:
            if path and os.path.exists(path):
                os.remove(path)


async def main():
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())