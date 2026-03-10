from aiogram.types import ReplyKeyboardMarkup, KeyboardButton, InlineKeyboardMarkup, InlineKeyboardButton


asosiy_menyu = ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="🗂 Excel faylni tuzatish")],
            [KeyboardButton(text="👤 Admin bilan bog'lanish")]
        ],
        resize_keyboard=True
    )


admin_menyu = InlineKeyboardMarkup(
    inline_keyboard=[
        [InlineKeyboardButton(text="Admin", callback_data="admin", url="https://t.me/nuraliy")]

    ]
)