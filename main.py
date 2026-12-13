import os
import re
from openpyxl import load_workbook
from telegram import Update
from telegram.ext import (
    Application,
    MessageHandler,
    ContextTypes,
    filters
)

# SETTINGS

FILE_PATH = "sangeethaproject.xlsx"
BOT_TOKEN = os.getenv("BOT_TOKEN")

CONTINUE_TOKEN_NUMBERING = True

if not BOT_TOKEN:
    raise ValueError("Please configure BOT_TOKEN environment variable.")


TOKEN_PATTERN = re.compile(
    r"Token\s+(\d+)\s*:\s*(.*)", re.IGNORECASE
)

ITEM_PATTERN = re.compile(r"(.+?)\s+(\d+)$")

RANGE_PATTERN = re.compile(
    r"^\s*(\d+)\s*(?:to|-)\s*(\d+)\s*$",
    re.IGNORECASE
)


class InvalidFoodItem(Exception):
    pass


def has_letters(text):
    return any(c.isalpha() for c in text)


def get_last_token(ws):
    last = 0

    for row in range(2, ws.max_row + 1):
        try:
            token = int(float(ws.cell(row, 3).value))
            last = max(last, token)
        except (ValueError, TypeError):
            continue

    return last


def add_item(ws, item_name, quantity, token):

    for row in range(2, ws.max_row + 1):

        excel_item = ws.cell(row, 1).value
        excel_token = ws.cell(row, 3).value

        try:
            excel_token = int(float(excel_token))
        except (ValueError, TypeError):
            continue

        if (
            excel_item is not None
            and str(excel_item).strip().lower()
            == item_name.lower()
            and excel_token == token
        ):
            old = ws.cell(row, 2).value or 0
            ws.cell(row, 2).value = old + quantity

            return f"{item_name} +{quantity} (Token {token})"

    new_row = ws.max_row + 1

    ws.cell(new_row, 1).value = item_name
    ws.cell(new_row, 2).value = quantity
    ws.cell(new_row, 3).value = token

    return f"{item_name} {quantity} (Token {token})"


def update_excel(message):

    lines = [
        line.strip()
        for line in message.strip().splitlines()
        if line.strip()
    ]

    for line in lines:

        match = TOKEN_PATTERN.match(line)
        items_text = match.group(2) if match else line

        for item in items_text.split(","):
            if item.strip() and not has_letters(item):
                raise InvalidFoodItem()

    wb = load_workbook(FILE_PATH)
    ws = wb.active

    next_token = (
        get_last_token(ws) + 1
        if CONTINUE_TOKEN_NUMBERING else 1
    )

    updated = []

    for line in lines:

        match = TOKEN_PATTERN.match(line)

        if match:
            token = int(match.group(1))
            items_text = match.group(2)
        else:
            token = next_token
            next_token += 1
            items_text = line

        for item in items_text.split(","):

            item = item.strip()

            if not item:
                continue

            match = ITEM_PATTERN.match(item)

            if match:
                item_name = match.group(1).strip()
                quantity = int(match.group(2))
            else:
                item_name = item
                quantity = 1

            updated.append(
                add_item(ws, item_name, quantity, token)
            )

    wb.save(FILE_PATH)

    return updated


def clear_excel():

    wb = load_workbook(FILE_PATH)
    ws = wb.active

    if ws.max_row >= 2:
        ws.delete_rows(2, ws.max_row - 1)

    wb.save(FILE_PATH)


def get_range_totals(start_token, end_token):

    wb = load_workbook(FILE_PATH, data_only=True)
    ws = wb.active

    results = {}

    for row in range(2, ws.max_row + 1):

        name = ws.cell(row, 1).value
        value = ws.cell(row, 2).value
        token = ws.cell(row, 3).value

        if name is None:
            continue

        try:
            token = int(float(token))
            value = float(value)
        except (ValueError, TypeError):
            continue

        if start_token <= token <= end_token:
            results[name] = results.get(name, 0) + value

    return results


async def handle_message(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    message = update.message.text

    try:

        text = message.strip().lower()

        if context.user_data.get("confirm_clear"):

            context.user_data["confirm_clear"] = False

            if text in ("yes", "y"):
                clear_excel()
                await update.message.reply_text(
                    "All tokens cleared."
                )
            else:
                await update.message.reply_text(
                    "Clear cancelled."
                )

            return

        if text == "clear":

            context.user_data["confirm_clear"] = True

            await update.message.reply_text(
                "This will delete all orders.\n"
                "Type YES to confirm."
            )

            return

        match = RANGE_PATTERN.match(message)

        if match:

            start = int(match.group(1))
            end = int(match.group(2))

            if start > end:
                start, end = end, start

            results = get_range_totals(start, end)

            if results:

                reply = f"Results for tokens {start} to {end}:\n\n"

                for name, total in results.items():
                    if total.is_integer():
                        total = int(total)

                    reply += f"{name}: {total}\n"

            else:
                reply = "Token not found"

            await update.message.reply_text(reply)
            return

        result = update_excel(message)

        if result:

            reply = "Excel updated successfully:\n\n"

            for item in result:
                reply += "✓ " + item + "\n"

            await update.message.reply_text(reply)

        else:
            await update.message.reply_text(
                "Please enter a valid food order."
            )

    except InvalidFoodItem:

        await update.message.reply_text(
            "Invalid. Please enter a food item."
        )

    except Exception as e:

        await update.message.reply_text(
            f"Error: {e}"
        )


def main():

    app = Application.builder().token(BOT_TOKEN).build()

    app.add_handler(
        MessageHandler(
            filters.TEXT & ~filters.COMMAND,
            handle_message
        )
    )

    print("Telegram bot is running...")

    app.run_polling()


if __name__ == "__main__":
    main()