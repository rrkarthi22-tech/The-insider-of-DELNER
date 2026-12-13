import re
from openpyxl import load_workbook
from telegram import Update
from telegram.ext import Application, MessageHandler, ContextTypes, filters

# --------------------------------
# SETTINGS
# --------------------------------

FILE_PATH = "/storage/emulated/0/Documents/sangeethaproject.xlsx"
BOT_TOKEN = "8300816927:AAFrIX992IZ-8DsQmvm6GLb7wUin76-ikRM"

# True  = new orders continue from the last token in Excel
#         (Excel has tokens 1-3, new message starts at token 4)
# False = every message starts again from token 1
CONTINUE_TOKEN_NUMBERING = True


# --------------------------------
# PART 1: UPDATE EXCEL FROM MESSAGE
# --------------------------------
# Message format (token numbers are automatic, one line = one token):
#   Rava dosa
#   Masala dosa 2
#   Plain dosa 2, Masala dosa 3
#
# Old format also works:
#   Token 5: plain dosa 2, masala 3

TOKEN_PATTERN = re.compile(r"Token\s+(\d+)\s*:\s*(.*)", re.IGNORECASE)
ITEM_PATTERN = re.compile(r"(.+?)\s+(\d+)$")


class InvalidFoodItem(Exception):
    pass


def has_letters(text):
    return any(c.isalpha() for c in text)


def get_last_token(ws):

    last = 0

    for row in range(2, ws.max_row + 1):

        try:
            token = int(float(ws.cell(row=row, column=3).value))
        except (ValueError, TypeError):
            continue

        if token > last:
            last = token

    return last


def add_item(ws, item_name, quantity, token):

    # Same item + same token: add to existing quantity
    for row in range(2, ws.max_row + 1):

        excel_item = ws.cell(row=row, column=1).value
        excel_token = ws.cell(row=row, column=3).value

        try:
            excel_token = int(float(excel_token))
        except (ValueError, TypeError):
            continue

        if (
            excel_item is not None
            and str(excel_item).strip().lower() == item_name.lower()
            and excel_token == token
        ):
            old_quantity = ws.cell(row=row, column=2).value or 0
            ws.cell(row=row, column=2).value = old_quantity + quantity
            return f"{item_name} +{quantity} (Token {token})"

    # Not found: add a new row
    new_row = ws.max_row + 1
    ws.cell(row=new_row, column=1).value = item_name
    ws.cell(row=new_row, column=2).value = quantity
    ws.cell(row=new_row, column=3).value = token

    return f"{item_name} {quantity} (Token {token})"


def update_excel(message):

    lines = [l.strip() for l in message.strip().splitlines() if l.strip()]

    # Check every item first: a food name must contain letters
    # (a number alone like "5" is invalid). Nothing is saved if invalid.
    for line in lines:

        token_match = TOKEN_PATTERN.match(line)
        items_text = token_match.group(2) if token_match else line

        for item in items_text.split(","):

            item = item.strip()

            if item and not has_letters(item):
                raise InvalidFoodItem()

    wb = load_workbook(FILE_PATH)
    ws = wb.active

    # First automatic token number
    if CONTINUE_TOKEN_NUMBERING:
        next_token = get_last_token(ws) + 1
    else:
        next_token = 1

    updated = []

    for line in lines:

        # Line starts with "Token 5:" -> use that token number
        token_match = TOKEN_PATTERN.match(line)

        if token_match:
            token = int(token_match.group(1))
            items_text = token_match.group(2)

        # Otherwise -> automatic token number
        else:
            token = next_token
            next_token += 1
            items_text = line

        for item in items_text.split(","):

            item = item.strip()

            if not item:
                continue

            # "masala dosa 2" -> name + quantity, no number means 1
            item_match = ITEM_PATTERN.match(item)

            if item_match:
                item_name = item_match.group(1).strip()
                quantity = int(item_match.group(2))
            else:
                item_name = item
                quantity = 1

            updated.append(add_item(ws, item_name, quantity, token))

    wb.save(FILE_PATH)
    return updated


# --------------------------------
# CLEAR ALL TOKENS
# --------------------------------
# Deletes every order row, keeps the header row (row 1)

def clear_excel():

    wb = load_workbook(FILE_PATH)
    ws = wb.active

    if ws.max_row >= 2:
        ws.delete_rows(2, ws.max_row - 1)

    wb.save(FILE_PATH)


# --------------------------------
# PART 2: TOKEN RANGE TOTALS
# --------------------------------
# Message format:
#   1 to 4     or     1-4

RANGE_PATTERN = re.compile(r"^\s*(\d+)\s*(?:to|-)\s*(\d+)\s*$", re.IGNORECASE)


def get_range_totals(start_token, end_token):

    wb = load_workbook(FILE_PATH, data_only=True)
    ws = wb.active

    results = {}

    for row in range(2, ws.max_row + 1):

        name = ws.cell(row=row, column=1).value
        value = ws.cell(row=row, column=2).value
        token = ws.cell(row=row, column=3).value

        if name is None:
            continue

        name = str(name).strip()

        try:
            token = int(float(token))
        except (ValueError, TypeError):
            continue

        if start_token <= token <= end_token:

            try:
                value = float(value)
            except (ValueError, TypeError):
                continue

            results[name] = results.get(name, 0) + value

    return results


# --------------------------------
# TELEGRAM MESSAGE HANDLER
# --------------------------------

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):

    message = update.message.text

    try:

        text = message.strip().lower()

        # ---- Waiting for clear confirmation ----
        if context.user_data.get("confirm_clear"):

            context.user_data["confirm_clear"] = False

            if text in ("yes", "y"):
                clear_excel()
                await update.message.reply_text(
                    "All tokens cleared. Next order will start from token 1."
                )
            else:
                await update.message.reply_text("Clear cancelled.")

            return

        # ---- Clear request ----
        if text == "clear":

            context.user_data["confirm_clear"] = True

            await update.message.reply_text(
                "This will delete ALL tokens from Excel.\n"
                "Type YES to confirm, or anything else to cancel."
            )
            return

        # ---- Token range request (e.g. "1 to 4") ----
        range_match = RANGE_PATTERN.match(message)

        if range_match:

            start_token = int(range_match.group(1))
            end_token = int(range_match.group(2))

            if start_token > end_token:
                start_token, end_token = end_token, start_token

            results = get_range_totals(start_token, end_token)

            if results:
                if start_token == end_token:
                    reply = f"Result for token {start_token}:\n\n"
                else:
                    reply = f"Result for tokens {start_token} to {end_token}:\n\n"

                for name, total in results.items():
                    if total.is_integer():
                        total = int(total)
                    reply += f"{name}: {total}\n"
            else:
                reply = "Token not found"

            await update.message.reply_text(reply)

            await update.message.reply_text(
                "Enter another token range (example: 1 to 4)"
            )
            return

        # ---- Orders (each line = next token) ----
        result = update_excel(message)

        if result:

            reply = "Excel updated successfully:\n\n"

            for item in result:
                reply += "✓ " + item + "\n"

            await update.message.reply_text(reply)

            await update.message.reply_text(
                "Enter token range (example: 1 to 4)"
            )

        else:

            await update.message.reply_text(
                "I could not understand the message.\n\n"
                "To add orders, send one token per line:\n"
                "Rava dosa\n"
                "Masala dosa 2\n\n"
                "To get totals:\n"
                "1 to 4\n\n"
                "To delete all tokens:\n"
                "clear"
            )

    except InvalidFoodItem:

        await update.message.reply_text(
            "Invalid.\nPlease enter food item"
        )

    except Exception as e:

        await update.message.reply_text(f"Error:\n{e}")


# --------------------------------
# START BOT
# --------------------------------

def main():

    app = Application.builder().token(BOT_TOKEN).build()

    app.add_handler(
        MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message)
    )

    print("Bot is running...")
    print("Send a message to your Telegram bot.")

    app.run_polling()


if __name__ == "__main__":
    main()
