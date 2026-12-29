"""Run once on YOUR computer. The printed string gives full access to your Telegram account."""
from telethon.sync import TelegramClient
from telethon.sessions import StringSession

api_id = int(input("api_id: "))
api_hash = input("api_hash: ")
with TelegramClient(StringSession(), api_id, api_hash) as tg:
    print("\nTG_SESSION:\n" + tg.session.save())
    print("\nYour groups:")
    for d in tg.iter_dialogs():
        if d.is_group or d.is_channel:
            print(d.id, d.name)
