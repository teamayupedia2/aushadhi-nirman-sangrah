"""Scheduled run: read a Telegram group, analyse new media with Gemini, send reports to Saved Messages."""
import base64, io, json, os, subprocess, tempfile, time
from datetime import date, timedelta, timezone
from pathlib import Path

from google import genai
from PIL import Image
from telethon.sync import TelegramClient
from telethon.sessions import StringSession

import telegram_catalog as cat

IST = timezone(timedelta(hours=5, minutes=30))
STATE_TAG = "#catalog_state"
VIDEO_NOTE = ("\nThis is a video. Watch all of it, including labels shown briefly and spoken words. "
              "List every medicine, card, price and formula, and put timestamps in remarks or full_text.")


def load_state(tg, folder):
    for msg in tg.iter_messages("me", search=STATE_TAG, limit=1):
        path = tg.download_media(msg, file=str(folder / "state.json"))
        return json.loads(Path(path).read_text(encoding="utf-8"))
    return {"records": {}, "fails": {}}


def save_state(tg, state, folder):
    path = folder / "catalog_state.json"
    path.write_text(json.dumps(state, ensure_ascii=False), encoding="utf-8")
    old = [m.id for m in tg.iter_messages("me", search=STATE_TAG)]
    tg.send_file("me", str(path), caption=STATE_TAG, force_document=True)
    if old:
        tg.delete_messages("me", old)  # only after the new copy is safely uploaded


def analyse(gem, path, mime):
    if not mime.startswith("video/"):
        return cat.ask(gem, [cat.PROMPT, cat.file_part(path)])
    video = gem.files.upload(file=str(path))
    try:
        for _ in range(120):
            if video.state.name != "PROCESSING":
                break
            time.sleep(10)
            video = gem.files.get(name=video.name)
        if video.state.name != "ACTIVE":
            raise RuntimeError("Gemini could not process the video")
        return cat.ask(gem, [video, cat.PROMPT + VIDEO_NOTE])
    finally:
        gem.files.delete(name=video.name)


def thumbnail(path, mime):
    """Small JPEG kept for logo matching and for the Word report."""
    try:
        if mime.startswith("video/"):
            frame = path.with_suffix(".frame.jpg")
            subprocess.run(["ffmpeg", "-loglevel", "error", "-ss", "1", "-i", str(path),
                            "-frames:v", "1", str(frame)], check=True)
            path = frame
        buffer = io.BytesIO()
        with Image.open(path) as img:
            img = img.convert("RGB")
            img.thumbnail((900, 900))
            img.save(buffer, "JPEG", quality=75)
        return base64.b64encode(buffer.getvalue()).decode()
    except Exception:
        return ""


def restore(key, record, folder):
    path = folder / f"msg{key}.jpg"
    if record.get("thumb"):
        path.write_bytes(base64.b64decode(record["thumb"]))
    return dict(record, path=path)


def main():
    start = os.environ.get("FROM_DATE") or "0000-00-00"
    end = os.environ.get("TO_DATE") or "9999-99-99"
    max_files = int(os.environ.get("MAX_FILES") or 20)
    deadline = time.time() + 4.5 * 3600
    groups = [g.strip() for g in os.environ["TG_GROUP"].split(",") if g.strip()]
    groups = [int(g) if g.lstrip("-").isdigit() else g for g in groups]
    gem = genai.Client(api_key=os.environ["GEMINI_API_KEY"])

    with TelegramClient(StringSession(os.environ["TG_SESSION"]), int(os.environ["TG_API_ID"]),
                        os.environ["TG_API_HASH"]) as tg, tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        tg.get_dialogs()  # needed to find private groups by ID
        entities = [tg.get_entity(g) for g in groups]
        if any(getattr(e, "noforwards", False) for e in entities):
            raise SystemExit("This group restricts saving content. Ask the admin to allow it.")
        state = load_state(tg, folder)
        records, fails = state["records"], state["fails"]
        new, errors_in_row, out_of_quota = [], 0, False

        for number, entity in enumerate(entities, 1):
            seen = media = 0
            for msg in tg.iter_messages(entity, reverse=True):
                if len(new) >= max_files or time.time() > deadline or errors_in_row >= 5 or out_of_quota:
                    break
                seen += 1
                media += bool(msg.file)
                if not msg.file or msg.sticker or msg.gif or msg.noforwards:
                    continue
                mime = msg.file.mime_type or ""
                if not (mime.startswith(("image/", "video/")) or mime == "application/pdf"):
                    continue
                sent = msg.fwd_from.date if msg.fwd_from else msg.date  # original date if forwarded
                day = sent.astimezone(IST).date().isoformat()
                key = f"{entity.id}_{msg.id}"  # message numbers repeat between groups
                if not (start <= day <= end) or key in records or fails.get(key, 0) >= 3:
                    continue
                ext = (msg.file.ext or "").lower()
                if not mime.startswith("video/") and ext not in cat.TYPES:
                    continue
                if (msg.file.size or 0) > 2_000_000_000:
                    print(f"Message {key}: over 2 GB, skipped")
                    continue
                path = folder / f"msg{key}{ext or '.mp4'}"
                try:
                    tg.download_media(msg, file=str(path))
                    record = analyse(gem, path, mime)
                    record["day"] = day
                    company = cat.clean(record.get("company"))
                    printed = record.get("company_evidence") == "printed"
                    known = {cat.company_key(cat.clean(r.get("company"))) for r in records.values() if r.get("thumb")}
                    if (not company or record.get("category") in ("formula", "note", "other")
                            or (printed and cat.company_key(company) not in known)):
                        record["thumb"] = thumbnail(path, mime)
                    records[key] = record
                    new.append(key)
                    errors_in_row = 0
                    print(f"Done {len(new)}: message {key}")
                    if len(new) % 10 == 0:
                        save_state(tg, state, folder)
                except cat.QuotaFinished as error:
                    print(f"{error}. The next run continues from here.")
                    out_of_quota = True
                except Exception as error:
                    fails[key] = fails.get(key, 0) + 1
                    errors_in_row += 1
                    print(f"Message {key} failed: {type(error).__name__}")
                finally:
                    for leftover in folder.glob(f"msg{key}.*"):
                        leftover.unlink()
            print(f"Group {number}: looked at {seen} messages, {media} with media")

        if not new:
            save_state(tg, state, folder)
            print("Nothing new was processed.")
            return

        full = {k: restore(k, r, folder) for k, r in records.items()}
        refs = [r for k, r in full.items() if k not in new and r.get("thumb")
                and r.get("company_evidence") == "printed"]
        fresh = [full[k] for k in new if full[k].get("thumb")]
        cat.match_logos(gem, refs + fresh)
        for k in new:
            records[k].update(company=full[k].get("company", ""),
                              company_evidence=full[k].get("company_evidence", "none"))
            full[k] = restore(k, records[k], folder)
        save_state(tg, state, folder)

        chosen = [r for r in full.values() if start <= r["day"] <= end]
        rows = cat.collect(chosen)
        stamp = date.today().isoformat()
        word, excel = folder / f"catalogue_{stamp}.docx", folder / f"catalogue_{stamp}.xlsx"
        cat.write_word(chosen, rows, [], f"up to {stamp}", word)
        cat.write_excel(rows, excel)
        for report in (word, excel):
            tg.send_file("me", str(report), force_document=True)


if __name__ == "__main__":
    main()
