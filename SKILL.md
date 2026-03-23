# TWC Worship PPT Skill

## Description
Generate worship PowerPoint (.pptx) files for 中華宣道會大圍堂 from a list of song names.

## Trigger
Use when user asks to generate a worship PPT / 詩歌PPT with a list of songs.

## Workflow

### Step 1: Search Lyrics
For each song name, search for lyrics using web_search:
- Query: `"<song name>" 歌詞` or `"<song name>" worship lyrics`
- Also search for copyright info
- Format lyrics: blank lines between sections, use section markers

### Step 2: Ask for Template (if not specified)
- **top4** — 4 lines per slide, default, good for most songs
- **top2** — 2 lines per slide
- **bottom2** — 2 lines at bottom, best for showing background images

### Auto Background Images
Each song automatically gets a different worship background image, cycling through the stock backgrounds in:
`/Volumes/Orico/OpenClaw/workspace/Projects/Personal/twc-worship-pptx/public/stock-backgrounds/`

**Available worship backgrounds (as of 2026-03-23):**
- `1.jpg`, `2.jpg`, `5.jpg`, `6.jpg` — Generic worship backgrounds
- `Picture1.jpg`, `Picture4.jpg`, `Picture6.jpg`-`Picture11.jpg` — Classic worship images
- `worship2.jpg` — Worship themed
- `sunrise.jpg` — Sunrise background
- `Heart to Heart.jpg` — Heart themed
- `The Grape Vine.jpg` — Vine/grape themed
- `WallpaperSafari.jpg` — Nature worship
- `a.jpg` — Abstract worship
- `Grok Image 2025-04-12 at 7.38.48 PM.jpg` — AI generated worship
- `Worship Backgrounds - Crown of Thorn Good Friday.jpg` — Good Friday special

Per-song override: add `"backgroundImage": "/path/to/image.jpg"` in the song JSON.

### Step 3: Write Input JSON to /tmp/worship-input.json

Input JSON format:
```json
{
  "template": "top4" | "top2" | "bottom2",
  "songs": [
    { "name": "歌名", "lyrics": "歌詞...", "copyright": "版權 (optional)" }
  ]
}
```

### Step 4: Run Generator
```bash
cd /Volumes/Orico/OpenClaw/workspace/skills/twc-worship-pptx && node generate.mjs /tmp/worship-input.json /tmp/worship.pptx
```

### Step 5: Copy output and deliver to user
```bash
cp /tmp/worship.pptx /Volumes/Orico/OpenClaw/workspace/worship-YYYY-MM-DD.pptx
```

### Step 6: Send the file via Telegram Bot API
OpenClaw's built-in message tool does not support local file attachments for Telegram.
Use the Bot API directly via curl instead:

```bash
# Get bot token from openclaw config
BOT_TOKEN=$(python3 -c "import json; d=json.load(open('/Users/eddie/.openclaw/openclaw.json')); print(d['channels']['telegram']['botToken'])")

# Send the file to the current chat
curl -s \
  -F "chat_id=<CHAT_ID>" \
  -F "document=@/Volumes/Orico/OpenClaw/workspace/worship-YYYY-MM-DD.pptx" \
  -F "caption=🎤 詩歌PPT (YYYY-MM-DD)" \
  "https://api.telegram.org/bot${BOT_TOKEN}/sendDocument"
```

- Replace `<CHAT_ID>` with the current chat's numeric ID (available from inbound metadata, e.g. `-4907601073`)
- This works for both group chats and DMs
- Check result: if `"ok": true` the file was sent successfully

## Lyrics Formatting Guide
- Blank line = page break (new slide)
- `1 `, `2 `, `3 ` prefix = verse marker (triggers new slide)
- `C ` prefix = 副歌/Chorus
- `B ` prefix = Bridge
- Keep lines ≤14 chars for top4/top2, ≤20 for bottom2

## Automatic "你" → "祢" Conversion
To better render Chinese Christian worship lyrics, the generator automatically converts the common pronoun "你" to the divine form "祢" when it refers to God.

How it works:
- A function convertDivineYou(text) runs on the full lyrics before slide parsing.
- Heuristics look for worship indicators (e.g. 敬拜, 讚美, 主, 神, 耶穌, 天父, 基督, 救主, 恩典, 救恩, 榮耀) and worship phrases (e.g. 我愛你, 感謝你, 仰望你, 跟隨你, 信靠你).
- If worship context is detected (or when context is ambiguous), single-character occurrences of "你" (not followed by "們") are replaced with "祢".
- Common conversational uses like "你好" or "你們" are preserved.

Notes:
- The conversion is intentionally generous (the default in worship lyrics is that "你" refers to God). When in doubt, the tool prefers converting to "祢".
- If you need to preserve literal wording for non-God references, edit the lyrics input to avoid single-character "你" or include clarifying context.

## First-time Setup
```bash
cd /Volumes/Orico/OpenClaw/workspace/skills/twc-worship-pptx && npm install
```

## After Creating Files
1. Run `npm install` in the skill directory
2. Test with:
```bash
echo '{"template":"top4","songs":[{"name":"測試","lyrics":"1 第一行\n第二行\n第三行\n第四行\n\nC 副歌第一行\n副歌第二行","copyright":"Test Copyright 2024"}]}' > /tmp/test-worship.json
cd /Volumes/Orico/OpenClaw/workspace/skills/twc-worship-pptx
node generate.mjs /tmp/test-worship.json /tmp/test-worship.pptx
ls -la /tmp/test-worship.pptx
```
3. Report back with: file size, any errors, and confirm the skill is ready
