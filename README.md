# Stimek Bot for Railway

## Files
- `stimek_bot.py` - main bot code
- `requirements.txt` - Python dependencies
- `Dockerfile` - Docker image config
- `.dockerignore` - ignore files

## Deploy to Railway
1. Go to railway.app
2. New Project -> Deploy from GitHub repo
3. Upload these files to GitHub repo first
4. Add variable: BOT_TOKEN = your_token_from_BotFather
5. Railway will auto-build from Dockerfile
6. Check Logs for "Bot started"

## If "No space left" (free tier 1GB limit)
Use Lite version: remove paddleocr/paddlepaddle from requirements.txt
Bot will work with .docx, .xlsx, .pdf, .txt, text only (no photo OCR).

## Alternative: Render.com
- New -> Background Worker
- Build: pip install -r requirements.txt && python -m playwright install chromium
- Start: python stimek_bot.py
- Add env var BOT_TOKEN
