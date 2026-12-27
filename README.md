# KYVEX GLOBAL – Follow-Up Bot (GitHub starter)

This is the **first source-code upload package** for the multi-user follow-up website.

## Included
- `website/app.py`: Streamlit login/dashboard preview with per-user Excel upload validation.
- `original_bot/original_app.py`: supplied Tkinter/Playwright application source.
- `original_bot/bot.py`: supplied standalone Playwright bot source.
- `.streamlit/secrets.toml.example`: example secret configuration (never put real passwords in GitHub).

## Important status
This package is a website starter, **not yet the finished multi-user automation service**. The upload screen validates and accepts an Excel file, but it does not yet trigger the Playwright bot or store jobs in a secure shared queue. Do not deploy it as a production follow-up service or use it for real customer messaging yet.

The next implementation stage must add a secure job queue and a Windows helper that runs the existing Playwright logic with a separate browser profile and work folder for each signed-in user. The current bot uses a persistent browser profile and a Tkinter interaction flow, so that integration must be tested before claiming automatic execution or simultaneous use.

## Run the website preview locally
1. Install Python 3.11 or newer.
2. Open a terminal in the project folder.
3. Install requirements: `pip install -r requirements.txt`
4. Copy `.streamlit/secrets.toml.example` to `.streamlit/secrets.toml`.
5. Replace the example passwords with strong temporary passwords. Keep `secrets.toml` private; it is excluded by `.gitignore`.
6. Run: `streamlit run website/app.py`

## Deploy preview to Streamlit Community Cloud
1. Upload the project files to a **private** GitHub repository.
2. In Streamlit Community Cloud, create an app from that repository.
3. Set the main file path to `website/app.py`.
4. In the app's Advanced settings / Secrets, paste the contents of your private `secrets.toml` (without committing that file to GitHub).
5. Deploy. This publishes only the preview dashboard, not the automatic bot integration.

## Security
- Do not upload `bot_profile`, browser cookies, session data, customer Excel files, logs, API keys, or real passwords.
- Each friend must sign in to their own IndiaMART account on their own computer.
- Do not share a browser profile between users.
