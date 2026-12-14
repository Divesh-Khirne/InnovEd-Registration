INNOVED PORTAL — SETUP (no build step)
1. Create a Google Sheet (empty) and a Drive folder. Copy their IDs.
2. script.google.com > New project > paste Code.gs. Edit CFG (EDIT HERE).
3. Project Settings > Script properties > add ADMIN_KEY = a long secret.
4. Deploy > New deployment > Web app > Execute as: Me, Access: Anyone. Copy the /exec URL.
5. Paste that URL into API_URL in index.html. Host index.html anywhere (or open it locally).
6. Admin dashboard: open index.html#admin and enter ADMIN_KEY.
