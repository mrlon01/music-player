# Cloud Music

A web music player for the songs in your OneDrive. It's a single web page, so it works on
**Android, iPhone, iPad, Mac, Windows and Linux**: anything with a modern browser.

- Signs in with your Microsoft account (personal or work/school)
- Scans a OneDrive folder (and its subfolders) for audio files
- Streams songs straight from OneDrive. Nothing is uploaded or stored anywhere else.
- Songs, Albums, Artists and Folders views, plus search
- Shuffle, repeat (all / one), an "Up next" queue, seek and volume
- Lock-screen and headphone/media-key controls (Media Session)
- Remembers your queue and position between visits
- Installable as an app on phones and desktops (PWA)

Supported formats depend on the browser: **MP3, M4A/AAC, WAV and FLAC** play almost everywhere.
OGG/Opus play everywhere except older iPhones. WMA does not play in browsers.

---

## 1. Register the app with Microsoft (free, one time, about 5 minutes)

The page needs an "app ID" so Microsoft lets it read your OneDrive. No password or secret is stored in the page.

1. Go to <https://entra.microsoft.com> (or <https://portal.azure.com>) and sign in with your Microsoft account.
   If it asks you to create a free Azure account or directory, go ahead; nothing here costs money.
2. Open **App registrations** → **New registration**.
3. Fill in:
   - **Name:** `Cloud Music` (anything works)
   - **Supported account types:** *Accounts in any organizational directory and personal Microsoft accounts*
   - **Redirect URI:** choose **Single-page application (SPA)** and enter `http://localhost:8000/`
4. Click **Register**, then copy the **Application (client) ID** from the overview page.
5. Open `config.js` and paste it in place of `PASTE-YOUR-CLIENT-ID-HERE`.
6. Optional: set `musicFolder` to the folder that holds your songs, e.g. `"Music"` or `"Media/Songs"`.
   You can also change it later in the app under **⋮ → Settings**.

The app asks for permission to **read your files** (`Files.Read`) the first time you sign in. It never writes or deletes anything.

## 2. Try it on your computer

```bash
cd onedriver-music-player
python3 -m http.server 8000
```

Open <http://localhost:8000/>. To look around without signing in, open <http://localhost:8000/?demo>.

## 3. Put it online so your phone can use it

Sign-in only works on `localhost` or a secure `https://` address, so the page needs free hosting.
It's just static files, so any of these work:

**Option A: Netlify Drop (easiest, no account setup)**
1. Go to <https://app.netlify.com/drop> and drag the whole `onedriver-music-player` folder onto the page.
2. You get an address like `https://something-random.netlify.app/`.

**Option B: GitHub Pages**
1. Create a new repository on GitHub and upload these files.
2. In the repository, open **Settings → Pages**, choose **Deploy from a branch**, branch `main`, folder `/ (root)`.
3. After a minute it's live at `https://YOUR-USERNAME.github.io/REPO-NAME/`.

**Then tell Microsoft about the new address:** go back to your app registration →
**Authentication** → under *Single-page application* click **Add URI** and add your exact address,
including the trailing `/` (e.g. `https://YOUR-USERNAME.github.io/REPO-NAME/`). Save.

You can delete the `demo/` folder before uploading if you don't want the sample songs.

## 4. Install it like an app

- **iPhone / iPad (Safari):** Share button → **Add to Home Screen**
- **Android (Chrome):** ⋮ menu → **Install app** (or *Add to Home screen*)
- **Mac / Windows / Linux (Chrome or Edge):** click the install icon at the right of the address bar
- **Mac (Safari):** File → **Add to Dock**

Music keeps playing with the screen locked, and the lock screen shows play/pause/next controls.

---

## Troubleshooting

| Problem | Fix |
| --- | --- |
| "Almost ready" page | `config.js` still has the placeholder client ID. |
| Sign-in error mentioning *redirect URI* | The page address isn't listed under **Authentication → Single-page application** in your app registration. It must match exactly, including `https` and the trailing `/`. |
| "Couldn't find the folder" | Open **⋮ → Settings** and type the folder path as it appears in OneDrive, e.g. `Music`. |
| New songs don't show up | **⋮ → Settings → Save & rescan**. The library is cached so the app opens instantly. |
| A song is skipped with "file type not supported" | That browser can't play the format (e.g. WMA). Convert it to MP3/M4A. |
| Work/school account says admin approval is needed | Your organization restricts apps; ask IT or use a personal account. |

## How it works

- `app.js` signs you in with Microsoft's [MSAL.js](https://github.com/AzureAD/microsoft-authentication-library-for-js)
  library, then uses the [Microsoft Graph API](https://learn.microsoft.com/graph/api/resources/onedrive) to list your
  folder. For personal OneDrive accounts, Graph also returns each song's title, artist, album and length. When those
  are missing, the app guesses from the file name and the `Artist/Album/` folder layout.
- To play a song, it asks Graph for a short-lived direct link (`@microsoft.graph.downloadUrl`) and hands it to the
  browser's built-in audio player, so seeking works without downloading the whole file. Links expire after about an
  hour, so they're refreshed automatically.
- Everything runs in your browser. There is no server, and your sign-in token stays in your browser's storage.
