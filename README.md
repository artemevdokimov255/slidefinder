# SlideFinder

**Find any slide in your PowerPoint files by describing it.**

<p align="center"><img src="docs/demo.gif" alt="Typing 'DNA with a molecule on a linker' into SlideFinder finds the matching slide among thousands and opens it in PowerPoint" width="600"></p>

**[⬇ Download the latest release](../../releases/latest)** · Windows 10/11 + desktop PowerPoint · free & open source (MIT)

You type something like *"timeline with milestones"*, *"bar chart comparing three products"*, or *"workflow diagram with beads and washing steps"*. SlideFinder shows thumbnails of matching slides from all your decks. Click one to open it in PowerPoint at that slide, or insert it straight into the deck you're working on.

SlideFinder runs on your own PC. It keeps itself up to date every night, and it never changes your PowerPoint files.

---

## What you need

- **Windows 10 or 11** with **desktop PowerPoint** installed. SlideFinder uses your PowerPoint to make the slide pictures.
- An internet connection during setup, about 1 GB of downloads the first time.
- **Optional:** an [Anthropic API key](https://console.anthropic.com). With a key, Claude writes a short description of every slide. That lets you find slides that are mostly pictures, which is where SlideFinder is most useful. See [Cost](#cost) and [Privacy](#privacy).

## Install

1. Download the latest **`SlideFinder-x.y.z.zip`** from [Releases](../../releases/latest) and unzip it anywhere.
2. Double-click **`setup.bat`**. If Windows shows "Windows protected your PC", click **More info → Run anyway**. Admin rights aren't needed. Setup then:
   - installs Python if needed, plus the components SlideFinder uses, for your account only;
   - asks which folders to search. By default it searches Desktop, Documents and OneDrive, including all their subfolders;
   - asks for your Anthropic API key. Copy the key in your browser, then press Enter; SlideFinder reads it from the clipboard and checks it. Type **S** to skip this;
   - adds a **SlideFinder** shortcut to your desktop and Start menu, and schedules a nightly update.
3. The first index starts right away and runs in the background. It takes roughly 1–3 hours per 500 decks, depending on your PC. Search works from the start, and results fill in as decks are processed. The status line at the top shows progress.

**Tip:** try not to close PowerPoint while the first index runs. SlideFinder recovers if you do, but it slows things down.

## Using it

| | |
|---|---|
| **Search box** | Describe the slide, or type words that are on it, or part of a file name. |
| **Folder / file contains** | Narrow results by path, e.g. `2025` or `Board`. Separate several terms with commas; slides must match all of them. |
| **Hide copies** | Shows each distinct slide once. A badge like **×4** means the same slide appears in 4 decks; open the slide to see them all. |
| **Open in PowerPoint** | Opens the deck at that exact slide. |
| **Insert into my open deck** | Copies the slide into the deck you're editing, after the current slide. |
| **Settings** | Change which folders are searched, folders to skip, and folders that must never be sent to Claude. |
| **Refresh now** | Picks up new or changed files immediately, without waiting for the nightly update. |

The **Start menu → SlideFinder** folder also has **Update**, **Set API key**, **Restart** and **Uninstall**.

## How search works

Each slide is indexed four ways, and the search combines them:

1. the text typed on the slide;
2. text inside pictures, read with OCR (screenshots, figures, scanned images);
3. visual similarity between your words and the slide image (a small local AI model);
4. Claude's written description of the slide, if you added an API key.

Methods 1–3 run entirely on your PC.

## Privacy

- The index, thumbnails and settings live only on your PC, in `%LOCALAPPDATA%\SlideFinder`.
- **With an API key,** each distinct slide image is sent once to Anthropic, along with its text and file name, so Claude can describe it. Anthropic does not use data sent through its API to train its models. To keep particular folders from ever being sent (confidential or partner material, for example), add them under **Settings → Never send to Claude for captions**. Slides in those folders are still searchable using methods 1–3.
- **Without a key,** nothing about your slides leaves your PC.
- The app checks GitHub twice a day for a newer version. That check sends no information about you or your files.
- Your API key is stored in Windows Credential Manager.

## Cost

Claude descriptions are billed by Anthropic to your API account; SlideFinder itself is free. With the default model (Claude Sonnet, via the half-price Batch API), expect about **$3 per 1,000 distinct slides**, once. After that, new slides cost cents per month. Identical slides that appear in several decks are described only once. Descriptions arrive in batches, usually within a few hours of indexing.

## Updating

Use **Start menu → SlideFinder → SlideFinder - Update**. Your index, settings and key are kept. The app's status line shows when an update is available.

## Uninstalling

Use **Start menu → SlideFinder → SlideFinder - Uninstall**. This removes the app, the index, the shortcuts, the nightly task and the stored key. Your PowerPoint files are not touched.

## Troubleshooting

- **Status line shows "API key rejected":** run **SlideFinder - Set API key** and copy a fresh key from console.anthropic.com.
- **"N decks without pictures yet":** PowerPoint couldn't open those files during the last run (for example, password-protected or damaged decks). SlideFinder retries them on the next runs. Their text is still searchable.
- **Something else:** the log is in `%LOCALAPPDATA%\SlideFinder\logs\indexer.log`. Please attach it when you [open an issue](../../issues).

## License

MIT. See [LICENSE](LICENSE).
