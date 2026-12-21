# Assigner tool

Chrome extension that splits Word and PowerPoint remediation work among team members, shows a preview, exports Excel and writes the Teams message. Works on Ninja Scout course pages and on a Chrome New Tab page.

This lives on the `assigner-tool` branch of the `Fix-Hyperlink` repository, kept independent of that repo's other branches (no shared history).

## Install (first time)

1. On GitHub, switch to the **assigner-tool** branch, then download it (green **Code** button, then **Download ZIP**) and unzip it.
2. Copy the `extension` folder to a place you will keep, for example `Documents\Assigner\extension`.
3. Open `chrome://extensions`, turn on **Developer mode**, click **Load unpacked** and choose that `extension` folder.
4. Pin the Assigner logo to the toolbar.

## Update

Open Assigner and click **Check for updates**.

- The first time, paste `rsashwin225/Fix-Hyperlink` (or this branch's GitHub link) when it asks.
- If a newer version exists, click **Update now**, then choose the same `extension` folder once. Assigner updates its own files and reloads.
- Finish your current assignment first: the tool reloads after the update.

The repository must be **public** for the update check to work. The update checker looks at the `assigner-tool` branch first, then `main`/`master`.

## Publish a new version (for the maintainer)

1. Replace everything inside the `extension` folder with the new files (including `files.json`).
2. Commit and push to the `assigner-tool` branch.

`extension/files.json` holds the version number and the list of files. Users see the update as soon as its version is higher than the one they run.
