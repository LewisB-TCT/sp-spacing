# SP Spacing

A SharePoint Online web part that tidies up a modern page's layout. Add it once to a page, and from its settings you can:

- **Tighten the space between web parts.** SharePoint normally leaves 64px between web parts; pick anything from 0 to 64.
- **Set the space between columns,** only where two columns meet, so the page's outer edges stay put.
- **Draw a line between columns,** in a choice of colours and thicknesses.
- **Widen the page** into the white space either side. SharePoint normally stops sections at about 1250px. Pick a maximum (1200–2560px) or the full window, plus a margin at the window edges. Content still shrinks to fit smaller windows, tablets and phones.

Readers don't see the web part itself; it takes no space on the published page. While editing, it shows as one slim line saying what's set, and a **↕ SP Spacing** button in the bottom-left corner of the window jumps to it and opens its settings.

Spacing between web parts and columns applies when the page is published or previewed. Editing keeps SharePoint's normal spacing so the toolbars have room. Width and column lines apply while editing too.

## Install

1. Download `sharepoint/solution/sp-spacing.sppkg` from this repository.
2. Open your tenant's **App Catalog** (SharePoint admin center > More features > Apps > Open). Upload the file to **Apps for SharePoint**.
3. When asked, tick **Make this solution available to all sites in the organization**, then **Deploy**.
4. On a page: **Edit** > **+** > find **SP Spacing** (in the "Layout" group).

To update later, upload the new `.sppkg` over the old one (choose **Replace**) and deploy again.

## How it works

SharePoint doesn't offer page-level spacing or width settings, so the web part adds a small stylesheet to the page it's on:

- **Spacing** restyles SharePoint's web part containers (`.ControlZone`) and columns (`.CanvasSection`).
- **Width** doesn't rely on class names. It walks up from every web part to find the containers SharePoint caps at a fixed pixel width, and lifts that cap.

Removing the web part puts the page back to normal. If Microsoft renames those classes, the page simply falls back to SharePoint's normal spacing.

If a page doesn't widen, the width settings have a **Copy layout report** button. It copies a description of the containers around each web part, which shows what's capping the width.

## Changing it

You need [Node.js 18](https://nodejs.org/) (SPFx 1.18 won't build on Node 19 or later) and the gulp CLI (`npm install -g gulp-cli`).

```
npm install
npm run package
```

That writes a new `sharepoint/solution/sp-spacing.sppkg`. Bump the version in `config/package-solution.json` first, so SharePoint sees it as an update.

To try changes without deploying, run `gulp trust-dev-cert` once, then `gulp serve`. Open your site's hosted workbench (`https://<your-tenant>.sharepoint.com/sites/<site>/_layouts/15/workbench.aspx`) and add the web part there.

The code is in `src/webparts/spSpacing/`:

- `SpSpacingWebPart.ts`: settings, spacing and column styles, the edit-mode line and button.
- `pageWidener.ts`: the page-widening logic.
- `loc/en-us.js`: all the wording in the settings pane.

Built with SharePoint Framework 1.18.2.

## Licence

MIT: see [LICENSE](LICENSE). Free to use, change and share; keep the copyright notice.
