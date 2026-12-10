# Web Viewer for PowerPoint

A PowerPoint add-in (`.ppam`) for Windows that shows **live, interactive websites** on your slides, both in the slide show and in the normal editing view.

Each page opens in a Microsoft Edge window in app mode (no address bar), placed exactly over a frame on the slide. Edge's title bar and border are clipped away, so only the page is visible.

![A live website inside a slide in PowerPoint's Normal view, with the Web Viewer tab open](docs/live-in-editor.png)

## Installation

1. Download `WebViewer.ppam`.
2. In PowerPoint: **File → Options → Add-ins**. At the bottom, under *Manage*, choose **PowerPoint Add-ins** and click **Go…**.
3. Click **Add New…**, select `WebViewer.ppam` and, if asked, **Enable Macros**.

A **Web Viewer** tab appears on the ribbon.

> If Windows blocks the downloaded file: right-click `WebViewer.ppam` → *Properties* → check **Unblock** → OK.

## Usage

![The Web Viewer ribbon tab](docs/ribbon.png)

| Button | What it does |
|---|---|
| **Insert web page** | Adds a frame to the slide and asks for the website address. |
| **Edit URL** | Changes the address of the selected frame. |
| **Page zoom** | Page zoom inside the frame (25–300%). Useful when, in a small space, the site switches to its "phone" layout. |
| **Edge title bar** | Shows or hides Edge's title bar (title and − □ X buttons). Default: hidden. |
| **Border** | Color, weight and dashes of the frame's border; *No Outline* removes it. |
| **Live in editor** | Shows the pages in Normal view too. Turn it off to move or resize frames. |
| **Open in browser** | Opens the selected frame's website in Edge. |

- **In the slide show (F5)** the pages open over their frames when you reach the slide and close when you leave it.
- Clicking a frame reopens its page if it was closed.
- After clicking inside a website, click a point of the slide outside the frame to use the arrow keys or a clicker again.

## Requirements and notes

- Windows 10/11, PowerPoint for Microsoft 365 or 2016+, Microsoft Edge.
- The add-in uses dedicated Edge profiles (`%LOCALAPPDATA%\WebViewerEdge*`), separate from your normal Edge. The first time each profile starts, Edge may show its welcome dialog once.
- Edge is started with `--disable-direct-composition`, which is required for clipping its border.
- The pages are windows on top of the slide, not slide content. They do not appear in PDFs, printouts or thumbnails, and the presenting PC needs the add-in and an Internet connection.
- Each frame's settings are stored in the presentation as shape tags (`WEBVIEWER_URL`, `WEBVIEWER_ZOOM`).

## Building from source

| File | Contents |
|---|---|
| `modWebViewer.bas` | Main VBA module |
| `clsAppEvents.cls` | Slide show events (start, slide change, end) |
| `customUI14.xml` | "Web Viewer" ribbon tab |
| `build.ps1` | Assembles the three files into `WebViewer.ppam` |

First, in PowerPoint enable **File → Options → Trust Center → Trust Center Settings → Macro Settings → Trust access to the VBA project object model**. Then, from PowerShell in this folder:

```powershell
.\build.ps1              # build, install and load the add-in
.\build.ps1 -NoInstall   # only create WebViewer.ppam in this folder
```

When you are done you can turn off access to the VBA project object model again: it is only needed for building.
