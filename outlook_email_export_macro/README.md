# Outlook Email Attachment Export Macro

A Classic Outlook (Windows Desktop) VBA macro that exports downloadable attachments from currently selected email(s)—or a currently open email window—into per-email folders under a configured `ASSIGNED_PATH`.

## Features

- **Flexible selection**: Works on a single selected email, multiple selected emails in Outlook's mail list (Explorer), or an open email window (Inspector).
- **Consistent folder naming**: Creates one folder per email named `<Subject> DD_MM_YYYY HH_mm_ss` (from `<Subject> DD_MM_YYYY HH:mm:ss` with Windows-invalid characters `\ / : * ? " < > |` and control characters automatically replaced).
- **Skips inline signature images**: Uses MAPI attachment properties (`PR_ATTACHMENT_HIDDEN`, `PR_ATTACH_FLAGS`, and `cid:` references in `HTMLBody`) to skip inline/embedded images while keeping genuine image attachments.
- **No empty folders**: Emails without downloadable attachments are skipped cleanly.
- **Safe filenames & paths**: Handles Unicode subjects/filenames, Windows reserved device names (`CON`, `NUL`, `COM1`, etc.), long path truncation (`MAX_PATH`), and duplicate attachment filenames (`file (1).pdf`, `file (2).pdf`).
- **Zero extra references**: Uses late-bound `Scripting.FileSystemObject`—no manual `Tools -> References` setup needed.

## Prerequisites

- **Classic Outlook for Windows** (Microsoft 365 / Office Desktop).
  > **Note:** Microsoft's "New Outlook for Windows" and Outlook on the Web do not support VBA macros.

## Files Included

| File | Purpose |
| --- | --- |
| `ExportEmailAttachments_CopyPaste.txt` | Plain-text VBA script ready to **select all, copy, and paste** directly into an Outlook VBA module (no `Attribute VB_Name` header). |
| `ExportEmailAttachments.bas` | Standard VBA module file ready for **`File -> Import File...`** in Outlook's VBA editor. |

## Installation

### Option A: Copy & Paste (Quickest)

1. Open Classic Outlook for Windows and press **`Alt + F11`** to open the VBA Editor.
2. In the left Project panel, expand **`Project1 (VbaProject.OTM)`**.
3. From the top menu, select **`Insert` -> `Module`**.
4. Open `ExportEmailAttachments_CopyPaste.txt`, select all (`Ctrl + A`), copy (`Ctrl + C`), and paste (`Ctrl + V`) into the new module window.
5. Update `ASSIGNED_PATH` at the top of the module (see [Configuration](#configuration)).
6. Press **`Ctrl + S`** to save `VbaProject.OTM`.

### Option B: Import `.bas` Module

1. Open Classic Outlook for Windows and press **`Alt + F11`** to open the VBA Editor.
2. Select **`File` -> `Import File...`** and choose `ExportEmailAttachments.bas`.
3. Double-click `ExportEmailAttachments` under **Modules** and update `ASSIGNED_PATH` at the top of the file.
4. Press **`Ctrl + S`** to save `VbaProject.OTM`.

## Configuration

Edit the constants at the top of the macro:

```vb
' === USER CONFIGURATION =======================================================
Private Const ASSIGNED_PATH As String = "C:\OutlookExports"
Private Const INVALID_CHAR_REPLACEMENT As String = "_"
Private Const MAX_SUBJECT_LENGTH As Long = 100
Private Const SKIP_INLINE_IMAGES As Boolean = True
Private Const INCLUDE_EMBEDDED_ITEMS As Boolean = True
' ==============================================================================
```

| Constant | Default | Description |
| --- | --- | --- |
| `ASSIGNED_PATH` | `"C:\OutlookExports"` | Root directory where email folders will be created (missing folders are created automatically). Supports local paths and UNC paths (`\\Server\Share\Folder`). |
| `INVALID_CHAR_REPLACEMENT` | `"_"` | Replacement string for characters forbidden in Windows folder/file names (`\ / : * ? " < > |`), including the colons in `HH:mm:ss`. Change to `"-"` if you prefer `09-30-45`. |
| `MAX_SUBJECT_LENGTH` | `100` | Maximum length for the sanitized subject portion of the folder name (also automatically capped further if `ASSIGNED_PATH` is deeply nested to stay under Windows' path limit). |
| `SKIP_INLINE_IMAGES` | `True` | Skips inline/embedded images (e.g., email signature logos). Set to `False` to export every image attachment. |
| `INCLUDE_EMBEDDED_ITEMS` | `True` | Exports attached/forwarded `.msg` emails (`olEmbeddeditem`). Set to `False` to export only standard file attachments (`olByValue`). |

## Folder Naming Examples

| Email Subject | Sent Date & Time | Created Folder Name (default `_`) |
| --- | --- | --- |
| `Quarterly Report` | 14 Dec 2026 09:30:45 | `Quarterly Report 14_12_2026 09_30_45` |
| `Re: Q4 / Budget: *Final*?` | 14 Dec 2026 16:05:09 | `Re_ Q4 _ Budget_ _Final__ 14_12_2026 16_05_09` |
| *(empty subject)* | 14 Dec 2026 08:00:00 | `(No Subject) 14_12_2026 08_00_00` |

*(For unsent draft emails where `SentOn` is unset, the macro falls back to `ReceivedTime`, `CreationTime`, or the current time.)*

## Usage

### Run via Macro Dialog
1. Select one or more emails in Outlook (or open an email in its own window).
2. Press **`Alt + F8`**, choose **`ExportSelectedEmailAttachments`**, and click **Run**.

### Optional: Add a One-Click Button to the Quick Access Toolbar / Ribbon
1. In Outlook, go to **`File` -> `Options` -> `Quick Access Toolbar`** (or **`Customize Ribbon`**).
2. Under **Choose commands from**, select **`Macros`**.
3. Select `Project1.ExportSelectedEmailAttachments` and click **`Add >>`**.
4. Click **`Modify...`** to give it a shorter label and icon, then click **`OK`**.

## Macro Security Note

If Outlook blocks macros from running:
1. Go to **`File` -> `Options` -> `Trust Center` -> `Trust Center Settings...` -> `Macro Settings`**.
2. Choose **`Notifications for all macros`** (recommended for unsigned local macros), or sign `VbaProject.OTM` with a local self-signed certificate using Microsoft's `SelfCert.exe` (typically located in your Office installation folder) and select **`Notifications for digitally signed macros`**.
3. Restart Outlook after changing Trust Center settings.
