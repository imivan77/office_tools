# Outlook Email to PDF Export Macro

A Classic Outlook (Windows Desktop) VBA macro that exports the currently opened email (Inspector) or selected email(s) (Explorer) to PDF—including displayed email headers (**From, Sent/Date, To, Cc, Bcc, Subject, Attachments**) and automatically adjusting page orientation and width so wide tables and images are never cut off or distorted.

## What Changed Compared to `original_script.txt`

| Area | `original_script.txt` | New `ExportEmailToPDF` Macro |
| --- | --- | --- |
| **Headers in PDF** | Exported raw `Inspector.WordEditor` (body only—missing Date, To, Cc, Bcc) | Uses Outlook's `olMHTML` serializer + explicit `Bcc` injection (and full-header fallback) so **From, Sent/Date, To, Cc, Bcc, Subject, and Attachments** appear as displayed |
| **Page layout & wide content** | Default Portrait only; wide tables and images clipped on the right | 4-tier auto layout: **Portrait → Landscape → Custom wide page (up to Word's 22-inch max)**; only scales (`LockAspectRatio = True`) if content exceeds 22 inches |
| **Opened vs. selected emails** | Only `ActiveExplorer.Selection` (and threw type mismatch on non-email items) | Supports both an **opened email window** (`ActiveInspector`) and **selected email(s)** (`ActiveExplorer.Selection`), skipping non-email items cleanly |
| **Window & Word isolation** | Flashed `objMail.Display` windows; attached to and closed the user's open Word window | Uses a dedicated hidden `Word.Application` instance (never hides or closes your open Word documents) and cleans up all temporary `.mht` files |
| **Filenames & paths** | Called undefined `CleanFileName`; required folder to exist | Sanitizes `<Subject> DD_MM_YYYY HH_mm_ss.pdf`, creates missing folders automatically, handles Unicode, reserved names, `MAX_PATH`, and duplicate collisions (` (1).pdf`) |

## Prerequisites

- **Classic Outlook for Windows** (Microsoft 365 / Office Desktop) and **Microsoft Word** installed on the same PC.
  > **Note:** Microsoft's "New Outlook for Windows" and Outlook on the Web do not support VBA macros.
- **No extra VBA references required** (`Word.Application` and `Scripting.FileSystemObject` are late-bound).

## Files Included

| File | Purpose |
| --- | --- |
| `ExportEmailToPDF_CopyPaste.txt` | Plain-text VBA script ready to **select all, copy, and paste** directly into an Outlook VBA module (no `Attribute VB_Name` header). |
| `ExportEmailToPDF.bas` | Standard VBA module file ready for **`File -> Import File...`** in Outlook's VBA editor. |
| `original_script.txt` | Your original script, kept untouched for reference. |

## Installation

### Option A: Copy & Paste (Quickest)

1. Open Classic Outlook for Windows and press **`Alt + F11`** to open the VBA Editor.
2. In the left Project panel, expand **`Project1 (VbaProject.OTM)`**.
3. From the top menu, select **`Insert` -> `Module`**.
4. Open `ExportEmailToPDF_CopyPaste.txt`, select all (`Ctrl + A`), copy (`Ctrl + C`), and paste (`Ctrl + V`) into the new module window.
5. Update `SAVE_PATH` at the top of the module (see [Configuration](#configuration)).
6. Press **`Ctrl + S`** to save `VbaProject.OTM`.

### Option B: Import `.bas` Module

1. Open Classic Outlook for Windows and press **`Alt + F11`** to open the VBA Editor.
2. Select **`File` -> `Import File...`** and choose `ExportEmailToPDF.bas`.
3. Double-click `ExportEmailToPDF` under **Modules** and update `SAVE_PATH` at the top of the file.
4. Press **`Ctrl + S`** to save `VbaProject.OTM`.

## Configuration

Edit the constants at the top of the macro:

```vb
' === USER CONFIGURATION =======================================================
Private Const SAVE_PATH As String = "C:\Temp\EmailPDFs"
Private Const INVALID_CHAR_REPLACEMENT As String = "_"
Private Const MAX_SUBJECT_LENGTH As Long = 100
Private Const PAGE_MARGIN_INCHES As Double = 0.5
Private Const PRINT_BACKGROUND_COLORS As Boolean = True
' ==============================================================================
```

| Constant | Default | Description |
| --- | --- | --- |
| `SAVE_PATH` | `"C:\Temp\EmailPDFs"` | Destination folder for exported PDFs (created automatically if missing). Supports local paths and UNC paths (`\\Server\Share\Folder`). |
| `INVALID_CHAR_REPLACEMENT` | `"_"` | Replacement for Windows-forbidden filename characters (`\ / : * ? " < > |`), including the colons in `HH:mm:ss`. Change to `"-"` if you prefer `09-30-45`. |
| `MAX_SUBJECT_LENGTH` | `100` | Maximum length for the sanitized subject portion of the PDF filename. |
| `PAGE_MARGIN_INCHES` | `0.5` | Page margin (top, bottom, left, right) in inches (default `0.5 in` = `36 pt`). |
| `PRINT_BACKGROUND_COLORS` | `True` | Preserves HTML background shading/colors in the exported PDF. Set to `False` for plain white backgrounds. |

## How Headers & Auto-Layout Work

### Email Headers (`From`, `Sent`, `To`, `Cc`, `Bcc`, `Subject`, `Attachments`)
- Outlook's built-in `SaveAs(..., olMHTML)` writes the email body (with inline images, CSS, and tables) together with Outlook's displayed `From`, `Sent`, `To`, `Cc`, `Subject`, and `Attachments` header block.
- Because Outlook's `olMHTML` normally omits `Bcc` even on Sent Items, the macro explicitly checks `MailItem.BCC` (with fallback to `MailItem.Recipients`) and inserts a matching `Bcc:` header line whenever `Bcc` is present on the email.
  > **Note:** On *received* emails, standard mail servers strip other recipients' `Bcc` headers before delivery, so `Bcc` appears on emails where Outlook actually displays it (such as **Sent Items** or **Drafts**).

### 4-Tier Distortion-Free Auto Page Layout
For each email, the macro measures all tables (including nested tables and tables with merged cells), inline images, and floating shapes in Print Layout view:
1. **Fits Portrait** → Keeps standard Portrait (system default A4 or Letter).
2. **Wider than Portrait, fits Landscape** → Automatically switches to Landscape (A4 or Letter).
3. **Wider than Landscape, ≤ 22 inches (`1584 pt`)** → Keeps Landscape height and expands `PageWidth` dynamically (with a second measurement pass for nested wide tables) so wide spreadsheets/tables appear at 100% natural proportions without squishing.
4. **Wider than 22 inches** → Caps at Word's maximum 22-inch page width, proportionally scales only oversized images (`LockAspectRatio = True`), and fits only oversized tables to the 22-inch width.

## Usage

### Run via Macro Dialog
1. Open an email in its own window **or** select one or more emails in Outlook's mail list.
2. Press **`Alt + F8`**, choose **`ExportEmailToPDF`** (or the backward-compatible alias **`SaveSelectedEmailsAsPDF`**), and click **Run**.

### Optional: Add a One-Click Button to the Quick Access Toolbar / Ribbon
1. In Outlook, go to **`File` -> `Options` -> `Quick Access Toolbar`** (or **`Customize Ribbon`**).
2. Under **Choose commands from**, select **`Macros`**.
3. Select `Project1.ExportEmailToPDF` and click **`Add >>`**.
4. Click **`Modify...`** to give it a shorter name and icon, then click **`OK`**.
   *(Tip: To use the button directly inside an opened email window, also add it via the Quick Access Toolbar dropdown at the top-left of an open email window.)*

## Macro Security Note

If Outlook blocks macros from running:
1. Go to **`File` -> `Options` -> `Trust Center` -> `Trust Center Settings...` -> `Macro Settings`**.
2. Choose **`Notifications for all macros`** (or sign `VbaProject.OTM` with `SelfCert.exe` and choose **`Notifications for digitally signed macros`**).
3. Restart Outlook after changing Trust Center settings.
