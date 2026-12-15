Attribute VB_Name = "ExportEmailToPDF"
Option Explicit

' ==============================================================================
' Outlook Macro: Export Opened or Selected Email(s) to PDF
' ------------------------------------------------------------------------------
' Exports the currently opened email (Inspector) or selected email(s) (Explorer)
' to PDF under SAVE_PATH as:
'     <Subject> DD_MM_YYYY HH_mm_ss.pdf
'
' Key features:
' - Preserves displayed email headers (From, Sent/Date, To, Cc, Bcc, Subject,
'   and Attachments) using Outlook's MHTML serializer plus explicit Bcc header
'   injection (and full-header fallback if Outlook omits headers on drafts).
' - Auto-adjusts page layout without distorting content:
'     1) Portrait (A4/Letter) when content fits
'     2) Landscape when wider than Portrait
'     3) Custom wide page (up to Word's 22-inch / 1584 pt max) for wide tables
'     4) Aspect-ratio-locked scaling / fit only if content exceeds 22 inches
' - Uses an isolated Word.Application instance so your open Word documents are
'   never hidden or closed, and cleans up all temporary files automatically.
' ==============================================================================

' === USER CONFIGURATION =======================================================
Private Const SAVE_PATH As String = "C:\Temp\EmailPDFs"
Private Const INVALID_CHAR_REPLACEMENT As String = "_"
Private Const MAX_SUBJECT_LENGTH As Long = 100
Private Const PAGE_MARGIN_INCHES As Double = 0.5
Private Const PRINT_BACKGROUND_COLORS As Boolean = True
' ==============================================================================

' Late-bound Word & Office constants (no extra Tools -> References required)
Private Const WD_EXPORT_FORMAT_PDF As Long = 17
Private Const WD_EXPORT_OPTIMIZE_FOR_PRINT As Long = 0
Private Const WD_EXPORT_ALL_DOCUMENT As Long = 0
Private Const WD_EXPORT_DOCUMENT_CONTENT As Long = 0
Private Const WD_EXPORT_CREATE_NO_BOOKMARKS As Long = 0
Private Const WD_ORIENT_PORTRAIT As Long = 0
Private Const WD_ORIENT_LANDSCAPE As Long = 1
Private Const WD_PRINT_VIEW As Long = 3
Private Const WD_PREFERRED_WIDTH_POINTS As Long = 3
Private Const WD_AUTO_FIT_WINDOW As Long = 2
Private Const WD_HORIZ_POS_REL_TO_PAGE As Long = 5
Private Const WD_DO_NOT_SAVE_CHANGES As Long = 0
Private Const WD_ALERTS_NONE As Long = 0
Private Const WD_BORDER_BOTTOM As Long = -3
Private Const WD_LINE_STYLE_SINGLE As Long = 1
Private Const WD_LINE_WIDTH_075PT As Long = 6
Private Const WD_COLLAPSE_START As Long = 1
Private Const WD_COLLAPSE_END As Long = 0
Private Const MSO_TRUE As Long = -1

' Word layout constants (points; 1 inch = 72 pt)
Private Const POINTS_PER_INCH As Single = 72!
Private Const WORD_MAX_PAGE_WIDTH_PT As Single = 1584! ' 22 inches (Word hard limit)
Private Const CONTENT_WIDTH_BUFFER_PT As Single = 12!
Private Const MAX_WINDOWS_PATH As Long = 255
Private Const MAX_CELLS_PER_TABLE_SCAN As Long = 1500
Private Const MAX_TABLE_NESTING_DEPTH As Long = 5

' MAPI property schemas for filtering inline images when listing attachments
Private Const PR_ATTACH_FLAGS As String = "http://schemas.microsoft.com/mapi/proptag/0x37140003"
Private Const PR_ATTACHMENT_HIDDEN As String = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
Private Const PR_ATTACH_CONTENT_ID_W As String = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
Private Const PR_ATTACH_CONTENT_ID_A As String = "http://schemas.microsoft.com/mapi/proptag/0x3712001E"
Private Const ATT_MHTML_REF As Long = 4

' ------------------------------------------------------------------------------
' Main entry point: run via Alt+F8, Ribbon, or Quick Access Toolbar.
' ------------------------------------------------------------------------------
Public Sub ExportEmailToPDF()
    On Error GoTo FatalErrHandler

    Dim fso As Object
    Dim wordApp As Object
    Dim basePath As String
    Dim itemsToProcess As Collection
    Dim itemObj As Object
    Dim mail As Outlook.MailItem
    Dim exportedCount As Long
    Dim skippedNonMail As Long
    Dim failedCount As Long
    Dim errorLog As String
    Dim errMsg As String
    Dim summaryMsg As String

    basePath = NormalizeBasePath(SAVE_PATH)
    If Len(basePath) = 0 Then
        MsgBox "SAVE_PATH is empty. Please configure a valid folder path at the top of the macro.", _
               vbExclamation, "Export Email to PDF"
        Exit Sub
    End If

    Set itemsToProcess = CollectTargetItems()
    If itemsToProcess Is Nothing Or itemsToProcess.Count = 0 Then
        MsgBox "No emails are currently open or selected." & vbCrLf & _
               "Open an email window or select one or more emails in Outlook, then run the macro again.", _
               vbInformation, "Export Email to PDF"
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    EnsureFolderExists fso, basePath

    ' Always create a dedicated Word instance so open user Word windows are untouched
    Set wordApp = CreateObject("Word.Application")
    wordApp.Visible = False
    wordApp.DisplayAlerts = WD_ALERTS_NONE
    On Error Resume Next
    wordApp.Options.PrintBackgrounds = PRINT_BACKGROUND_COLORS
    On Error GoTo FatalErrHandler

    For Each itemObj In itemsToProcess
        If Not IsMailItem(itemObj) Then
            skippedNonMail = skippedNonMail + 1
        Else
            Set mail = itemObj
            errMsg = ""
            If ExportSingleMailToPdf(fso, wordApp, mail, basePath, errMsg) Then
                exportedCount = exportedCount + 1
            Else
                failedCount = failedCount + 1
                If Len(errorLog) < 1500 Then
                    errorLog = errorLog & "- " & SafeSubjectLabel(mail) & ": " & errMsg & vbCrLf
                End If
            End If
        End If
    Next itemObj

    GoTo CleanupAndReport

FatalErrHandler:
    errMsg = "Error " & CStr(Err.Number) & ": " & Err.Description
    CloseWordAppSafely wordApp
    MsgBox "Failed to export email(s) to PDF." & vbCrLf & vbCrLf & errMsg, _
           vbCritical, "Export Email to PDF"
    Exit Sub

CleanupAndReport:
    CloseWordAppSafely wordApp

    summaryMsg = "PDF export complete." & vbCrLf & vbCrLf & _
                 "Destination folder: " & basePath & vbCrLf & _
                 "Emails exported: " & CStr(exportedCount)

    If skippedNonMail > 0 Then
        summaryMsg = summaryMsg & vbCrLf & "Non-email items skipped: " & CStr(skippedNonMail)
    End If

    If failedCount > 0 Then
        summaryMsg = summaryMsg & vbCrLf & "Emails failed: " & CStr(failedCount) & vbCrLf & vbCrLf & _
                     "Errors:" & vbCrLf & errorLog
        MsgBox summaryMsg, vbExclamation, "Export Email to PDF"
    Else
        MsgBox summaryMsg, vbInformation, "Export Email to PDF"
    End If
End Sub

' ------------------------------------------------------------------------------
' Backward-compatible alias for the original macro name.
' ------------------------------------------------------------------------------
Public Sub SaveSelectedEmailsAsPDF()
    ExportEmailToPDF
End Sub

' ------------------------------------------------------------------------------
' Exports one MailItem to PDF using MHTML -> isolated Word -> auto page layout.
' ------------------------------------------------------------------------------
Private Function ExportSingleMailToPdf( _
    ByVal fso As Object, _
    ByVal wordApp As Object, _
    ByVal mail As Outlook.MailItem, _
    ByVal basePath As String, _
    ByRef errOut As String) As Boolean

    Dim tempMhtPath As String
    Dim pdfFileName As String
    Dim pdfFullPath As String
    Dim doc As Object

    On Error GoTo MailErrHandler

    tempMhtPath = CreateTempMhtPath(fso)
    mail.SaveAs tempMhtPath, olMHTML

    Set doc = wordApp.Documents.Open( _
        FileName:=tempMhtPath, _
        ConfirmConversions:=False, _
        ReadOnly:=False, _
        AddToRecentFiles:=False)

    EnsureEmailHeaders doc, mail
    AdjustDocumentPageLayout doc

    pdfFileName = BuildPdfFileName(mail, basePath)
    pdfFullPath = GetUniqueFilePath(fso, basePath, pdfFileName)

    doc.ExportAsFixedFormat _
        OutputFileName:=pdfFullPath, _
        ExportFormat:=WD_EXPORT_FORMAT_PDF, _
        OpenAfterExport:=False, _
        OptimizeFor:=WD_EXPORT_OPTIMIZE_FOR_PRINT, _
        Range:=WD_EXPORT_ALL_DOCUMENT, _
        Item:=WD_EXPORT_DOCUMENT_CONTENT, _
        IncludeDocProps:=True, _
        KeepIRM:=True, _
        CreateBookmarks:=WD_EXPORT_CREATE_NO_BOOKMARKS, _
        DocStructureTags:=True, _
        BitmapMissingFonts:=True, _
        UseISO19005_1:=False

    ExportSingleMailToPdf = True
    GoTo CleanupMail

MailErrHandler:
    errOut = "Error " & CStr(Err.Number) & ": " & Err.Description
    ExportSingleMailToPdf = False

CleanupMail:
    On Error Resume Next
    If Not doc Is Nothing Then
        doc.Close SaveChanges:=WD_DO_NOT_SAVE_CHANGES
        Set doc = Nothing
    End If
    If Len(tempMhtPath) > 0 Then
        If fso.FileExists(tempMhtPath) Then
            fso.DeleteFile tempMhtPath, True
        End If
    End If
    On Error GoTo 0
End Function

' ------------------------------------------------------------------------------
' Ensures the Word document includes From, Sent/Date, To, Cc, Bcc, Subject,
' and Attachments as displayed in Outlook.
' - Outlook's olMHTML normally includes From/Sent/To/Cc/Subject/Attachments but
'   omits Bcc even on Sent Items; this injects Bcc in matching header style.
' - If olMHTML omitted the header block entirely (e.g. unsent draft), prepends
'   a clean Outlook-style header block at the top of the document.
' ------------------------------------------------------------------------------
Private Sub EnsureEmailHeaders(ByVal doc As Object, ByVal mail As Outlook.MailItem)
    Dim maxScan As Long
    Dim i As Long
    Dim headerSample As String
    Dim pText As String
    Dim toText As String
    Dim ccText As String
    Dim bccText As String
    Dim subjText As String
    Dim hasHeaderBlock As Boolean
    Dim insertAfterIdx As Long
    Dim insertBeforeIdx As Long
    Dim anchorPara As Object
    Dim insertRng As Object
    Dim fontName As String
    Dim fontSize As Single

    On Error GoTo HeaderFallbackDone

    maxScan = doc.Paragraphs.Count
    If maxScan > 15 Then maxScan = 15

    headerSample = ""
    For i = 1 To maxScan
        headerSample = headerSample & doc.Paragraphs(i).Range.Text & vbLf
    Next i

    toText = GetRecipientsDisplayText(mail, olTo)
    ccText = GetRecipientsDisplayText(mail, olCC)
    bccText = GetRecipientsDisplayText(mail, olBCC)
    subjText = Trim$(mail.Subject)

    hasHeaderBlock = DetectMhtmlHeaderBlock(headerSample, toText, subjText)

    If Not hasHeaderBlock Then
        PrependFullHeaderBlock doc, mail, toText, ccText, bccText
        Exit Sub
    End If

    ' Inject Bcc if present on the email and missing from the MHTML header
    If Len(bccText) > 0 Then
        If Not HeaderContainsBcc(headerSample, bccText) Then
            insertAfterIdx = 0
            insertBeforeIdx = 0

            For i = 1 To maxScan
                pText = CleanParaText(doc.Paragraphs(i).Range.Text)

                If ParagraphMatchesField(pText, "Cc:", "副本:", "抄送:", FirstRecipientToken(ccText)) Then
                    insertAfterIdx = i
                ElseIf insertAfterIdx = 0 And ParagraphMatchesField(pText, "To:", "收件者:", "收件人:", FirstRecipientToken(toText)) Then
                    insertAfterIdx = i
                ElseIf insertBeforeIdx = 0 And ParagraphMatchesField(pText, "Subject:", "主旨:", "主题:", subjText) Then
                    insertBeforeIdx = i
                End If
            Next i

            If insertAfterIdx > 0 Then
                Set anchorPara = doc.Paragraphs(insertAfterIdx)
                fontName = GetSafeFontName(anchorPara.Range)
                fontSize = GetSafeFontSize(anchorPara.Range)

                If insertAfterIdx < doc.Paragraphs.Count Then
                    Set insertRng = doc.Paragraphs(insertAfterIdx + 1).Range.Duplicate
                    insertRng.Collapse WD_COLLAPSE_START
                Else
                    Set insertRng = anchorPara.Range.Duplicate
                    insertRng.Collapse WD_COLLAPSE_END
                    insertRng.InsertParagraphAfter
                    insertRng.Collapse WD_COLLAPSE_END
                End If
                InsertFormattedHeaderLine insertRng, "Bcc:", bccText, fontName, fontSize
            ElseIf insertBeforeIdx > 0 Then
                Set anchorPara = doc.Paragraphs(insertBeforeIdx)
                fontName = GetSafeFontName(anchorPara.Range)
                fontSize = GetSafeFontSize(anchorPara.Range)

                Set insertRng = anchorPara.Range.Duplicate
                insertRng.Collapse WD_COLLAPSE_START
                InsertFormattedHeaderLine insertRng, "Bcc:", bccText, fontName, fontSize
            Else
                Set anchorPara = doc.Paragraphs(1)
                fontName = GetSafeFontName(anchorPara.Range)
                fontSize = GetSafeFontSize(anchorPara.Range)

                Set insertRng = doc.Range(0, 0)
                InsertFormattedHeaderLine insertRng, "Bcc:", bccText, fontName, fontSize
            End If
        End If
    End If

HeaderFallbackDone:
End Sub

' ------------------------------------------------------------------------------
' Detects whether Outlook's olMHTML output already contains a top header block.
' ------------------------------------------------------------------------------
Private Function DetectMhtmlHeaderBlock( _
    ByVal headerSample As String, _
    ByVal toText As String, _
    ByVal subjText As String) As Boolean

    Dim score As Long
    Dim firstTo As String

    If InStr(1, headerSample, "From:", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "寄件者", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "发件人", vbTextCompare) > 0 Then
        score = score + 1
    End If

    If InStr(1, headerSample, "Sent:", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "傳送日期", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "发送时间", vbTextCompare) > 0 Then
        score = score + 1
    End If

    If InStr(1, headerSample, "To:", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "收件者", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "收件人", vbTextCompare) > 0 Then
        score = score + 1
    End If

    If InStr(1, headerSample, "Subject:", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "主旨", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "主题", vbTextCompare) > 0 Then
        score = score + 1
    End If

    firstTo = FirstRecipientToken(toText)
    If Len(firstTo) > 0 And InStr(1, headerSample, firstTo, vbTextCompare) > 0 Then
        score = score + 1
    End If

    If Len(subjText) > 0 And InStr(1, headerSample, subjText, vbTextCompare) > 0 Then
        score = score + 1
    End If

    DetectMhtmlHeaderBlock = (score >= 2)
End Function

' ------------------------------------------------------------------------------
' Checks whether Bcc is already present in the header sample.
' ------------------------------------------------------------------------------
Private Function HeaderContainsBcc(ByVal headerSample As String, ByVal bccText As String) As Boolean
    Dim firstBcc As String

    If InStr(1, headerSample, "Bcc:", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "密件副本", vbTextCompare) > 0 Or _
       InStr(1, headerSample, "密送", vbTextCompare) > 0 Then
        HeaderContainsBcc = True
        Exit Function
    End If

    firstBcc = FirstRecipientToken(bccText)
    If Len(firstBcc) > 0 And InStr(1, headerSample, firstBcc, vbTextCompare) > 0 Then
        HeaderContainsBcc = True
        Exit Function
    End If

    HeaderContainsBcc = False
End Function

' ------------------------------------------------------------------------------
' Checks if a header paragraph matches English/localized labels or value token.
' ------------------------------------------------------------------------------
Private Function ParagraphMatchesField( _
    ByVal paraText As String, _
    ByVal enLabel As String, _
    ByVal zhTwLabel As String, _
    ByVal zhCnLabel As String, _
    ByVal valueToken As String) As Boolean

    If Len(paraText) = 0 Then
        ParagraphMatchesField = False
        Exit Function
    End If

    If Left$(LCase$(paraText), Len(enLabel)) = LCase$(enLabel) Then
        ParagraphMatchesField = True
        Exit Function
    End If

    If InStr(1, paraText, zhTwLabel, vbTextCompare) = 1 Or _
       InStr(1, paraText, zhCnLabel, vbTextCompare) = 1 Then
        ParagraphMatchesField = True
        Exit Function
    End If

    If Len(valueToken) > 0 And InStr(1, paraText, valueToken, vbTextCompare) > 0 Then
        ParagraphMatchesField = True
        Exit Function
    End If

    ParagraphMatchesField = False
End Function

' ------------------------------------------------------------------------------
' Inserts a single bold-label header paragraph at insertRng.
' ------------------------------------------------------------------------------
Private Sub InsertFormattedHeaderLine( _
    ByVal insertRng As Object, _
    ByVal labelText As String, _
    ByVal valueText As String, _
    ByVal fontName As String, _
    ByVal fontSize As Single)

    Dim startPos As Long
    Dim labelRng As Object
    Dim valueRng As Object

    startPos = insertRng.Start
    insertRng.Text = labelText & vbTab & valueText & vbCr

    Set labelRng = insertRng.Document.Range(startPos, startPos + Len(labelText))
    labelRng.Font.Name = fontName
    labelRng.Font.Size = fontSize
    labelRng.Font.Bold = True

    Set valueRng = insertRng.Document.Range(startPos + Len(labelText), startPos + Len(labelText) + 1 + Len(valueText))
    valueRng.Font.Name = fontName
    valueRng.Font.Size = fontSize
    valueRng.Font.Bold = False
End Sub

' ------------------------------------------------------------------------------
' Prepends a clean Outlook-style header block when olMHTML omitted headers.
' ------------------------------------------------------------------------------
Private Sub PrependFullHeaderBlock( _
    ByVal doc As Object, _
    ByVal mail As Outlook.MailItem, _
    ByVal toText As String, _
    ByVal ccText As String, _
    ByVal bccText As String)

    Dim senderText As String
    Dim dateText As String
    Dim subjText As String
    Dim attachText As String
    Dim fontName As String
    Dim fontSize As Single
    Dim topRng As Object
    Dim dividerPara As Object

    fontName = "Calibri"
    fontSize = 10.5

    senderText = GetSenderDisplayText(mail)
    dateText = Format$(GetEmailTimestamp(mail), "dddd, dd mmmm yyyy hh\:nn\:ss")
    subjText = Trim$(mail.Subject)
    attachText = GetAttachmentNamesSummary(mail)

    ' Insert divider first at top, then insert lines above it in reverse order
    Set topRng = doc.Range(0, 0)
    topRng.Text = vbCr
    Set dividerPara = doc.Paragraphs(1)
    On Error Resume Next
    With dividerPara.Borders(WD_BORDER_BOTTOM)
        .LineStyle = WD_LINE_STYLE_SINGLE
        .LineWidth = WD_LINE_WIDTH_075PT
    End With
    On Error GoTo 0

    If Len(attachText) > 0 Then
        InsertFormattedHeaderLine doc.Range(0, 0), "Attachments:", attachText, fontName, fontSize
    End If
    InsertFormattedHeaderLine doc.Range(0, 0), "Subject:", subjText, fontName, fontSize
    If Len(bccText) > 0 Then
        InsertFormattedHeaderLine doc.Range(0, 0), "Bcc:", bccText, fontName, fontSize
    End If
    If Len(ccText) > 0 Then
        InsertFormattedHeaderLine doc.Range(0, 0), "Cc:", ccText, fontName, fontSize
    End If
    If Len(toText) > 0 Then
        InsertFormattedHeaderLine doc.Range(0, 0), "To:", toText, fontName, fontSize
    End If
    InsertFormattedHeaderLine doc.Range(0, 0), "Sent:", dateText, fontName, fontSize
    If Len(senderText) > 0 Then
        InsertFormattedHeaderLine doc.Range(0, 0), "From:", senderText, fontName, fontSize
    End If
End Sub

' ------------------------------------------------------------------------------
' Auto-adjusts page orientation & width so all email content fits without
' distorting tables or images:
'   Tier 1: Portrait (default A4/Letter)
'   Tier 2: Landscape (default A4/Letter)
'   Tier 3: Landscape + Custom PageWidth up to Word's 22-inch (1584 pt) limit
'   Tier 4: 22-inch max width + proportional scaling ONLY for >22" items
' ------------------------------------------------------------------------------
Private Sub AdjustDocumentPageLayout(ByVal doc As Object)
    Dim marginPt As Single
    Dim baseW As Single
    Dim baseH As Single
    Dim shortSide As Single
    Dim longSide As Single
    Dim portraitUsable As Single
    Dim landscapeUsable As Single
    Dim maxCustomUsable As Single
    Dim maxContentW As Single
    Dim targetPageW As Single
    Dim secondPassW As Single
    Dim currentUsable As Single

    marginPt = CSng(PAGE_MARGIN_INCHES * POINTS_PER_INCH)
    If marginPt < 18! Then marginPt = 18!
    If marginPt > 144! Then marginPt = 144!

    ' Switch to Print Layout view so Word's print pagination engine is active
    On Error Resume Next
    If doc.Windows.Count > 0 Then
        doc.ActiveWindow.View.Type = WD_PRINT_VIEW
    End If
    On Error GoTo 0

    ' Preserve system default paper dimensions (e.g., A4 or Letter)
    baseW = doc.PageSetup.PageWidth
    baseH = doc.PageSetup.PageHeight
    If baseW <= 0! Or baseH <= 0! Or baseW > WORD_MAX_PAGE_WIDTH_PT Or baseH > WORD_MAX_PAGE_WIDTH_PT Then
        baseW = 595.3! ' A4 fallback
        baseH = 841.9!
    End If

    If baseW <= baseH Then
        shortSide = baseW
        longSide = baseH
    Else
        shortSide = baseH
        longSide = baseW
    End If

    portraitUsable = shortSide - (2! * marginPt)
    landscapeUsable = longSide - (2! * marginPt)
    maxCustomUsable = WORD_MAX_PAGE_WIDTH_PT - (2! * marginPt)

    ' Start in Portrait with clean margins so fluid 100%-width tables stay normal
    ApplyPageGeometry doc, WD_ORIENT_PORTRAIT, shortSide, longSide, marginPt
    doc.Repaginate

    maxContentW = MeasureMaxContentWidth(doc, marginPt) + CONTENT_WIDTH_BUFFER_PT

    If maxContentW <= portraitUsable Then
        ' Tier 1: Fits cleanly in Portrait
        Exit Sub
    ElseIf maxContentW <= landscapeUsable Then
        ' Tier 2: Fits cleanly in Landscape
        ApplyPageGeometry doc, WD_ORIENT_LANDSCAPE, longSide, shortSide, marginPt
        doc.Repaginate
    ElseIf maxContentW <= maxCustomUsable Then
        ' Tier 3: Expand custom page width in Landscape (no squishing)
        targetPageW = maxContentW + (2! * marginPt)
        If targetPageW > WORD_MAX_PAGE_WIDTH_PT Then targetPageW = WORD_MAX_PAGE_WIDTH_PT
        ApplyPageGeometry doc, WD_ORIENT_LANDSCAPE, targetPageW, shortSide, marginPt
        doc.Repaginate

        ' Second pass to catch nested wide tables that expanded once unlocked
        secondPassW = MeasureMaxContentWidth(doc, marginPt) + CONTENT_WIDTH_BUFFER_PT
        currentUsable = targetPageW - (2! * marginPt)
        If secondPassW > currentUsable Then
            targetPageW = secondPassW + (2! * marginPt)
            If targetPageW > WORD_MAX_PAGE_WIDTH_PT Then targetPageW = WORD_MAX_PAGE_WIDTH_PT
            ApplyPageGeometry doc, WD_ORIENT_LANDSCAPE, targetPageW, shortSide, marginPt
            doc.Repaginate

            If secondPassW > maxCustomUsable Then
                FitOversizedContentToWidth doc, maxCustomUsable, marginPt
                doc.Repaginate
            End If
        End If
    Else
        ' Tier 4: Content exceeds Word's 22-inch hard max -> cap width & scale gently
        ApplyPageGeometry doc, WD_ORIENT_LANDSCAPE, WORD_MAX_PAGE_WIDTH_PT, shortSide, marginPt
        doc.Repaginate
        FitOversizedContentToWidth doc, maxCustomUsable, marginPt
        doc.Repaginate
    End If
End Sub

' ------------------------------------------------------------------------------
' Applies orientation, page size, and margins to every section in the document.
' Always sets Orientation BEFORE PageWidth/PageHeight to avoid Word auto-swapping.
' ------------------------------------------------------------------------------
Private Sub ApplyPageGeometry( _
    ByVal doc As Object, _
    ByVal orientationVal As Long, _
    ByVal pageWidthPt As Single, _
    ByVal pageHeightPt As Single, _
    ByVal marginPt As Single)

    Dim sec As Object
    Dim safeW As Single
    Dim safeH As Single

    safeW = pageWidthPt
    If safeW > WORD_MAX_PAGE_WIDTH_PT Then safeW = WORD_MAX_PAGE_WIDTH_PT
    If safeW < 144! Then safeW = 144!

    safeH = pageHeightPt
    If safeH > WORD_MAX_PAGE_WIDTH_PT Then safeH = WORD_MAX_PAGE_WIDTH_PT
    If safeH < 144! Then safeH = 144!

    For Each sec In doc.Sections
        On Error Resume Next
        With sec.PageSetup
            .Orientation = orientationVal
            .PageWidth = safeW
            .PageHeight = safeH
            .LeftMargin = marginPt
            .RightMargin = marginPt
            .TopMargin = marginPt
            .BottomMargin = marginPt
            .Gutter = 0!
        End With
        On Error GoTo 0
    Next sec
End Sub

' ------------------------------------------------------------------------------
' Measures the widest content (InlineShapes, floating Shapes, and Tables) in pt.
' ------------------------------------------------------------------------------
Private Function MeasureMaxContentWidth(ByVal doc As Object, ByVal leftMarginPt As Single) As Single
    Dim maxW As Single
    Dim ishp As Object
    Dim shp As Object
    Dim w As Single

    maxW = 0!

    On Error Resume Next
    For Each ishp In doc.InlineShapes
        w = ishp.Width
        If Err.Number = 0 Then
            If w > maxW And w < 10000! Then maxW = w
        Else
            Err.Clear
        End If
    Next ishp

    For Each shp In doc.Shapes
        w = shp.Width
        If Err.Number = 0 Then
            If w > maxW And w < 10000! Then maxW = w
        Else
            Err.Clear
        End If
    Next shp
    On Error GoTo 0

    MeasureTablesCollection doc.Tables, leftMarginPt, maxW, 1

    MeasureMaxContentWidth = maxW
End Function

' ------------------------------------------------------------------------------
' Recursively measures tables (including nested HTML tables) safely even when
' vertically merged cells exist.
' ------------------------------------------------------------------------------
Private Sub MeasureTablesCollection( _
    ByVal tbls As Object, _
    ByVal leftMarginPt As Single, _
    ByRef maxW As Single, _
    ByVal depth As Long)

    Dim tbl As Object
    Dim tblW As Single
    Dim cel As Object
    Dim cellCount As Long

    If tbls Is Nothing Or depth > MAX_TABLE_NESTING_DEPTH Then Exit Sub

    For Each tbl In tbls
        tblW = MeasureSingleTableWidth(tbl, leftMarginPt)
        If tblW > maxW Then maxW = tblW

        If depth < MAX_TABLE_NESTING_DEPTH Then
            cellCount = 0
            On Error Resume Next
            For Each cel In tbl.Range.Cells
                cellCount = cellCount + 1
                If cellCount > MAX_CELLS_PER_TABLE_SCAN Then Exit For
                If cel.Tables.Count > 0 Then
                    MeasureTablesCollection cel.Tables, leftMarginPt, maxW, depth + 1
                End If
            Next cel
            Err.Clear
            On Error GoTo 0
        End If
    Next tbl
End Sub

' ------------------------------------------------------------------------------
' Measures a single Word Table's width in points using PreferredWidth, rendered
' cell right-edges, and summed row cell widths (merged-cell safe).
' ------------------------------------------------------------------------------
Private Function MeasureSingleTableWidth(ByVal tbl As Object, ByVal leftMarginPt As Single) As Single
    Dim bestW As Single
    Dim prefW As Single
    Dim cel As Object
    Dim curRow As Long
    Dim rowIdx As Long
    Dim rowSum As Single
    Dim cellW As Single
    Dim cellLeft As Single
    Dim rightEdge As Single
    Dim scanned As Long

    bestW = 0!

    On Error Resume Next
    If tbl.PreferredWidthType = WD_PREFERRED_WIDTH_POINTS Then
        prefW = tbl.PreferredWidth
        If Err.Number = 0 And prefW > bestW And prefW < 10000! Then
            bestW = prefW
        End If
    End If
    Err.Clear

    curRow = -1
    rowSum = 0!
    scanned = 0

    For Each cel In tbl.Range.Cells
        scanned = scanned + 1
        If scanned > MAX_CELLS_PER_TABLE_SCAN Then Exit For

        rowIdx = cel.RowIndex
        If Err.Number <> 0 Then
            Err.Clear
            rowIdx = curRow
        End If

        If rowIdx <> curRow Then
            If rowSum > bestW And rowSum < 10000! Then bestW = rowSum
            curRow = rowIdx
            rowSum = 0!
        End If

        cellW = cel.Width
        If Err.Number = 0 And cellW > 0! And cellW < 10000! Then
            rowSum = rowSum + cellW

            cellLeft = cel.Range.Information(WD_HORIZ_POS_REL_TO_PAGE)
            If Err.Number = 0 And cellLeft > 0! And cellLeft < 10000! Then
                rightEdge = (cellLeft + cellW) - leftMarginPt
                If rightEdge > bestW And rightEdge < 10000! Then
                    bestW = rightEdge
                End If
            Else
                Err.Clear
            End If
        Else
            Err.Clear
        End If
    Next cel

    If rowSum > bestW And rowSum < 10000! Then bestW = rowSum
    Err.Clear
    On Error GoTo 0

    MeasureSingleTableWidth = bestW
End Function

' ------------------------------------------------------------------------------
' Fallback when content still exceeds Word's 22-inch max width:
' proportionally scales oversized images (LockAspectRatio = True) and fits ONLY
' oversized tables to the page width.
' ------------------------------------------------------------------------------
Private Sub FitOversizedContentToWidth( _
    ByVal doc As Object, _
    ByVal maxUsableWidthPt As Single, _
    ByVal leftMarginPt As Single)

    Dim ishp As Object
    Dim shp As Object
    Dim tbl As Object
    Dim tblW As Single

    On Error Resume Next
    For Each ishp In doc.InlineShapes
        If ishp.Width > maxUsableWidthPt And ishp.Width < 10000! Then
            ishp.LockAspectRatio = MSO_TRUE
            ishp.Width = maxUsableWidthPt
        End If
        Err.Clear
    Next ishp

    For Each shp In doc.Shapes
        If shp.Width > maxUsableWidthPt And shp.Width < 10000! Then
            shp.LockAspectRatio = MSO_TRUE
            shp.Width = maxUsableWidthPt
        End If
        Err.Clear
    Next shp

    For Each tbl In doc.Tables
        tblW = MeasureSingleTableWidth(tbl, leftMarginPt)
        If tblW > maxUsableWidthPt Then
            tbl.AutoFitBehavior WD_AUTO_FIT_WINDOW
            tbl.PreferredWidthType = WD_PREFERRED_WIDTH_POINTS
            tbl.PreferredWidth = maxUsableWidthPt
        End If
        Err.Clear
    Next tbl
    On Error GoTo 0
End Sub

' ------------------------------------------------------------------------------
' Collects the active open email (Inspector) or selected items (Explorer).
' ------------------------------------------------------------------------------
Private Function CollectTargetItems() As Collection
    Dim result As New Collection
    Dim activeWin As Object
    Dim winType As String
    Dim exp As Outlook.Explorer
    Dim insp As Outlook.Inspector
    Dim sel As Outlook.Selection
    Dim idx As Long

    Set activeWin = Application.ActiveWindow
    If activeWin Is Nothing Then
        Set CollectTargetItems = result
        Exit Function
    End If

    winType = TypeName(activeWin)

    If winType = "Inspector" Then
        Set insp = activeWin
        If Not insp.CurrentItem Is Nothing Then
            result.Add insp.CurrentItem
        End If
    ElseIf winType = "Explorer" Then
        Set exp = activeWin
        Set sel = exp.Selection
        If Not sel Is Nothing Then
            For idx = 1 To sel.Count
                result.Add sel.Item(idx)
            Next idx
        End If
    End If

    Set CollectTargetItems = result
End Function

' ------------------------------------------------------------------------------
' Returns True if the Outlook item is a MailItem.
' ------------------------------------------------------------------------------
Private Function IsMailItem(ByVal itemObj As Object) As Boolean
    On Error GoTo ErrHandler
    If itemObj Is Nothing Then
        IsMailItem = False
        Exit Function
    End If
    IsMailItem = (itemObj.Class = olMail)
    Exit Function

ErrHandler:
    IsMailItem = False
End Function

' ------------------------------------------------------------------------------
' Returns displayed recipients for olTo / olCC / olBCC (falls back to Recipients).
' ------------------------------------------------------------------------------
Private Function GetRecipientsDisplayText(ByVal mail As Outlook.MailItem, ByVal recType As Long) As String
    Dim textVal As String
    Dim rec As Outlook.Recipient
    Dim built As String

    On Error Resume Next
    If recType = olTo Then
        textVal = Trim$(mail.To)
    ElseIf recType = olCC Then
        textVal = Trim$(mail.CC)
    ElseIf recType = olBCC Then
        textVal = Trim$(mail.BCC)
    End If
    Err.Clear

    If Len(textVal) > 0 Then
        GetRecipientsDisplayText = textVal
        On Error GoTo 0
        Exit Function
    End If

    built = ""
    For Each rec In mail.Recipients
        If rec.Type = recType Then
            If Len(built) > 0 Then built = built & "; "
            built = built & Trim$(rec.Name)
        End If
    Next rec
    Err.Clear
    On Error GoTo 0

    GetRecipientsDisplayText = built
End Function

' ------------------------------------------------------------------------------
' Returns displayed sender name (or address fallback).
' ------------------------------------------------------------------------------
Private Function GetSenderDisplayText(ByVal mail As Outlook.MailItem) As String
    Dim s As String
    On Error Resume Next
    s = Trim$(mail.SenderName)
    If Len(s) = 0 Then s = Trim$(mail.SenderEmailAddress)
    Err.Clear
    On Error GoTo 0
    GetSenderDisplayText = s
End Function

' ------------------------------------------------------------------------------
' Returns semicolon-separated summary of non-inline attachment names.
' ------------------------------------------------------------------------------
Private Function GetAttachmentNamesSummary(ByVal mail As Outlook.MailItem) As String
    Dim att As Outlook.Attachment
    Dim pa As Outlook.PropertyAccessor
    Dim htmlBody As String
    Dim isInline As Boolean
    Dim isHidden As Boolean
    Dim flags As Long
    Dim cid As String
    Dim attName As String
    Dim summary As String

    On Error Resume Next
    If mail.Attachments.Count = 0 Then
        GetAttachmentNamesSummary = ""
        Exit Function
    End If

    htmlBody = mail.HTMLBody
    Err.Clear

    summary = ""
    For Each att In mail.Attachments
        If att.Type = olByValue Or att.Type = olEmbeddeditem Then
            isInline = False
            If att.Type = olByValue Then
                Set pa = att.PropertyAccessor
                If Not pa Is Nothing Then
                    isHidden = CBool(TryGetMapiProperty(pa, PR_ATTACHMENT_HIDDEN, False))
                    flags = CLng(TryGetMapiProperty(pa, PR_ATTACH_FLAGS, 0))
                    cid = Trim$(CStr(TryGetMapiProperty(pa, PR_ATTACH_CONTENT_ID_W, "")))
                    If Len(cid) = 0 Then cid = Trim$(CStr(TryGetMapiProperty(pa, PR_ATTACH_CONTENT_ID_A, "")))
                    If Left$(cid, 1) = "<" And Right$(cid, 1) = ">" And Len(cid) > 2 Then
                        cid = Mid$(cid, 2, Len(cid) - 2)
                    End If

                    If isHidden Or ((flags And ATT_MHTML_REF) <> 0) Then
                        isInline = True
                    ElseIf Len(cid) > 0 And InStr(1, htmlBody, "cid:" & cid, vbTextCompare) > 0 Then
                        isInline = True
                    End If
                End If
            End If

            If Not isInline Then
                attName = att.FileName
                If Err.Number <> 0 Or Len(Trim$(attName)) = 0 Then
                    Err.Clear
                    attName = att.DisplayName
                End If
                If Len(Trim$(attName)) > 0 Then
                    If Len(summary) > 0 Then summary = summary & "; "
                    summary = summary & Trim$(attName)
                End If
            End If
        End If
        Err.Clear
    Next att
    On Error GoTo 0

    GetAttachmentNamesSummary = summary
End Function

' ------------------------------------------------------------------------------
' Safely retrieves a MAPI property value, returning defaultVal if unavailable.
' ------------------------------------------------------------------------------
Private Function TryGetMapiProperty(ByVal pa As Object, ByVal schemaUrl As String, ByVal defaultVal As Variant) As Variant
    On Error Resume Next
    TryGetMapiProperty = pa.GetProperty(schemaUrl)
    If Err.Number <> 0 Then
        Err.Clear
        TryGetMapiProperty = defaultVal
    End If
    On Error GoTo 0
End Function

' ------------------------------------------------------------------------------
' Returns the first recipient token from a semicolon-separated recipient string.
' ------------------------------------------------------------------------------
Private Function FirstRecipientToken(ByVal recList As String) As String
    Dim pos As Long
    Dim token As String

    token = Trim$(recList)
    pos = InStr(1, token, ";", vbBinaryCompare)
    If pos > 0 Then
        token = Trim$(Left$(token, pos - 1))
    End If
    FirstRecipientToken = token
End Function

' ------------------------------------------------------------------------------
' Strips Word trailing paragraph mark / whitespace from a paragraph's text.
' ------------------------------------------------------------------------------
Private Function CleanParaText(ByVal rawText As String) As String
    Dim s As String
    s = Replace$(rawText, vbCr, "")
    s = Replace$(s, vbLf, "")
    s = Replace$(s, Chr$(7), "")
    CleanParaText = Trim$(s)
End Function

' ------------------------------------------------------------------------------
' Safely gets a readable font name and size from a header paragraph range.
' ------------------------------------------------------------------------------
Private Function GetSafeFontName(ByVal rng As Object) As String
    Dim f As String
    On Error Resume Next
    f = Trim$(rng.Font.Name)
    Err.Clear
    On Error GoTo 0
    If Len(f) = 0 Then f = "Calibri"
    GetSafeFontName = f
End Function

Private Function GetSafeFontSize(ByVal rng As Object) As Single
    Dim sz As Single
    On Error Resume Next
    sz = rng.Font.Size
    Err.Clear
    On Error GoTo 0
    If sz <= 0! Or sz > 72! Then sz = 10.5!
    GetSafeFontSize = sz
End Function

' ------------------------------------------------------------------------------
' Builds a Windows-safe PDF filename: <Subject> DD_MM_YYYY HH_mm_ss.pdf
' ------------------------------------------------------------------------------
Private Function BuildPdfFileName(ByVal mail As Outlook.MailItem, ByVal basePath As String) As String
    Dim rawSubject As String
    Dim safeSubject As String
    Dim sentTimestamp As Date
    Dim rawDateText As String
    Dim safeDateText As String
    Dim maxSubjectChars As Long
    Dim pathBudgetForSubject As Long
    Dim baseName As String

    rawSubject = Trim$(mail.Subject)
    If Len(rawSubject) = 0 Then rawSubject = "(No Subject)"

    sentTimestamp = GetEmailTimestamp(mail)
    rawDateText = Format$(sentTimestamp, "dd_mm_yyyy hh\:nn\:ss")
    safeDateText = SanitizePathComponent(rawDateText, "00_00_0000 00_00_00")

    safeSubject = SanitizePathComponent(rawSubject, "(No Subject)")

    ' Cap subject length to MAX_SUBJECT_LENGTH and leave room for ".pdf" + " (999)"
    maxSubjectChars = MAX_SUBJECT_LENGTH
    pathBudgetForSubject = MAX_WINDOWS_PATH - Len(basePath) - 1 - 1 - Len(safeDateText) - 4 - 8
    If pathBudgetForSubject < maxSubjectChars Then
        maxSubjectChars = pathBudgetForSubject
    End If
    If maxSubjectChars < 10 Then
        maxSubjectChars = 10
    End If

    If Len(safeSubject) > maxSubjectChars Then
        safeSubject = TrimTrailingDotsAndSpaces(Left$(safeSubject, maxSubjectChars))
        If Len(safeSubject) = 0 Then safeSubject = "(No Subject)"
    End If

    baseName = TrimTrailingDotsAndSpaces(safeSubject & " " & safeDateText)
    baseName = GuardReservedWindowsName(baseName)

    BuildPdfFileName = baseName & ".pdf"
End Function

' ------------------------------------------------------------------------------
' Returns MailItem.SentOn, falling back for drafts / unsent items (#1/1/4501#).
' ------------------------------------------------------------------------------
Private Function GetEmailTimestamp(ByVal mail As Outlook.MailItem) As Date
    On Error Resume Next
    Dim dt As Date

    dt = mail.SentOn
    If Err.Number = 0 And Year(dt) <> 4501 Then
        GetEmailTimestamp = dt
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear

    dt = mail.ReceivedTime
    If Err.Number = 0 And Year(dt) <> 4501 Then
        GetEmailTimestamp = dt
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear

    dt = mail.CreationTime
    If Err.Number = 0 And Year(dt) <> 4501 Then
        GetEmailTimestamp = dt
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear

    On Error GoTo 0
    GetEmailTimestamp = Now
End Function

' ------------------------------------------------------------------------------
' Returns a short subject label for error reporting.
' ------------------------------------------------------------------------------
Private Function SafeSubjectLabel(ByVal mail As Outlook.MailItem) As String
    Dim s As String
    On Error Resume Next
    s = Trim$(mail.Subject)
    Err.Clear
    On Error GoTo 0
    If Len(s) = 0 Then s = "(No Subject)"
    If Len(s) > 60 Then s = Left$(s, 60) & "..."
    SafeSubjectLabel = s
End Function

' ------------------------------------------------------------------------------
' Generates a unique temporary .mht file path in %TEMP%.
' ------------------------------------------------------------------------------
Private Function CreateTempMhtPath(ByVal fso As Object) As String
    Dim tempFolder As String
    Dim tempBase As String

    tempFolder = fso.GetSpecialFolder(2).Path ' 2 = TemporaryFolder
    tempBase = fso.GetBaseName(fso.GetTempName())
    CreateTempMhtPath = JoinPath(tempFolder, "OutlookPdf_" & tempBase & ".mht")
End Function

' ------------------------------------------------------------------------------
' Safely quits the dedicated Word.Application instance.
' ------------------------------------------------------------------------------
Private Sub CloseWordAppSafely(ByRef wordApp As Object)
    On Error Resume Next
    If Not wordApp Is Nothing Then
        wordApp.Quit SaveChanges:=WD_DO_NOT_SAVE_CHANGES
        Set wordApp = Nothing
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------------------------
' Ensures a unique PDF file path in targetFolder (appends " (1)", " (2)", etc.).
' ------------------------------------------------------------------------------
Private Function GetUniqueFilePath(ByVal fso As Object, ByVal targetFolder As String, ByVal fileName As String) As String
    Dim dotPos As Long
    Dim baseName As String
    Dim ext As String
    Dim availBaseLen As Long
    Dim candidatePath As String
    Dim counter As Long

    dotPos = InStrRev(fileName, ".")
    If dotPos > 1 And dotPos < Len(fileName) Then
        baseName = Left$(fileName, dotPos - 1)
        ext = Mid$(fileName, dotPos)
    Else
        baseName = fileName
        ext = ""
    End If

    availBaseLen = MAX_WINDOWS_PATH - Len(targetFolder) - 1 - Len(ext) - 8
    If availBaseLen < 1 Then availBaseLen = 1

    If Len(baseName) > availBaseLen Then
        baseName = TrimTrailingDotsAndSpaces(Left$(baseName, availBaseLen))
        If Len(baseName) = 0 Then baseName = "email"
    End If

    baseName = GuardReservedWindowsName(baseName)

    candidatePath = JoinPath(targetFolder, baseName & ext)
    counter = 1
    Do While fso.FileExists(candidatePath)
        candidatePath = JoinPath(targetFolder, baseName & " (" & CStr(counter) & ")" & ext)
        counter = counter + 1
    Loop

    GetUniqueFilePath = candidatePath
End Function

' ------------------------------------------------------------------------------
' Replaces Windows-invalid path characters and control characters, trims trailing
' dots/spaces, and guards against reserved Windows device names.
' ------------------------------------------------------------------------------
Private Function SanitizePathComponent(ByVal rawText As String, ByVal fallbackName As String) As String
    Const INVALID_CHARS As String = "\/:*?""<>|"

    Dim i As Long
    Dim ch As String
    Dim chCode As Integer
    Dim result As String

    result = ""
    For i = 1 To Len(rawText)
        ch = Mid$(rawText, i, 1)
        chCode = AscW(ch)

        If chCode >= 0 And chCode <= 31 Then
            result = result & " "
        ElseIf InStr(1, INVALID_CHARS, ch, vbBinaryCompare) > 0 Then
            result = result & INVALID_CHAR_REPLACEMENT
        Else
            result = result & ch
        End If
    Next i

    Do While InStr(1, result, "  ", vbBinaryCompare) > 0
        result = Replace$(result, "  ", " ")
    Loop

    result = TrimTrailingDotsAndSpaces(Trim$(result))
    If Len(result) = 0 Then result = fallbackName
    result = GuardReservedWindowsName(result)

    SanitizePathComponent = result
End Function

' ------------------------------------------------------------------------------
' Trims leading spaces and trailing dots/spaces.
' ------------------------------------------------------------------------------
Private Function TrimTrailingDotsAndSpaces(ByVal textVal As String) As String
    Dim result As String
    result = LTrim$(textVal)

    Do While Len(result) > 0
        If Right$(result, 1) = " " Or Right$(result, 1) = "." Then
            result = Left$(result, Len(result) - 1)
        Else
            Exit Do
        End If
    Loop

    TrimTrailingDotsAndSpaces = result
End Function

' ------------------------------------------------------------------------------
' Guards against reserved Windows device names (CON, PRN, AUX, NUL, COM1-9, LPT1-9).
' ------------------------------------------------------------------------------
Private Function GuardReservedWindowsName(ByVal nameVal As String) As String
    Dim dotPos As Long
    Dim baseUpper As String

    dotPos = InStr(1, nameVal, ".", vbBinaryCompare)
    If dotPos > 0 Then
        baseUpper = UCase$(Left$(nameVal, dotPos - 1))
    Else
        baseUpper = UCase$(nameVal)
    End If

    Select Case baseUpper
        Case "CON", "PRN", "AUX", "NUL", _
             "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", _
             "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
            GuardReservedWindowsName = "_" & nameVal
        Case Else
            GuardReservedWindowsName = nameVal
    End Select
End Function

' ------------------------------------------------------------------------------
' Joins a folder path and child name with a single backslash.
' ------------------------------------------------------------------------------
Private Function JoinPath(ByVal parentPath As String, ByVal childName As String) As String
    If Right$(parentPath, 1) = "\" Then
        JoinPath = parentPath & childName
    Else
        JoinPath = parentPath & "\" & childName
    End If
End Function

' ------------------------------------------------------------------------------
' Normalizes SAVE_PATH by trimming spaces and trailing slashes (except root).
' ------------------------------------------------------------------------------
Private Function NormalizeBasePath(ByVal rawPath As String) As String
    Dim p As String
    p = Trim$(rawPath)
    p = Replace$(p, "/", "\")

    Do While Len(p) > 3 And Right$(p, 1) = "\"
        p = Left$(p, Len(p) - 1)
    Loop

    NormalizeBasePath = p
End Function

' ------------------------------------------------------------------------------
' Recursively creates folderPath and any missing parent directories via FSO.
' ------------------------------------------------------------------------------
Private Sub EnsureFolderExists(ByVal fso As Object, ByVal folderPath As String)
    Dim cleanPath As String
    Dim parentPath As String

    cleanPath = folderPath
    Do While Len(cleanPath) > 3 And Right$(cleanPath, 1) = "\"
        cleanPath = Left$(cleanPath, Len(cleanPath) - 1)
    Loop

    If Len(cleanPath) = 2 And Right$(cleanPath, 1) = ":" Then
        If Not fso.DriveExists(cleanPath) Then
            Err.Raise vbObjectError + 1001, "EnsureFolderExists", "Drive does not exist: " & cleanPath
        End If
        Exit Sub
    End If

    If fso.FolderExists(cleanPath) Then Exit Sub

    parentPath = fso.GetParentFolderName(cleanPath)
    If Len(parentPath) > 0 And StrComp(parentPath, cleanPath, vbTextCompare) <> 0 Then
        If Not fso.FolderExists(parentPath) Then
            EnsureFolderExists fso, parentPath
        End If
    End If

    fso.CreateFolder cleanPath
End Sub
