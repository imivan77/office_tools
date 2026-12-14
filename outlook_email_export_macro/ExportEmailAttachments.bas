Attribute VB_Name = "ExportEmailAttachments"
Option Explicit

' ==============================================================================
' Outlook Macro: Export Selected Email Attachments
' ------------------------------------------------------------------------------
' For each selected email in Outlook (Explorer single/multi-select or an open
' Inspector window), creates a folder under ASSIGNED_PATH named:
'     <Subject> DD_MM_YYYY HH_mm_ss
' (with Windows-invalid folder characters replaced) and saves all downloadable
' attachments into that folder.
'
' Inline/embedded signature images and emails with no downloadable attachments
' are skipped by default without creating empty folders.
' ==============================================================================

' === USER CONFIGURATION =======================================================
Private Const ASSIGNED_PATH As String = "C:\OutlookExports"
Private Const INVALID_CHAR_REPLACEMENT As String = "_"
Private Const MAX_SUBJECT_LENGTH As Long = 100
Private Const SKIP_INLINE_IMAGES As Boolean = True
Private Const INCLUDE_EMBEDDED_ITEMS As Boolean = True
' ==============================================================================

' MAPI property schemas for reliable inline/signature image detection
Private Const PR_ATTACH_FLAGS As String = "http://schemas.microsoft.com/mapi/proptag/0x37140003"
Private Const PR_ATTACHMENT_HIDDEN As String = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
Private Const PR_ATTACH_CONTENT_ID_W As String = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
Private Const PR_ATTACH_CONTENT_ID_A As String = "http://schemas.microsoft.com/mapi/proptag/0x3712001E"
Private Const ATT_MHTML_REF As Long = 4

' Windows path budget constants
Private Const MAX_WINDOWS_PATH As Long = 255
Private Const MIN_FILENAME_BUDGET As Long = 60

' ------------------------------------------------------------------------------
' Main entry point: run this macro from Alt+F8, Ribbon, or Quick Access Toolbar.
' ------------------------------------------------------------------------------
Public Sub ExportSelectedEmailAttachments()
    On Error GoTo FatalErrHandler

    Dim fso As Object
    Dim basePath As String
    Dim itemsToProcess As Collection
    Dim itemObj As Object
    Dim mail As Outlook.MailItem
    Dim validAttachments As Collection
    Dim targetFolder As String
    Dim exportedEmails As Long
    Dim savedAttachments As Long
    Dim skippedNoAttachments As Long
    Dim skippedNonMail As Long
    Dim failedAttachments As Long
    Dim errorLog As String
    Dim savedForMail As Long
    Dim failedForMail As Long
    Dim summaryMsg As String

    basePath = NormalizeBasePath(ASSIGNED_PATH)
    If Len(basePath) = 0 Then
        MsgBox "ASSIGNED_PATH is empty. Please configure a valid folder path at the top of the macro.", _
               vbExclamation, "Export Email Attachments"
        Exit Sub
    End If

    Set itemsToProcess = CollectSelectedItems()
    If itemsToProcess Is Nothing Or itemsToProcess.Count = 0 Then
        MsgBox "No emails are currently selected or open." & vbCrLf & _
               "Select one or more emails in Outlook (or open an email window) and run the macro again.", _
               vbInformation, "Export Email Attachments"
        Exit Sub
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    EnsureFolderExists fso, basePath

    For Each itemObj In itemsToProcess
        If Not IsMailItem(itemObj) Then
            skippedNonMail = skippedNonMail + 1
        Else
            Set mail = itemObj
            Set validAttachments = GetDownloadableAttachments(mail)

            If validAttachments.Count = 0 Then
                skippedNoAttachments = skippedNoAttachments + 1
            Else
                targetFolder = JoinPath(basePath, BuildEmailFolderName(mail, basePath))
                EnsureFolderExists fso, targetFolder

                savedForMail = 0
                failedForMail = 0
                SaveAttachmentsToFolder fso, validAttachments, targetFolder, savedForMail, failedForMail, errorLog

                savedAttachments = savedAttachments + savedForMail
                failedAttachments = failedAttachments + failedForMail
                If savedForMail > 0 Then
                    exportedEmails = exportedEmails + 1
                End If
            End If
        End If
    Next itemObj

    summaryMsg = "Export complete." & vbCrLf & vbCrLf & _
                 "Destination root: " & basePath & vbCrLf & _
                 "Emails exported: " & CStr(exportedEmails) & vbCrLf & _
                 "Attachments saved: " & CStr(savedAttachments) & vbCrLf & _
                 "Emails skipped (no downloadable attachments): " & CStr(skippedNoAttachments)

    If skippedNonMail > 0 Then
        summaryMsg = summaryMsg & vbCrLf & "Non-email items skipped: " & CStr(skippedNonMail)
    End If

    If failedAttachments > 0 Then
        summaryMsg = summaryMsg & vbCrLf & "Attachments failed: " & CStr(failedAttachments) & vbCrLf & vbCrLf & _
                     "Errors:" & vbCrLf & errorLog
        MsgBox summaryMsg, vbExclamation, "Export Email Attachments"
    Else
        MsgBox summaryMsg, vbInformation, "Export Email Attachments"
    End If

    Exit Sub

FatalErrHandler:
    MsgBox "Failed to export email attachments." & vbCrLf & vbCrLf & _
           "Error " & CStr(Err.Number) & ": " & Err.Description, _
           vbCritical, "Export Email Attachments"
End Sub

' ------------------------------------------------------------------------------
' Collects selected items from ActiveExplorer or CurrentItem from ActiveInspector.
' ------------------------------------------------------------------------------
Private Function CollectSelectedItems() As Collection
    Dim result As New Collection
    Dim activeWin As Object
    Dim winType As String
    Dim exp As Outlook.Explorer
    Dim insp As Outlook.Inspector
    Dim sel As Outlook.Selection
    Dim idx As Long

    Set activeWin = Application.ActiveWindow
    If activeWin Is Nothing Then
        Set CollectSelectedItems = result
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

    Set CollectSelectedItems = result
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
' Filters an email's attachments to only downloadable, non-inline attachments.
' ------------------------------------------------------------------------------
Private Function GetDownloadableAttachments(ByVal mail As Outlook.MailItem) As Collection
    Dim validList As New Collection
    Dim att As Outlook.Attachment
    Dim htmlBody As String

    If mail.Attachments.Count = 0 Then
        Set GetDownloadableAttachments = validList
        Exit Function
    End If

    htmlBody = TryGetHtmlBody(mail)

    For Each att In mail.Attachments
        If att.Type = olByValue Then
            If SKIP_INLINE_IMAGES Then
                If Not IsInlineAttachment(att, htmlBody) Then
                    validList.Add att
                End If
            Else
                validList.Add att
            End If
        ElseIf att.Type = olEmbeddeditem Then
            If INCLUDE_EMBEDDED_ITEMS Then
                validList.Add att
            End If
        End If
        ' olOLE and olByReference are intentionally skipped
    Next att

    Set GetDownloadableAttachments = validList
End Function

' ------------------------------------------------------------------------------
' Detects inline/embedded images (e.g., email signature logos) using MAPI flags,
' hidden attribute, and CID references in the HTML body.
' ------------------------------------------------------------------------------
Private Function IsInlineAttachment(ByVal att As Outlook.Attachment, ByVal htmlBody As String) As Boolean
    Dim pa As Outlook.PropertyAccessor
    Dim isHidden As Boolean
    Dim attachFlags As Long
    Dim contentId As String

    On Error GoTo FallbackNotInline
    Set pa = att.PropertyAccessor
    If pa Is Nothing Then
        IsInlineAttachment = False
        Exit Function
    End If

    isHidden = CBool(TryGetMapiProperty(pa, PR_ATTACHMENT_HIDDEN, False))
    If isHidden Then
        IsInlineAttachment = True
        Exit Function
    End If

    attachFlags = CLng(TryGetMapiProperty(pa, PR_ATTACH_FLAGS, 0))
    If (attachFlags And ATT_MHTML_REF) <> 0 Then
        IsInlineAttachment = True
        Exit Function
    End If

    contentId = CStr(TryGetMapiProperty(pa, PR_ATTACH_CONTENT_ID_W, ""))
    If Len(contentId) = 0 Then
        contentId = CStr(TryGetMapiProperty(pa, PR_ATTACH_CONTENT_ID_A, ""))
    End If

    contentId = Trim$(contentId)
    If Left$(contentId, 1) = "<" And Right$(contentId, 1) = ">" And Len(contentId) > 2 Then
        contentId = Mid$(contentId, 2, Len(contentId) - 2)
    End If

    If Len(contentId) > 0 And Len(htmlBody) > 0 Then
        If InStr(1, htmlBody, "cid:" & contentId, vbTextCompare) > 0 Then
            IsInlineAttachment = True
            Exit Function
        End If
    End If

    IsInlineAttachment = False
    Exit Function

FallbackNotInline:
    IsInlineAttachment = False
End Function

' ------------------------------------------------------------------------------
' Safely retrieves a MAPI property value, returning defaultVal if unavailable.
' ------------------------------------------------------------------------------
Private Function TryGetMapiProperty(ByVal pa As Outlook.PropertyAccessor, ByVal schemaUrl As String, ByVal defaultVal As Variant) As Variant
    On Error Resume Next
    TryGetMapiProperty = pa.GetProperty(schemaUrl)
    If Err.Number <> 0 Then
        Err.Clear
        TryGetMapiProperty = defaultVal
    End If
    On Error GoTo 0
End Function

' ------------------------------------------------------------------------------
' Safely retrieves MailItem.HTMLBody (returns empty string for plain-text mail).
' ------------------------------------------------------------------------------
Private Function TryGetHtmlBody(ByVal mail As Outlook.MailItem) As String
    On Error Resume Next
    TryGetHtmlBody = mail.HTMLBody
    If Err.Number <> 0 Then
        Err.Clear
        TryGetHtmlBody = ""
    End If
    On Error GoTo 0
End Function

' ------------------------------------------------------------------------------
' Builds a Windows-safe folder name: <Subject> DD_MM_YYYY HH_mm_ss
' ------------------------------------------------------------------------------
Private Function BuildEmailFolderName(ByVal mail As Outlook.MailItem, ByVal basePath As String) As String
    Dim rawSubject As String
    Dim safeSubject As String
    Dim sentTimestamp As Date
    Dim rawDateText As String
    Dim safeDateText As String
    Dim maxSubjectChars As Long
    Dim pathBudgetForSubject As Long
    Dim folderName As String

    rawSubject = Trim$(mail.Subject)
    If Len(rawSubject) = 0 Then
        rawSubject = "(No Subject)"
    End If

    sentTimestamp = GetEmailTimestamp(mail)
    rawDateText = Format$(sentTimestamp, "dd_mm_yyyy hh\:nn\:ss")
    safeDateText = SanitizePathComponent(rawDateText, "00_00_0000 00_00_00")

    safeSubject = SanitizePathComponent(rawSubject, "(No Subject)")

    ' Cap subject length to MAX_SUBJECT_LENGTH and stay safely within Windows MAX_PATH
    maxSubjectChars = MAX_SUBJECT_LENGTH
    pathBudgetForSubject = MAX_WINDOWS_PATH - Len(basePath) - 1 - 1 - Len(safeDateText) - MIN_FILENAME_BUDGET
    If pathBudgetForSubject < maxSubjectChars Then
        maxSubjectChars = pathBudgetForSubject
    End If
    If maxSubjectChars < 10 Then
        maxSubjectChars = 10
    End If

    If Len(safeSubject) > maxSubjectChars Then
        safeSubject = TrimTrailingDotsAndSpaces(Left$(safeSubject, maxSubjectChars))
        If Len(safeSubject) = 0 Then
            safeSubject = "(No Subject)"
        End If
    End If

    folderName = safeSubject & " " & safeDateText
    folderName = TrimTrailingDotsAndSpaces(folderName)
    folderName = GuardReservedWindowsName(folderName)

    BuildEmailFolderName = folderName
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
' Saves all attachments in validAttachments into targetFolder, deduplicating names.
' ------------------------------------------------------------------------------
Private Sub SaveAttachmentsToFolder( _
    ByVal fso As Object, _
    ByVal validAttachments As Collection, _
    ByVal targetFolder As String, _
    ByRef savedCount As Long, _
    ByRef failedCount As Long, _
    ByRef errorLog As String)
    Dim att As Outlook.Attachment
    Dim safeFileName As String
    Dim destPath As String

    For Each att In validAttachments
        safeFileName = GetSafeAttachmentFileName(att)
        destPath = GetUniqueFilePath(fso, targetFolder, safeFileName)

        On Error Resume Next
        att.SaveAsFile destPath
        If Err.Number <> 0 Then
            failedCount = failedCount + 1
            If Len(errorLog) < 1500 Then
                errorLog = errorLog & "- " & safeFileName & ": " & Err.Description & vbCrLf
            End If
            Err.Clear
        Else
            savedCount = savedCount + 1
        End If
        On Error GoTo 0
    Next att
End Sub

' ------------------------------------------------------------------------------
' Extracts and sanitizes an attachment's filename (handling embedded .msg items).
' ------------------------------------------------------------------------------
Private Function GetSafeAttachmentFileName(ByVal att As Outlook.Attachment) As String
    Dim rawName As String

    On Error Resume Next
    rawName = att.FileName
    If Err.Number <> 0 Or Len(Trim$(rawName)) = 0 Then
        Err.Clear
        rawName = att.DisplayName
    End If
    If Err.Number <> 0 Or Len(Trim$(rawName)) = 0 Then
        Err.Clear
        rawName = "Attachment_" & CStr(att.Index)
    End If
    On Error GoTo 0

    If att.Type = olEmbeddeditem Then
        If LCase$(Right$(Trim$(rawName), 4)) <> ".msg" Then
            rawName = Trim$(rawName) & ".msg"
        End If
    End If

    GetSafeAttachmentFileName = SanitizePathComponent(rawName, "Attachment_" & CStr(att.Index))
End Function

' ------------------------------------------------------------------------------
' Ensures unique file path in targetFolder (appends " (1)", " (2)", etc.) and
' trims overly long base names to stay within Windows MAX_PATH limits.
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

    ' Reserve 8 chars for potential " (999)" collision suffix
    availBaseLen = MAX_WINDOWS_PATH - Len(targetFolder) - 1 - Len(ext) - 8
    If availBaseLen < 1 Then
        availBaseLen = 1
    End If

    If Len(baseName) > availBaseLen Then
        baseName = TrimTrailingDotsAndSpaces(Left$(baseName, availBaseLen))
        If Len(baseName) = 0 Then
            baseName = "file"
        End If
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

    ' Collapse repeated whitespace into a single space
    Do While InStr(1, result, "  ", vbBinaryCompare) > 0
        result = Replace$(result, "  ", " ")
    Loop

    result = TrimTrailingDotsAndSpaces(Trim$(result))

    If Len(result) = 0 Then
        result = fallbackName
    End If

    result = GuardReservedWindowsName(result)
    SanitizePathComponent = result
End Function

' ------------------------------------------------------------------------------
' Trims leading spaces and trailing dots/spaces (Windows silently drops trailing
' dots/spaces, which can cause FolderExists/SaveAsFile mismatches).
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
' Prefixes "_" if the base name (before the first ".") matches a reserved
' Windows device name (CON, PRN, AUX, NUL, COM1-COM9, LPT1-LPT9).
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
' Normalizes ASSIGNED_PATH by trimming spaces and trailing slashes (except root).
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

    ' Handle bare drive specification like "C:" -> check "C:\"
    If Len(cleanPath) = 2 And Right$(cleanPath, 1) = ":" Then
        If Not fso.DriveExists(cleanPath) Then
            Err.Raise vbObjectError + 1001, "EnsureFolderExists", "Drive does not exist: " & cleanPath
        End If
        Exit Sub
    End If

    If fso.FolderExists(cleanPath) Then
        Exit Sub
    End If

    parentPath = fso.GetParentFolderName(cleanPath)
    If Len(parentPath) > 0 And StrComp(parentPath, cleanPath, vbTextCompare) <> 0 Then
        If Not fso.FolderExists(parentPath) Then
            EnsureFolderExists fso, parentPath
        End If
    End If

    fso.CreateFolder cleanPath
End Sub
