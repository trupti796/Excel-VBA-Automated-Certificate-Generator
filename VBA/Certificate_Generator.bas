Attribute VB_Name = "Module1"

Option Explicit

Sub Generate_Candidate_Certificates()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long

    Dim wordApp As Object
    Dim wordDoc As Object
    Dim wordShape As Object
    Dim textRange As Object

    Dim templatePath As Variant
    Dim destinationFolder As String
    Dim pdfPath As String

    Dim candidateID As String
    Dim candidateName As String
    Dim certificateDate As String
    Dim certificateID As String

    Dim shp As Object
    Dim successCount As Long
    Dim failedCount As Long

    On Error GoTo ErrorHandler

    'Use active worksheet
    Set ws = ActiveSheet

    'Find last candidate row using Column A
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If lastRow < 2 Then
        MsgBox "No candidate records found!", vbExclamation
        Exit Sub
    End If

    '----------------------------------
    ' STEP 1: Select Word Template
    '----------------------------------

    templatePath = Application.GetOpenFilename( _
        FileFilter:="Word Documents (*.docx;*.doc),*.docx;*.doc", _
        Title:="Select Certificate Word Template")

    If templatePath = False Then Exit Sub

    '----------------------------------
    ' STEP 2: Select Destination Folder
    '----------------------------------

    With Application.FileDialog(4)

        .Title = "Select Folder to Save PDF Certificates"
        .AllowMultiSelect = False

        If .Show <> -1 Then Exit Sub

        destinationFolder = .SelectedItems(1)

    End With

    '----------------------------------
    ' STEP 3: Open Microsoft Word
    '----------------------------------

    Set wordApp = CreateObject("Word.Application")

    wordApp.Visible = False

    Application.ScreenUpdating = False

    successCount = 0
    failedCount = 0

    '----------------------------------
    ' STEP 4: Process Each Candidate
    '----------------------------------

    For i = 2 To lastRow

        On Error GoTo CandidateError

        'Read Excel values
        candidateID = Trim(CStr(ws.Cells(i, "A").Value))
        candidateName = Trim(CStr(ws.Cells(i, "B").Value))

        If IsDate(ws.Cells(i, "C").Value) Then
            certificateDate = Format(ws.Cells(i, "C").Value, "dd-mm-yyyy")
        Else
            certificateDate = Trim(CStr(ws.Cells(i, "C").Value))
        End If

        certificateID = Trim(CStr(ws.Cells(i, "D").Value))

        'Skip empty candidate rows
        If candidateID = "" Then GoTo NextCandidate

        'Open original Word template
        Set wordDoc = wordApp.Documents.Open( _
            fileName:=CStr(templatePath), _
            ReadOnly:=True, _
            AddToRecentFiles:=False)

        '----------------------------------
        ' STEP 5: Replace Textbox Content
        '----------------------------------

        For Each shp In wordDoc.Shapes

            If shp.TextFrame.HasText Then

                Set textRange = shp.TextFrame.textRange

                With textRange.Find
                    .ClearFormatting
                    .Replacement.ClearFormatting
                    .Forward = True
                    .Wrap = 1
                    .Format = False
                    .MatchCase = False
                    .MatchWildcards = False

                    .Text = "<<CANDIDATE NAME>>"
                    .Replacement.Text = candidateName
                    .Execute Replace:=2

                    .Text = "<<DATE>>"
                    .Replacement.Text = certificateDate
                    .Execute Replace:=2

                    .Text = "<<CERTIFICATE ID>>"
                    .Replacement.Text = certificateID
                    .Execute Replace:=2

                End With

            End If

        Next shp

        'Also replace placeholders in document body
        'in case any placeholder is outside textboxes

        With wordDoc.Content.Find

            .ClearFormatting
            .Replacement.ClearFormatting
            .Forward = True
            .Wrap = 1
            .Format = False
            .MatchWildcards = False

            .Text = "<<CANDIDATE NAME>>"
            .Replacement.Text = candidateName
            .Execute Replace:=2

            .Text = "<<DATE>>"
            .Replacement.Text = certificateDate
            .Execute Replace:=2

            .Text = "<<CERTIFICATE ID>>"
            .Replacement.Text = certificateID
            .Execute Replace:=2

        End With

        '----------------------------------
        ' STEP 6: Generate PDF
        '----------------------------------

        pdfPath = destinationFolder & "\" & _
                  CleanFileName(candidateID) & "_Certificate.pdf"

        'Export Word document as PDF
        wordDoc.ExportAsFixedFormat _
            OutputFileName:=pdfPath, _
            ExportFormat:=17

        'Close current Word document
        wordDoc.Close SaveChanges:=False
        Set wordDoc = Nothing

        successCount = successCount + 1

NextCandidate:

        Set textRange = Nothing
        Set shp = Nothing

        On Error GoTo ErrorHandler

    Next i

    '----------------------------------
    ' STEP 7: Close Word
    '----------------------------------

    wordApp.Quit

    Set wordApp = Nothing

    Application.ScreenUpdating = True

    MsgBox "Certificate Generation Completed!" & vbCrLf & vbCrLf & _
           "Total Candidates: " & (lastRow - 1) & vbCrLf & _
           "PDFs Generated: " & successCount & vbCrLf & _
           "Failed: " & failedCount & vbCrLf & vbCrLf & _
           "Saved Location: " & destinationFolder, _
           vbInformation, "Certificate Generator"

    Exit Sub

'----------------------------------
' INDIVIDUAL CANDIDATE ERROR
'----------------------------------

CandidateError:

    failedCount = failedCount + 1

    On Error Resume Next

    If Not wordDoc Is Nothing Then
        wordDoc.Close SaveChanges:=False
        Set wordDoc = Nothing
    End If

    On Error GoTo ErrorHandler

    Resume NextCandidate

'----------------------------------
' GENERAL ERROR HANDLER
'----------------------------------

ErrorHandler:

    On Error Resume Next

    If Not wordDoc Is Nothing Then
        wordDoc.Close SaveChanges:=False
    End If

    If Not wordApp Is Nothing Then
        wordApp.Quit
    End If

    Application.ScreenUpdating = True

    MsgBox "Error: " & Err.Description, vbCritical, _
           "Certificate Generator"

    Set wordDoc = Nothing
    Set wordApp = Nothing

End Sub


'----------------------------------
' REMOVE INVALID FILE CHARACTERS
'----------------------------------

Function CleanFileName(ByVal fileName As String) As String

    Dim invalidChars As Variant
    Dim ch As Variant

    invalidChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    For Each ch In invalidChars
        fileName = Replace(fileName, ch, "_")
    Next ch

    CleanFileName = Trim(fileName)

End Function


