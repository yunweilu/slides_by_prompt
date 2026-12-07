Attribute VB_Name = "AutoRegenerate"
Option Explicit

' Keeps IguanaTex displays in sync with the LaTeX source stored in their LATEXADDIN tag
' when that source is changed by something other than the IguanaTex editor,
' e.g. an AI assistant running inside PowerPoint (see AI_EDITING.md).
'
' Tags used (on the display shape):
'   IGUANATEXRENDERED  hash of the LATEXADDIN text the picture was last compiled from
'   IGUANATEXSTATUS    "ok" after a successful compile, "error" after a failed one
'   IGUANATEXERROR     short LaTeX error message after a failed compile
'   IGUANATEXFAILED    hash of the source that failed (automatic mode does not retry it)
'
' A shape that has a LATEXADDIN tag but was never rendered by IguanaTex (e.g. a rectangle
' added by an assistant) is a placeholder: it gets replaced by a new display.

Private Const TAG_SOURCE As String = "LATEXADDIN"
Private Const TAG_RENDERED As String = "IGUANATEXRENDERED"
Private Const TAG_STATUS As String = "IGUANATEXSTATUS"
Private Const TAG_ERROR As String = "IGUANATEXERROR"
Private Const TAG_FAILED As String = "IGUANATEXFAILED"
Private Const TAG_TRIED As String = "IGUANATEXTRIED" ' temporary: holds the ID of the run that tried it
Private Const TAG_SEL As String = "IGUANATEXSEL"     ' temporary, to restore the selection
Private Const SETTING_AUTO As String = "AutoRegenerate"
Private Const MAX_ERROR_LENGTH As Long = 600
Private Const MAX_DISPLAYS_PER_SLIDE As Long = 500

' Quiet mode: set while regenerating from this module, so that LatexForm.ButtonRun_Click
' (and the helpers it calls) record errors instead of showing dialogs.
Public gQuietMode As Boolean
Public gQuietError As String
Public gQuietSucceeded As Boolean

Private mAppEvents As AppEventHandler
Private mHookedBy As String
Private mEventCount As Long
Private mLastEvent As String
Private mBusy As Boolean
Private mRunId As String
Private mRunCounter As Long
Private mAutoSettingLoaded As Boolean
Private mAutoOn As Boolean
Private CrcTable(0 To 255) As Long
Private CrcTableReady As Boolean


' ===== Application events =====

' Application events must be held by a standard module: a variable on a UserForm is destroyed
' when the form is unloaded. Called at start-up and again from the commands below, in case the
' VBA project was reset (e.g. after a runtime error), which clears module variables.
Public Sub HookAppEvents(Optional ByVal Caller As String = "command")
    If mAppEvents Is Nothing Then
        Set mAppEvents = New AppEventHandler
        Set mAppEvents.App = Application
        mHookedBy = Caller
    End If
End Sub

' Ribbon onLoad callback: runs whenever the add-in is loaded, also on Mac
Public Sub IguanaTex_OnRibbonLoad(ribbon As IRibbonUI)
    HookAppEvents "ribbon"
End Sub

Public Sub NoteAppEvent(ByVal EventName As String)
    mEventCount = mEventCount + 1
    mLastEvent = EventName
End Sub

' For troubleshooting, e.g. from AppleScript: run VB macro macro name "AutoRegenerateStatus"
Public Function AutoRegenerateStatus() As String
    AutoRegenerateStatus = "hooked=" & CStr(Not mAppEvents Is Nothing) & " by " & mHookedBy & _
                           "; auto=" & CStr(IsAutoRegenerateOn()) & "; events=" & mEventCount & " (last: " & mLastEvent & ")"
End Function


' ===== Commands =====

' Ribbon button / macro: regenerate every changed display in the active presentation.
Public Sub RegenerateChangedDisplays()
    HookAppEvents
    If mBusy Then Exit Sub
    If Not CanRunNow() Then
        MsgBox "Please switch to Normal view (and close any IguanaTex window or slide show) first.", , "IguanaTex"
        Exit Sub
    End If
    mBusy = True
    NewRunId
    On Error GoTo Cleanup

    Dim OrigIndex As Long
    OrigIndex = ActiveWindow.View.Slide.SlideIndex
    MarkSelection

    Dim vSl As Slide
    Dim Updated As Long, Failed As Long
    Dim Failures As String
    For Each vSl In ActivePresentation.Slides
        If Not FindNextDisplay(vSl, True) Is Nothing Then
            ActiveWindow.View.GotoSlide vSl.SlideIndex
            ProcessSlide vSl, True, Updated, Failed, Failures
        End If
    Next vSl

    ActiveWindow.View.GotoSlide OrigIndex
    If Updated + Failed > 0 Then
        RestoreSelection ActivePresentation.Slides(OrigIndex)
    Else
        ClearTagOnSlide ActivePresentation.Slides(OrigIndex), TAG_SEL
    End If
    mBusy = False

    If Failed > 0 Then
        MsgBox Updated & " display(s) updated, " & Failed & " failed (old picture kept):" & vbCrLf & Failures, _
               vbExclamation, "IguanaTex"
    ElseIf Updated > 0 Then
        MsgBox Updated & " display(s) updated.", vbInformation, "IguanaTex"
    Else
        MsgBox "All IguanaTex displays are up to date.", vbInformation, "IguanaTex"
    End If
    Exit Sub

Cleanup:
    Dim ErrDescription As String
    ErrDescription = Err.Description
    On Error Resume Next
    ClearTagOnSlide ActivePresentation.Slides(OrigIndex), TAG_SEL
    mBusy = False
    gQuietMode = False
    MsgBox "Updating changed displays stopped: " & ErrDescription, vbExclamation, "IguanaTex"
End Sub

' Called from application events: regenerate changed displays on the current slide, silently.
Public Sub AutoCheckCurrentSlide()
    If mBusy Then Exit Sub
    If Not IsAutoRegenerateOn() Then Exit Sub
    If Not CanRunNow() Then Exit Sub
    mBusy = True
    NewRunId
    On Error GoTo Cleanup

    Dim vSl As Slide
    Set vSl = ActiveWindow.View.Slide
    Dim Pres As Presentation
    Set Pres = vSl.Parent
    Dim WasSaved As Boolean
    WasSaved = Pres.Saved

    If FindNextDisplay(vSl, False) Is Nothing Then
        ' Nothing to do. Checking may have stamped displays from older versions: don't mark the file as modified.
        If WasSaved Then Pres.Saved = msoTrue
    Else
        Dim Updated As Long, Failed As Long
        Dim Failures As String
        MarkSelection
        ProcessSlide vSl, False, Updated, Failed, Failures
        RestoreSelection vSl
        If Failed > 0 Then Debug.Print "IguanaTex: " & Failures
    End If

Cleanup:
    If Not vSl Is Nothing Then ClearTagOnSlide vSl, TAG_SEL
    mBusy = False
    gQuietMode = False
End Sub

' Called when a presentation opens: record that displays from older IguanaTex versions are up to date.
Public Sub StampPresentation(ByVal Pres As Presentation)
    If mBusy Then Exit Sub
    On Error Resume Next
    Dim WasSaved As Boolean
    WasSaved = Pres.Saved
    Dim vSl As Slide, vSh As Shape, child As Shape
    For Each vSl In Pres.Slides
        For Each vSh In vSl.Shapes
            If HasSource(vSh) Then
                StampIfMissing vSh
            ElseIf vSh.Type = msoGroup Then
                For Each child In vSh.GroupItems
                    If HasSource(child) Then StampIfMissing child
                Next child
            End If
        Next vSh
    Next vSl
    If WasSaved Then Pres.Saved = msoTrue
End Sub


' ===== Automatic mode setting =====

Public Function IsAutoRegenerateOn() As Boolean
    If Not mAutoSettingLoaded Then
        mAutoOn = CBool(GetITSetting(SETTING_AUTO, True))
        mAutoSettingLoaded = True
    End If
    IsAutoRegenerateOn = mAutoOn
End Function

Public Sub SetAutoRegenerate(ByVal value As Boolean)
    SetITSetting SETTING_AUTO, REG_DWORD, BoolToInt(value)
    mAutoOn = value
    mAutoSettingLoaded = True
End Sub

' Macro / menu item
Public Sub ToggleAutoRegenerate()
    HookAppEvents
    SetAutoRegenerate Not IsAutoRegenerateOn()
    If IsAutoRegenerateOn() Then
        MsgBox "Changed IguanaTex displays will now update automatically.", vbInformation, "IguanaTex"
    Else
        MsgBox "Automatic update of changed IguanaTex displays is now off.", vbInformation, "IguanaTex"
    End If
End Sub

' Ribbon toggle button callbacks
Public Sub AutoRegenerate_GetPressed(control As IRibbonControl, ByRef returnedVal)
    HookAppEvents
    returnedVal = IsAutoRegenerateOn()
End Sub

Public Sub AutoRegenerate_OnToggle(control As IRibbonControl, pressed As Boolean)
    HookAppEvents
    SetAutoRegenerate pressed
End Sub


' ===== Change detection =====

Private Sub NewRunId()
    mRunCounter = mRunCounter + 1
    mRunId = Format$(Now, "yyyymmddhhnnss") & "-" & CStr(mRunCounter)
End Sub

' Hash of a LaTeX source; line endings are normalized so that CRLF/LF differences don't count as a change.
Public Function LatexSourceHash(ByVal LatexText As String) As String
    Dim s As String
    s = Replace(LatexText, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    LatexSourceHash = "v1:" & CStr(Len(s)) & ":" & Crc32Hex(s)
End Function

Private Function HasSource(ByVal vSh As Shape) As Boolean
    HasSource = (vSh.Tags.item(TAG_SOURCE) <> vbNullString)
End Function

' A shape carrying LaTeX that IguanaTex never rendered, e.g. a rectangle added by an assistant
Private Function IsPlaceholder(ByVal vSh As Shape) As Boolean
    IsPlaceholder = False
    If vSh.Type = msoPicture Or vSh.Type = msoGroup Then Exit Function
    With vSh.Tags
        If .item(TAG_RENDERED) <> vbNullString Then Exit Function
        If .item("ORIGINALWIDTH") <> vbNullString Then Exit Function
        If .item("OUTPUTTYPE") <> vbNullString Then Exit Function
        If .item("EMFchild") <> vbNullString Then Exit Function
        ' Tags that every display rendered by IguanaTex has, even from old versions
        If .item("TRANSPARENCY") <> vbNullString Then Exit Function
        If .item("TRANSPARENT") <> vbNullString Then Exit Function
        If .item("LATEXENGINEID") <> vbNullString Then Exit Function
    End With
    IsPlaceholder = True
End Function

' A Shape display (group) stores its source both on the group and on its first item: use whichever was edited.
Private Function CurrentSource(ByVal vSh As Shape) As String
    Dim src As String
    src = vSh.Tags.item(TAG_SOURCE)
    If vSh.Type = msoGroup Then
        Dim Rendered As String
        Rendered = vSh.Tags.item(TAG_RENDERED)
        If Rendered <> vbNullString Then
            If LatexSourceHash(src) = Rendered Then
                Dim ChildSrc As String
                ChildSrc = vSh.GroupItems(1).Tags.item(TAG_SOURCE)
                If ChildSrc <> vbNullString Then
                    If LatexSourceHash(ChildSrc) <> Rendered Then src = ChildSrc
                End If
            End If
        End If
    End If
    CurrentSource = src
End Function

Private Sub StampIfMissing(ByVal vSh As Shape)
    If vSh.Tags.item(TAG_RENDERED) = vbNullString And Not IsPlaceholder(vSh) Then
        vSh.Tags.Add TAG_RENDERED, LatexSourceHash(vSh.Tags.item(TAG_SOURCE))
    End If
End Sub

Private Function NeedsWork(ByVal vSh As Shape, ByVal InGroup As Boolean, ByVal RetryFailed As Boolean) As Boolean
    NeedsWork = False
    If mRunId <> vbNullString And vSh.Tags.item(TAG_TRIED) = mRunId Then Exit Function ' already failed during this run

    Dim Hash As String
    Hash = LatexSourceHash(CurrentSource(vSh))
    If Not RetryFailed Then
        If vSh.Tags.item(TAG_FAILED) = Hash Then Exit Function
    End If

    If IsPlaceholder(vSh) Then
        If InGroup Then
            ' We would not be able to put the new display back into the group
            If vSh.Tags.item(TAG_FAILED) <> Hash Then
                MarkFailed vSh, Hash, "IguanaTex cannot create a display from a placeholder inside a group. Ungroup it first."
            End If
        Else
            NeedsWork = True
        End If
        Exit Function
    End If

    If vSh.Tags.item(TAG_RENDERED) = vbNullString Then
        ' Display from an older IguanaTex version: assume the picture matches its source
        vSh.Tags.Add TAG_RENDERED, Hash
        Exit Function
    End If

    NeedsWork = (Hash <> vSh.Tags.item(TAG_RENDERED))
End Function

' First display on the slide that needs to be (re)generated, or Nothing. Displays inside groups are included.
Private Function FindNextDisplay(ByVal vSl As Slide, ByVal RetryFailed As Boolean) As Shape
    Dim vSh As Shape, child As Shape
    For Each vSh In vSl.Shapes
        If HasSource(vSh) Then
            If NeedsWork(vSh, False, RetryFailed) Then
                Set FindNextDisplay = vSh
                Exit Function
            End If
        ElseIf vSh.Type = msoGroup Then
            For Each child In vSh.GroupItems
                If HasSource(child) Then
                    If NeedsWork(child, True, RetryFailed) Then
                        Set FindNextDisplay = child
                        Exit Function
                    End If
                End If
            Next child
        End If
    Next vSh
    Set FindNextDisplay = Nothing
End Function


' ===== Regeneration =====

' Regenerates displays one at a time, re-scanning after each one, because regenerating
' replaces shapes (and regroups groups), so shape references do not survive.
Private Sub ProcessSlide(ByVal vSl As Slide, ByVal RetryFailed As Boolean, _
                         ByRef Updated As Long, ByRef Failed As Long, ByRef Failures As String)
    Dim vSh As Shape
    Dim ErrorText As String
    Dim n As Long
    For n = 1 To MAX_DISPLAYS_PER_SLIDE
        Set vSh = FindNextDisplay(vSl, RetryFailed)
        If vSh Is Nothing Then Exit For
        If RegenerateOne(vSh, ErrorText) Then
            Updated = Updated + 1
        Else
            Failed = Failed + 1
            If Failed <= 5 Then
                Failures = Failures & vbCrLf & "Slide " & vSl.SlideIndex & ": " & Left$(ErrorText, 200)
            End If
        End If
    Next n
    ClearTagOnSlide vSl, TAG_TRIED
End Sub

Private Function RegenerateOne(ByVal vSh As Shape, ByRef ErrorText As String) As Boolean
    Dim src As String, Hash As String
    src = CurrentSource(vSh)
    Hash = LatexSourceHash(src)

    Dim IsNew As Boolean
    IsNew = IsPlaceholder(vSh)
    Dim WasSelected As Boolean, ParentWasSelected As Boolean
    WasSelected = (vSh.Tags.item(TAG_SEL) <> vbNullString)
    ParentWasSelected = ParentGroupHasTag(vSh, TAG_SEL)

    UnloadFormIfLoaded "LatexForm" ' start from a clean editor state
    gQuietMode = True
    gQuietError = vbNullString
    gQuietSucceeded = False

    On Error GoTo UnexpectedError
    Load LatexForm
    vSh.Select
    If IsNew Then
        PrepareNewDisplay vSh, WrapIfBodyOnly(src)
    Else
        LatexForm.RetrieveOldShapeInfo vSh, WrapIfBodyOnly(src)
    End If
    LatexForm.ButtonRun_Click
    On Error GoTo 0

Finish:
    On Error GoTo 0
    gQuietMode = False
    UnloadFormIfLoaded "LatexForm"

    If gQuietSucceeded Then
        On Error Resume Next
        Dim NewShape As Shape
        Set NewShape = SelectedShape() ' ButtonRun_Click selects the new display
        If IsNew Then ReplacePlaceholder vSh, NewShape
        If WasSelected Then NewShape.Tags.Add TAG_SEL, "1"
        If ParentWasSelected Then NewShape.ParentGroup.Tags.Add TAG_SEL, "1"
        On Error GoTo 0
        RegenerateOne = True
    Else
        ErrorText = gQuietError
        If ErrorText = vbNullString Then ErrorText = "LaTeX compilation failed."
        MarkFailed vSh, Hash, ErrorText
        On Error Resume Next
        vSh.Tags.Add TAG_TRIED, mRunId
        On Error GoTo 0
        RegenerateOne = False
    End If
    Exit Function

UnexpectedError:
    ' gQuietSucceeded stays True if the error happened after the new display was in place
    If gQuietError = vbNullString Then gQuietError = "Unexpected error: " & Err.Description
    Resume Finish
End Function

' Set up the editor to create a new display at the placeholder's position
Private Sub PrepareNewDisplay(ByVal Placeholder As Shape, ByVal LatexText As String)
    LatexForm.ButtonRun.Caption = "Generate"
    LatexForm.CheckBoxReset.Visible = False
    LatexForm.TextWindow1.Text = LatexText
    LatexForm.TextWindow1.SelStart = 0
    ' Optional settings an assistant may put on the placeholder; otherwise the defaults from Main Settings apply
    Dim SizeTag As String
    SizeTag = Placeholder.Tags.item("IGUANATEXSIZE")
    If IsNumeric(SizeTag) Then
        If val(SizeTag) > 0 Then LatexForm.textboxSize.Text = CStr(val(SizeTag))
    End If
    SetListIndexFromTag LatexForm.ComboBoxLaTexEngine, Placeholder.Tags.item("LATEXENGINEID")
    SetListIndexFromTag LatexForm.ComboBoxBitmapVector, Placeholder.Tags.item("BitmapVector")
End Sub

Private Sub SetListIndexFromTag(ByVal Combo As Object, ByVal TagValue As String)
    If IsNumeric(TagValue) Then
        Dim idx As Long
        idx = CLng(val(TagValue))
        If idx >= 0 And idx < Combo.ListCount Then Combo.ListIndex = idx
    End If
End Sub

' The new display takes over the placeholder's animations and z-order, then the placeholder is deleted
Private Sub ReplacePlaceholder(ByVal Placeholder As Shape, ByVal NewShape As Shape)
    On Error Resume Next
    Dim eff As Effect
    For Each eff In Placeholder.Parent.TimeLine.MainSequence
        If eff.Shape.Name = Placeholder.Name Then eff.Shape = NewShape
    Next eff
    Dim n As Long
    NewShape.ZOrder msoBringToFront
    For n = 1 To 1000
        If NewShape.ZOrderPosition <= Placeholder.ZOrderPosition + 1 Then Exit For
        NewShape.ZOrder msoSendBackward
    Next n
    Placeholder.Delete
End Sub

Private Function WrapIfBodyOnly(ByVal LatexText As String) As String
    If InStr(1, LatexText, "\documentclass", vbBinaryCompare) > 0 Then
        WrapIfBodyOnly = LatexText
    Else
        WrapIfBodyOnly = DEFAULT_LATEX_CODE_PRE & LatexText & DEFAULT_LATEX_CODE_POST
    End If
End Function

Private Sub MarkFailed(ByVal vSh As Shape, ByVal Hash As String, ByVal ErrorText As String)
    On Error Resume Next ' the shape may be gone after an unexpected error
    With vSh.Tags
        .Add TAG_STATUS, "error"
        .Add TAG_ERROR, Left$(ErrorText, MAX_ERROR_LENGTH)
        .Add TAG_FAILED, Hash
    End With
End Sub

' Short version of a LaTeX log: the "! ..." error lines and the source line they refer to
Public Function SummarizeLatexLog(ByVal LogFile As String) As String
    Dim txt As String
    txt = ReadAll(LogFile)
    txt = Replace(Replace(txt, vbCrLf, vbLf), vbCr, vbLf)
    Dim Lines() As String
    Lines = Split(txt, vbLf)
    Dim i As Long, j As Long, Found As Long
    Dim res As String
    For i = LBound(Lines) To UBound(Lines)
        If Left$(Lines(i), 1) = "!" Then
            If res <> vbNullString Then res = res & vbLf
            res = res & Lines(i)
            For j = i + 1 To i + 10
                If j > UBound(Lines) Then Exit For
                If Left$(Lines(j), 2) = "l." Then
                    res = res & " [" & Trim$(Lines(j)) & "]"
                    Exit For
                End If
            Next j
            Found = Found + 1
            If Found >= 3 Then Exit For
        End If
    Next i
    If res = vbNullString Then res = "LaTeX compilation failed (no error message found in the log)."
    SummarizeLatexLog = Left$(res, MAX_ERROR_LENGTH)
End Function


' ===== Environment checks =====

Private Function CanRunNow() As Boolean
    CanRunNow = False
    On Error GoTo NotPossible
    If SlideShowWindows.count > 0 Then Exit Function
    If Windows.count = 0 Then Exit Function
    If AnyFormVisible() Then Exit Function ' an IguanaTex window or a regeneration is in progress
    Select Case ActiveWindow.ViewType
        Case ppViewNormal, ppViewSlide
        Case Else
            Exit Function
    End Select
    If ActiveWindow.View.Slide Is Nothing Then Exit Function
    CanRunNow = True
    Exit Function
NotPossible:
    CanRunNow = False
End Function

Private Function AnyFormVisible() As Boolean
    Dim f As Object
    AnyFormVisible = False
    On Error Resume Next
    For Each f In VBA.UserForms
        If f.Visible Then
            AnyFormVisible = True
            Exit Function
        End If
    Next f
End Function

Private Sub UnloadFormIfLoaded(ByVal FormName As String)
    Dim i As Long
    On Error Resume Next
    For i = VBA.UserForms.count - 1 To 0 Step -1
        If VBA.UserForms(i).Name = FormName Then Unload VBA.UserForms(i)
    Next i
End Sub


' ===== Selection helpers =====

Private Function SelectedShape() As Shape
    On Error Resume Next
    With ActiveWindow.Selection
        If .HasChildShapeRange Then
            Set SelectedShape = .ChildShapeRange(1)
        Else
            Set SelectedShape = .ShapeRange(1)
        End If
    End With
End Function

Private Function ParentGroupHasTag(ByVal vSh As Shape, ByVal TagName As String) As Boolean
    Dim pg As Shape
    ParentGroupHasTag = False
    On Error Resume Next
    Set pg = vSh.ParentGroup ' raises an error if the shape is not in a group
    If Not pg Is Nothing Then ParentGroupHasTag = (pg.Tags.item(TagName) <> vbNullString)
End Function

' Tag the selected shapes, so the selection can be restored after they have been replaced
Private Sub MarkSelection()
    Dim s As Shape
    On Error Resume Next
    With ActiveWindow.Selection
        If .Type <> ppSelectionShapes And .Type <> ppSelectionText Then Exit Sub
        If .HasChildShapeRange Then
            For Each s In .ChildShapeRange
                s.Tags.Add TAG_SEL, "1"
            Next s
        Else
            For Each s In .ShapeRange
                s.Tags.Add TAG_SEL, "1"
            Next s
        End If
    End With
End Sub

Private Sub RestoreSelection(ByVal vSl As Slide)
    Dim vSh As Shape, child As Shape
    Dim First As Boolean
    First = True
    On Error Resume Next
    For Each vSh In vSl.Shapes
        If vSh.Tags.item(TAG_SEL) <> vbNullString Then
            vSh.Tags.Delete TAG_SEL
            vSh.Select IIf(First, msoTrue, msoFalse)
            First = False
        ElseIf vSh.Type = msoGroup Then
            For Each child In vSh.GroupItems
                If child.Tags.item(TAG_SEL) <> vbNullString Then
                    child.Tags.Delete TAG_SEL
                    child.Select IIf(First, msoTrue, msoFalse)
                    First = False
                End If
            Next child
        End If
    Next vSh
    If First Then ActiveWindow.Selection.Unselect
End Sub

Private Sub ClearTagOnSlide(ByVal vSl As Slide, ByVal TagName As String)
    Dim vSh As Shape, child As Shape
    On Error Resume Next
    For Each vSh In vSl.Shapes
        If vSh.Tags.item(TagName) <> vbNullString Then vSh.Tags.Delete TagName
        If vSh.Type = msoGroup Then
            For Each child In vSh.GroupItems
                If child.Tags.item(TagName) <> vbNullString Then child.Tags.Delete TagName
            Next child
        End If
    Next vSh
End Sub


' ===== CRC32 (pure VBA, works on Windows and Mac) =====

Private Function Crc32Hex(ByVal s As String) As String
    If Not CrcTableReady Then InitCrcTable
    Dim crc As Long
    crc = &HFFFFFFFF
    If Len(s) > 0 Then
        Dim b() As Byte
        b = s ' UTF-16LE bytes
        Dim i As Long
        For i = LBound(b) To UBound(b)
            crc = CrcTable((crc Xor b(i)) And &HFF) Xor ShiftRight8(crc)
        Next i
    End If
    crc = crc Xor &HFFFFFFFF
    Crc32Hex = Right$("00000000" & Hex$(crc), 8)
End Function

Private Sub InitCrcTable()
    Dim i As Long, j As Long, c As Long
    For i = 0 To 255
        c = i
        For j = 1 To 8
            If (c And 1) <> 0 Then
                c = ShiftRight1(c) Xor &HEDB88320
            Else
                c = ShiftRight1(c)
            End If
        Next j
        CrcTable(i) = c
    Next i
    CrcTableReady = True
End Sub

' Logical (unsigned) right shifts of a 32-bit value
Private Function ShiftRight1(ByVal v As Long) As Long
    ShiftRight1 = ((v And &HFFFFFFFE) \ 2) And &H7FFFFFFF
End Function

Private Function ShiftRight8(ByVal v As Long) As Long
    ShiftRight8 = ((v And &HFFFFFF00) \ &H100) And &HFFFFFF
End Function
