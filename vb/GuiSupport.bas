Attribute VB_Name = "GuiSupport"
Option Explicit

Public gFamily As Integer
Public gGamma As Double
Public gSerpentine As Integer
Public gOptionsAccepted As Boolean
Public gCustomChosen As Boolean
' 고정 값 사용 옵션 중 Local Dark / CLAHE 전용 값
Public gSigma As Double
Public gStrength As Double
Public gFloor As Double
Public gClip As Double
' 변환 작업(frmProgress)의 결과
Public gJobSuccess As Boolean
Public gJobCancelled As Boolean
Public gJobMessage As String
' 출력 포맷 및 해상도 설정
Public gOutputCodec As String
Public gOutputContainer As String
Public gFaxRes As String

Public Function SelectOpenFile(ByVal owner As Long, ByVal filter As String, _
                               ByVal initialPath As String) As String
    Dim ofn As OPENFILENAME
    Dim hookProc As Long
    hookProc = GetDummyHookPointer()
    If hookProc = 0 Then Exit Function
    ofn.lStructSize = Len(ofn)
    ofn.hwndOwner = owner
    ofn.lpstrFilter = MakeDialogFilter(filter)
    ofn.nFilterIndex = 1
    ofn.lpstrFile = String$(1024, vbNullChar)
    ofn.nMaxFile = Len(ofn.lpstrFile)
    ofn.lpstrFileTitle = String$(260, vbNullChar)
    ofn.nMaxFileTitle = Len(ofn.lpstrFileTitle)
    ofn.lpstrInitialDir = ParentFolder(initialPath)
    ofn.lpstrTitle = "원본 이미지 선택"
    ofn.lpfnHook = hookProc
    ' OFN_EXPLORER를 지정하지 않고 훅을 켜 Win3.1 템플릿을 요청합니다.
    ofn.flags = OFN_ENABLEHOOK Or OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST
    If GetOpenFileNameA(ofn) <> 0 Then SelectOpenFile = Left$(ofn.lpstrFile, InStr(ofn.lpstrFile, vbNullChar) - 1)
End Function

Public Function SelectSaveFileEx(ByVal owner As Long, ByVal filter As String, _
                                 ByVal initialPath As String, ByRef filterIndex As Long) As String
    Dim ofn As OPENFILENAME
    Dim hookProc As Long
    hookProc = GetDummyHookPointer()
    If hookProc = 0 Then Exit Function
    ofn.lStructSize = Len(ofn)
    ofn.hwndOwner = owner
    ofn.lpstrFilter = MakeDialogFilter(filter)
    ofn.nFilterIndex = IIf(filterIndex > 0, filterIndex, 1)
    ofn.lpstrFile = String$(1024, vbNullChar)
    If Len(initialPath) > 0 Then Mid$(ofn.lpstrFile, 1, Len(initialPath)) = initialPath
    ofn.nMaxFile = Len(ofn.lpstrFile)
    ofn.lpstrFileTitle = String$(260, vbNullChar)
    ofn.nMaxFileTitle = Len(ofn.lpstrFileTitle)
    ofn.lpstrInitialDir = ParentFolder(initialPath)
    ofn.lpstrTitle = "팩스 출력 저장 위치"
    ofn.lpstrDefExt = "TIF"
    ofn.lpfnHook = hookProc
    ' OFN_EXPLORER를 지정하지 않고 훅을 켜 Win3.1 템플릿을 요청합니다.
    ofn.flags = OFN_ENABLEHOOK Or OFN_PATHMUSTEXIST Or OFN_OVERWRITEPROMPT
    If GetSaveFileNameA(ofn) <> 0 Then
        filterIndex = ofn.nFilterIndex
        SelectSaveFileEx = Left$(ofn.lpstrFile, InStr(ofn.lpstrFile, vbNullChar) - 1)
    End If
End Function

Public Function SelectSaveFile(ByVal owner As Long, ByVal filter As String, _
                               ByVal initialPath As String) As String
    Dim idx As Long
    idx = 1
    SelectSaveFile = SelectSaveFileEx(owner, filter, initialPath, idx)
End Function

Private Function MakeDialogFilter(ByVal source As String) As String
    Dim result As String
    Dim i As Long
    For i = 1 To Len(source)
        If Mid$(source, i, 1) = "|" Then
            result = result & vbNullChar
        Else
            result = result & Mid$(source, i, 1)
        End If
    Next i
    MakeDialogFilter = result & vbNullChar & vbNullChar
End Function

Private Function ParentFolder(ByVal path As String) As String
    Dim i As Long
    For i = Len(path) To 1 Step -1
        If Mid$(path, i, 1) = "\" Or Mid$(path, i, 1) = "/" Then
            ParentFolder = Left$(path, i - 1)
            Exit Function
        End If
    Next i
End Function

' 소수는 지역 설정과 무관하게 '.'로 변환기에 전달합니다. (Str$는 항상 '.')
Private Function Num(ByVal v As Double) As String
    Num = Trim$(Str$(v))
End Function

' 옵션 창에서 정한 값을 C 변환기(fax_engine_test)의 명령행 인자로 만듭니다.
Public Function BuildOptionArgs() As String
    Dim s As String
    Select Case gFamily
        Case 1
            s = " --family local_dark"
        Case 2
            s = " --family clahe"
        Case Else
            s = " --family gamma"
    End Select
    s = s & " --gamma " & Num(gGamma)
    s = s & " --serpentine " & IIf(gSerpentine <> 0, "1", "0")
    If gFamily = 1 Then
        s = s & " --sigma " & Num(gSigma) & " --strength " & Num(gStrength) & _
                " --floor " & Num(gFloor)
    ElseIf gFamily = 2 Then
        s = s & " --clip " & Num(gClip)
    End If
    BuildOptionArgs = s
End Function

Public Function LastPosition(ByVal value As String, ByVal findText As String) As Long
    Dim i As Long
    For i = Len(value) To 1 Step -1
        If Mid$(value, i, Len(findText)) = findText Then
            LastPosition = i
            Exit Function
        End If
    Next i
End Function

' 한 페이지만 변환하면 지정 이름을 사용하고, 범위 변환은 페이지 번호를 파일명에 붙입니다.
Public Function PageOutputName(ByVal selected As String, ByVal pageNumber As Long, _
                               ByVal firstPage As Long, ByVal lastPage As Long) As String
    Dim p As Long
    Dim stem As String
    Dim ext As String
    If firstPage = lastPage Then
        PageOutputName = selected
    Else
        p = LastPosition(selected, ".")
        stem = Left$(selected, p - 1)
        ext = Mid$(selected, p)
        PageOutputName = stem & "_p" & Format$(pageNumber, "0000") & ext
    End If
End Function



Public Sub EnsureOutputDefaults()
    If Len(gOutputCodec) = 0 Then gOutputCodec = "g3"
    If Len(gOutputContainer) = 0 Then gOutputContainer = "tiff"
    If Len(gFaxRes) = 0 Then gFaxRes = "fine"
End Sub

Public Sub ApplySaveFilterSelection(ByVal filterIndex As Long)
    EnsureOutputDefaults
    Select Case filterIndex
        Case 1: gOutputCodec = "g3": gOutputContainer = "tiff": gFaxRes = "fine"
        Case 2: gOutputCodec = "g3": gOutputContainer = "tiff": gFaxRes = "normal"
        Case 3: gOutputCodec = "g3": gOutputContainer = "tiff": gFaxRes = "sfine"
        Case 4: gOutputCodec = "g4": gOutputContainer = "tiff": gFaxRes = "fine"
        Case 5: gOutputCodec = "g4": gOutputContainer = "tiff": gFaxRes = "normal"
        Case 6: gOutputCodec = "g4": gOutputContainer = "tiff": gFaxRes = "sfine"
        Case 7: gOutputCodec = "g3": gOutputContainer = "raw": gFaxRes = "fine"
        Case 8: gOutputCodec = "g3": gOutputContainer = "raw": gFaxRes = "normal"
        Case 9: gOutputCodec = "g3": gOutputContainer = "raw": gFaxRes = "sfine"
        Case 10: gOutputCodec = "g4": gOutputContainer = "raw": gFaxRes = "fine"
        Case 11: gOutputCodec = "g4": gOutputContainer = "raw": gFaxRes = "normal"
        Case 12: gOutputCodec = "g4": gOutputContainer = "raw": gFaxRes = "sfine"
    End Select
End Sub

Public Sub SyncOutputFromExtension(ByVal path As String)
    Dim p As Long
    Dim ext As String
    EnsureOutputDefaults
    p = LastPosition(path, ".")
    If p = 0 Then Exit Sub
    ext = LCase$(Mid$(path, p + 1))
    If ext = "g3" Then
        gOutputCodec = "g3"
        gOutputContainer = "raw"
    ElseIf ext = "g4" Then
        gOutputCodec = "g4"
        gOutputContainer = "raw"
    ElseIf ext = "tif" Or ext = "tiff" Then
        gOutputContainer = "tiff"
    End If
End Sub

Public Function BuildJobContent(ByVal sourceFile As String, ByVal outputPrefix As String, _
                                ByVal mode As String, ByVal pageIndex As Long, _
                                ByVal progressFile As String) As String
    Dim s As String
    EnsureOutputDefaults
    s = "input=" & sourceFile & vbCrLf & _
        "output_prefix=" & outputPrefix & vbCrLf & _
        "mode=" & mode & vbCrLf & _
        "page=" & CStr(pageIndex) & vbCrLf & _
        "color=luma" & vbCrLf & _
        "fit=physical" & vbCrLf & _
        "fax_res=" & gFaxRes & vbCrLf & _
        "codec=" & gOutputCodec & vbCrLf & _
        "container=" & gOutputContainer & vbCrLf & _
        "white_floor=252" & vbCrLf & _
        "progress=" & progressFile & vbCrLf
    If mode = "apply" Then
        Select Case gFamily
            Case 1: s = s & "family=local_dark" & vbCrLf
            Case 2: s = s & "family=clahe" & vbCrLf
            Case Else: s = s & "family=gamma" & vbCrLf
        End Select
        s = s & "gamma=" & Num(gGamma) & vbCrLf
        s = s & "serpentine=" & IIf(gSerpentine <> 0, "1", "0") & vbCrLf
        If gFamily = 1 Then
            s = s & "sigma=" & Num(gSigma) & vbCrLf & _
                    "strength=" & Num(gStrength) & vbCrLf & _
                    "floor=" & Num(gFloor) & vbCrLf
        ElseIf gFamily = 2 Then
            s = s & "clip=" & Num(gClip) & vbCrLf
        End If
    End If
    BuildJobContent = s
End Function
