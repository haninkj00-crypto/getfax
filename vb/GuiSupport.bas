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
Public gJobParamsSummary As String
' 변환 대상 페이지 목록(1-based). 나중에 "1,3,5-8" 파서를 붙일 때 이 배열만 채우면 됩니다.
Public gJobPages() As Long
Public gJobPageCount As Long
' 명령행으로 전달된 초기 입력 파일 경로
Public gInitialInputPath As String
' 출력 포맷 및 해상도 설정
Public gOutputCodec As String
Public gOutputContainer As String
Public gFaxRes As String

' 페이지 수 조회용 Win32 / GDI+ 선언 (Sub Main과 frmMain이 공용으로 사용)
Private Type GDIPlusStartupInput
    GdiplusVersion As Long
    DebugEventCallback As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type
Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type
Private Type SECURITY_ATTRIBUTES
    nLength As Long
    lpSecurityDescriptor As Long
    bInheritHandle As Long
End Type
Private Type PAGE_STARTUPINFO
    cb As Long
    lpReserved As String
    lpDesktop As String
    lpTitle As String
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type
Private Type PAGE_PROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessId As Long
    dwThreadId As Long
End Type
Private Declare Function GdiplusStartup Lib "gdiplus.dll" (ByRef token As Long, ByRef startupData As GDIPlusStartupInput, ByVal output As Long) As Long
Private Declare Function GdiplusShutdown Lib "gdiplus.dll" (ByVal token As Long) As Long
Private Declare Function GdipLoadImageFromFile Lib "gdiplus.dll" (ByVal fileName As Long, ByRef image As Long) As Long
Private Declare Function GdipImageGetFrameDimensionsCount Lib "gdiplus.dll" (ByVal image As Long, ByRef count As Long) As Long
Private Declare Function GdipImageGetFrameDimensionsList Lib "gdiplus.dll" (ByVal image As Long, ByRef dimensionIDs As GUID, ByVal count As Long) As Long
Private Declare Function GdipImageGetFrameCount Lib "gdiplus.dll" (ByVal image As Long, ByRef dimensionID As GUID, ByRef count As Long) As Long
Private Declare Function GdipDisposeImage Lib "gdiplus.dll" (ByVal image As Long) As Long
Private Declare Function CreateFileA Lib "kernel32" (ByVal lpFileName As String, ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByRef lpSecurityAttributes As SECURITY_ATTRIBUTES, ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, ByVal hTemplateFile As Long) As Long
Private Declare Function CreateProcessPage Lib "kernel32" Alias "CreateProcessA" (ByVal appName As String, ByVal commandLine As String, ByVal processAttributes As Long, ByVal threadAttributes As Long, ByVal inheritHandles As Long, ByVal creationFlags As Long, ByVal environment As Long, ByVal currentDirectory As String, ByRef si As PAGE_STARTUPINFO, ByRef pi As PAGE_PROCESS_INFORMATION) As Long
Private Declare Function WaitForSingleObjectPage Lib "kernel32" Alias "WaitForSingleObject" (ByVal handle As Long, ByVal milliseconds As Long) As Long
Private Declare Function GetExitCodeProcessPage Lib "kernel32" Alias "GetExitCodeProcess" (ByVal handle As Long, ByRef exitCode As Long) As Long
Private Declare Function CloseHandlePage Lib "kernel32" Alias "CloseHandle" (ByVal handle As Long) As Long
Private Declare Function GetTempPathPage Lib "kernel32" Alias "GetTempPathA" (ByVal bufferLength As Long, ByVal buffer As String) As Long
Private Declare Function GetTickCountPage Lib "kernel32" Alias "GetTickCount" () As Long
Private Const GENERIC_WRITE_ACCESS As Long = &H40000000
Private Const FILE_SHARE_READ_WRITE As Long = 3
Private Const CREATE_ALWAYS_DISP As Long = 2
Private Const FILE_ATTRIBUTE_NORMAL_FLAG As Long = &H80
Private Const INVALID_HANDLE_VAL As Long = -1
Private Const STARTF_USESHOWWINDOW_FLAG As Long = 1
Private Const STARTF_USESTDHANDLES_FLAG As Long = &H100
Private Const CREATE_NO_WINDOW_FLAG As Long = &H8000000
Private Const TIFF_PAGE_DIMENSION As Long = &H7462DC86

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
Public Function CanMergeOutputFormat() As Boolean
    EnsureOutputDefaults
    CanMergeOutputFormat = (LCase$(gOutputContainer) = "tiff")
End Function

Public Function SetJobPageRange(ByVal firstPage As Long, ByVal lastPage As Long) As Long
    Dim total As Long
    Dim i As Long
    gJobPageCount = 0
    If firstPage < 1 Or lastPage < firstPage Then Exit Function
    total = lastPage - firstPage + 1
    ReDim gJobPages(1 To total)
    For i = 1 To total
        gJobPages(i) = firstPage + i - 1
    Next i
    gJobPageCount = total
    SetJobPageRange = total
End Function

Public Function SetJobPages(ByRef pages() As Long, ByVal pageCount As Long) As Long
    Dim i As Long
    gJobPageCount = 0
    If pageCount < 1 Then Exit Function
    ReDim gJobPages(1 To pageCount)
    For i = 1 To pageCount
        gJobPages(i) = pages(i)
    Next i
    gJobPageCount = pageCount
    SetJobPages = pageCount
End Function

Public Function PageOutputNameEx(ByVal selected As String, ByVal pageNumber As Long, _
                                 ByVal totalSelected As Long, ByVal mergeOutput As Boolean) As String
    Dim p As Long
    Dim slash As Long
    Dim stem As String
    Dim ext As String
    If totalSelected <= 1 Or mergeOutput Then
        PageOutputNameEx = selected
    Else
        p = LastPosition(selected, ".")
        slash = LastPosition(selected, "\")
        If p > slash And p > 1 Then
            stem = Left$(selected, p - 1)
            ext = Mid$(selected, p)
            PageOutputNameEx = stem & "_p" & Format$(pageNumber, "0000") & ext
        Else
            PageOutputNameEx = selected & "_p" & Format$(pageNumber, "0000")
        End If
    End If
End Function

Public Function PageOutputName(ByVal selected As String, ByVal pageNumber As Long, _
                               ByVal firstPage As Long, ByVal lastPage As Long) As String
    PageOutputName = PageOutputNameEx(selected, pageNumber, lastPage - firstPage + 1, False)
End Function

Public Function JobDestinationsExist(ByVal outputFile As String, ByVal mergeOutput As Boolean) As Boolean
    Dim i As Long
    If gJobPageCount <= 0 Then Exit Function
    If InStr(outputFile, "*") > 0 Or InStr(outputFile, "?") > 0 Then Exit Function
    If gJobPageCount = 1 Or mergeOutput Then
        JobDestinationsExist = (Len(Dir$(outputFile)) > 0)
        Exit Function
    End If
    For i = 1 To gJobPageCount
        If Len(Dir$(PageOutputNameEx(outputFile, gJobPages(i), gJobPageCount, False))) > 0 Then
            JobDestinationsExist = True
            Exit Function
        End If
    Next i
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
    Dim slash As Long
    Dim ext As String
    EnsureOutputDefaults
    p = LastPosition(path, ".")
    slash = LastPosition(path, "\")
    If p <= slash Then Exit Sub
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
Public Function AppTitleString() As String
    AppTitleString = App.Title & " " & App.Major & "." & App.Minor & "." & App.Revision
End Function

Public Function DefaultOutputPath(ByVal inputFile As String) As String
    Dim p As Long
    Dim slash As Long
    p = LastPosition(inputFile, ".")
    slash = LastPosition(inputFile, "\")
    If p > slash And p > 1 Then
        DefaultOutputPath = Left$(inputFile, p - 1) & "_fax.tif"
    Else
        DefaultOutputPath = inputFile & "_fax.tif"
    End If
End Function

Public Function ResolveFullPath(ByVal pathText As String) As String
    Dim baseDir As String
    Dim p As String
    p = Trim$(pathText)
    If Len(p) = 0 Then Exit Function
    If Left$(p, 2) = "\\" Then
        ResolveFullPath = p
        Exit Function
    End If
    If Len(p) >= 2 Then
        If Mid$(p, 2, 1) = ":" Then
            If Len(p) >= 3 Then
                If Mid$(p, 3, 1) = "\" Or Mid$(p, 3, 1) = "/" Then
                    ResolveFullPath = p
                    Exit Function
                End If
            End If
            On Error Resume Next
            baseDir = CurDir$(Left$(p, 1))
            If Err.Number <> 0 Or Len(baseDir) = 0 Then baseDir = Left$(p, 1) & ":\"
            On Error GoTo 0
            If Right$(baseDir, 1) <> "\" Then baseDir = baseDir & "\"
            ResolveFullPath = baseDir & Mid$(p, 3)
            Exit Function
        End If
    End If
    If Left$(p, 1) = "\" Then
        ResolveFullPath = Left$(CurDir$, 2) & p
        Exit Function
    End If
    baseDir = CurDir$
    If Right$(baseDir, 1) <> "\" Then baseDir = baseDir & "\"
    ResolveFullPath = baseDir & p
End Function

Private Function NextCommandToken(ByVal rawCmd As String, ByRef pos As Long) As String
    Dim n As Long
    Dim ch As String
    Dim inQuotes As Boolean
    Dim tok As String
    n = Len(rawCmd)
    Do While pos <= n
        ch = Mid$(rawCmd, pos, 1)
        If ch <> " " And ch <> vbTab Then Exit Do
        pos = pos + 1
    Loop
    Do While pos <= n
        ch = Mid$(rawCmd, pos, 1)
        If ch = Chr$(34) Then
            If inQuotes Then
                If pos < n Then
                    If Mid$(rawCmd, pos + 1, 1) = Chr$(34) Then
                        tok = tok & Chr$(34)
                        pos = pos + 2
                        GoTo NextChar
                    End If
                End If
                inQuotes = False
            Else
                inQuotes = True
            End If
        ElseIf Not inQuotes And (ch = " " Or ch = vbTab) Then
            Exit Do
        Else
            tok = tok & ch
        End If
        pos = pos + 1
NextChar:
    Loop
    NextCommandToken = tok
End Function

Public Sub ParseCommandLine(ByVal rawCmd As String, ByRef autoMode As Boolean, ByRef filePath As String)
    Dim pos As Long
    Dim tok As String
    Dim lowerTok As String
    autoMode = False
    filePath = ""
    pos = 1
    Do While pos <= Len(rawCmd)
        tok = NextCommandToken(rawCmd, pos)
        If Len(tok) > 0 Then
            lowerTok = LCase$(tok)
            If lowerTok = "--auto" Or lowerTok = "/auto" Then
                autoMode = True
            ElseIf Len(filePath) = 0 Then
                filePath = tok
            End If
        End If
    Loop
End Sub

Public Function IsSupportedInputFile(ByVal fileName As String, ByRef extOut As String) As Boolean
    Dim f As Integer
    Dim p As Long
    Dim slash As Long
    Dim ext As String
    On Error GoTo BadFile
    extOut = ""
    IsSupportedInputFile = False
    If Len(Trim$(fileName)) = 0 Then Exit Function
    If InStr(fileName, "*") > 0 Or InStr(fileName, "?") > 0 Then Exit Function
    If Len(Dir$(fileName)) = 0 Then Exit Function
    p = LastPosition(fileName, ".")
    slash = LastPosition(fileName, "\")
    If p <= slash Then Exit Function
    ext = LCase$(Mid$(fileName, p + 1))
    Select Case ext
        Case "tif", "tiff", "png", "jpg", "jpeg", "bmp", "pgm"
            f = FreeFile
            Open fileName For Binary Access Read As #f
            Close #f
            extOut = ext
            IsSupportedInputFile = True
    End Select
    Exit Function
BadFile:
    On Error Resume Next
    If f > 0 Then Close #f
    IsSupportedInputFile = False
End Function

Private Function QueryBackendPageCount(ByVal fileName As String) As Long
    Dim exe As String
    Dim tmpDir As String
    Dim tmpFile As String
    Dim n As Long
    Dim sa As SECURITY_ATTRIBUTES
    Dim hFile As Long
    Dim si As PAGE_STARTUPINFO
    Dim pi As PAGE_PROCESS_INFORMATION
    Dim cmd As String
    Dim exitCode As Long
    Dim f As Integer
    Dim lineText As String
    Dim parsed As Long
    QueryBackendPageCount = 0
    exe = GetBackendExePath()
    If Len(exe) = 0 Then Exit Function
    tmpDir = String$(260, vbNullChar)
    n = GetTempPathPage(Len(tmpDir), tmpDir)
    If n > 0 Then tmpDir = Left$(tmpDir, n) Else tmpDir = App.path & "\"
    tmpFile = tmpDir & "faxpg_" & Hex$(GetTickCountPage()) & ".txt"
    sa.nLength = Len(sa)
    sa.bInheritHandle = 1
    hFile = CreateFileA(tmpFile, GENERIC_WRITE_ACCESS, FILE_SHARE_READ_WRITE, sa, CREATE_ALWAYS_DISP, FILE_ATTRIBUTE_NORMAL_FLAG, 0)
    If hFile = INVALID_HANDLE_VAL Or hFile = 0 Then Exit Function
    si.cb = Len(si)
    si.dwFlags = STARTF_USESHOWWINDOW_FLAG Or STARTF_USESTDHANDLES_FLAG
    si.wShowWindow = 0
    si.hStdOutput = hFile
    si.hStdError = hFile
    cmd = Chr$(34) & exe & Chr$(34) & " --page-count " & Chr$(34) & fileName & Chr$(34)
    If CreateProcessPage(exe, cmd, 0, 0, 1, CREATE_NO_WINDOW_FLAG, 0, App.path, si, pi) <> 0 Then
        CloseHandlePage pi.hThread
        WaitForSingleObjectPage pi.hProcess, 10000
        If GetExitCodeProcessPage(pi.hProcess, exitCode) <> 0 And exitCode = 0 Then
            CloseHandlePage pi.hProcess
            CloseHandlePage hFile
            On Error Resume Next
            f = FreeFile
            Open tmpFile For Input As #f
            If Err.Number = 0 And Not EOF(f) Then
                Line Input #f, lineText
                parsed = CLng(Val(Trim$(lineText)))
                If parsed > 0 Then QueryBackendPageCount = parsed
            End If
            Close #f
            Kill tmpFile
            On Error GoTo 0
            Exit Function
        End If
        CloseHandlePage pi.hProcess
    End If
    CloseHandlePage hFile
    On Error Resume Next
    Kill tmpFile
    On Error GoTo 0
End Function

Public Function GetTiffPageCount(ByVal fileName As String) As Long
    Dim startup As GDIPlusStartupInput
    Dim token As Long
    Dim image As Long
    Dim nDims As Long
    Dim nPages As Long
    Dim dimension As GUID
    Dim backendPages As Long
    backendPages = QueryBackendPageCount(fileName)
    If backendPages > 0 Then
        GetTiffPageCount = backendPages
        Exit Function
    End If
    On Error GoTo Done
    GetTiffPageCount = 1
    startup.GdiplusVersion = 1
    If GdiplusStartup(token, startup, 0) <> 0 Then GoTo Done
    If GdipLoadImageFromFile(StrPtr(fileName), image) <> 0 Then GoTo Shutdown
    If GdipImageGetFrameDimensionsCount(image, nDims) = 0 And nDims > 0 Then
        If GdipImageGetFrameDimensionsList(image, dimension, 1) = 0 Then
            If dimension.Data1 = TIFF_PAGE_DIMENSION Then
                If GdipImageGetFrameCount(image, dimension, nPages) = 0 Then
                    If nPages > 0 Then GetTiffPageCount = nPages
                End If
            End If
        End If
    End If
    GdipDisposeImage image
Shutdown:
    GdiplusShutdown token
Done:
End Function

Private Function TrimJsonToken(ByVal rawText As String) As String
    Dim s As String
    Dim ch As String
    s = rawText
    Do While Len(s) > 0
        ch = Left$(s, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Or ch = "{" Or ch = Chr$(34) Then
            s = Mid$(s, 2)
        Else
            Exit Do
        End If
    Loop
    Do While Len(s) > 0
        ch = Right$(s, 1)
        If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Or ch = "," Or ch = "}" Or ch = Chr$(34) Then
            s = Left$(s, Len(s) - 1)
        Else
            Exit Do
        End If
    Loop
    TrimJsonToken = s
End Function

Private Function FamilyDisplayName(ByVal familyKey As String) As String
    Select Case LCase$(familyKey)
        Case "local_dark": FamilyDisplayName = "Local Dark"
        Case "clahe": FamilyDisplayName = "CLAHE"
        Case Else: FamilyDisplayName = "감마 보정"
    End Select
End Function

' 백엔드가 이진 모드(LF)로 기록하는 *_best_params.json을 바이너리로 읽어 파싱합니다.
Private Function ReadBestParamsFile(ByVal jsonPath As String, ByRef familyKey As String, _
                                    ByRef gammaText As String, ByRef serpText As String, _
                                    ByRef sigmaText As String, ByRef strengthText As String, _
                                    ByRef floorText As String, ByRef clipText As String) As Boolean
    Dim f As Integer
    Dim rawData As String
    Dim fileLenBytes As Long
    Dim lineStart As Long
    Dim lfPos As Long
    Dim ln As String
    Dim colonPos As Long
    Dim k As String
    Dim v As String
    On Error GoTo ReadFail
    familyKey = "": gammaText = "": serpText = ""
    sigmaText = "": strengthText = "": floorText = "": clipText = ""
    If Len(Dir$(jsonPath)) = 0 Then Exit Function
    f = FreeFile
    Open jsonPath For Binary Access Read As #f
    fileLenBytes = LOF(f)
    If fileLenBytes <= 0 Or fileLenBytes > 65536 Then
        Close #f
        Exit Function
    End If
    rawData = Space$(fileLenBytes)
    Get #f, 1, rawData
    Close #f
    lineStart = 1
    Do While lineStart <= Len(rawData)
        lfPos = InStr(lineStart, rawData, vbLf)
        If lfPos = 0 Then
            ln = Mid$(rawData, lineStart)
            lineStart = Len(rawData) + 1
        Else
            ln = Mid$(rawData, lineStart, lfPos - lineStart)
            lineStart = lfPos + 1
        End If
        colonPos = InStr(ln, ":")
        If colonPos > 1 Then
            k = LCase$(TrimJsonToken(Left$(ln, colonPos - 1)))
            v = TrimJsonToken(Mid$(ln, colonPos + 1))
            Select Case k
                Case "family": familyKey = LCase$(v)
                Case "gamma": gammaText = v
                Case "serpentine": serpText = LCase$(v)
                Case "sigma_px": sigmaText = v
                Case "strength": strengthText = v
                Case "floor": floorText = v
                Case "clip": clipText = v
            End Select
        End If
    Loop
    ReadBestParamsFile = (Len(familyKey) > 0)
    Exit Function
ReadFail:
    On Error Resume Next
    If f > 0 Then Close #f
    ReadBestParamsFile = False
End Function

Public Function FormatSinglePageParams(ByVal jsonPath As String) As String
    Dim fam As String, gam As String, serp As String
    Dim sig As String, strg As String, flr As String, clp As String
    Dim s As String
    If Not ReadBestParamsFile(jsonPath, fam, gam, serp, sig, strg, flr, clp) Then Exit Function
    s = "적용된 값 (고정 값 사용에서 다시 입력 가능):" & vbCrLf & _
        "알고리즘: " & FamilyDisplayName(fam) & vbCrLf & _
        "감마: " & gam & vbCrLf & _
        "지그재그 스캔: " & IIf(serp = "true" Or serp = "1", "예", "아니오")
    If fam = "local_dark" Then
        s = s & vbCrLf & "흐림 반경: " & sig & " / 강도: " & strg & " / 최소 차이: " & flr
    ElseIf fam = "clahe" Then
        s = s & vbCrLf & "대비 제한: " & clp
    End If
    FormatSinglePageParams = s
End Function

Public Function FormatCompactPageParams(ByVal jsonPath As String) As String
    Dim fam As String, gam As String, serp As String
    Dim sig As String, strg As String, flr As String, clp As String
    Dim s As String
    If Not ReadBestParamsFile(jsonPath, fam, gam, serp, sig, strg, flr, clp) Then Exit Function
    s = FamilyDisplayName(fam) & ", 감마 " & gam & ", 지그재그 " & IIf(serp = "true" Or serp = "1", "예", "아니오")
    If fam = "local_dark" Then
        s = s & ", 반경 " & sig & ", 강도 " & strg & ", 최소차이 " & flr
    ElseIf fam = "clahe" Then
        s = s & ", 대비제한 " & clp
    End If
    FormatCompactPageParams = s
End Function

Public Sub ShowJobResultDialog(ByVal title As String, ByVal outputFile As String, _
                               ByVal mergeOutput As Boolean)
    Dim msg As String
    If gJobCancelled Then
        MsgBox gJobMessage, vbInformation, title
        Exit Sub
    End If
    If Not gJobSuccess Then
        MsgBox gJobMessage & vbCrLf & "백엔드 파일이 없거나 입력 형식/페이지가 지원되지 않을 수 있습니다.", _
               vbExclamation, title
        Exit Sub
    End If
    If gJobPageCount <= 1 Or mergeOutput Then
        msg = "변환이 완료되었습니다." & vbCrLf & outputFile
        If gJobPageCount > 1 And mergeOutput Then
            msg = msg & vbCrLf & "(총 " & CStr(gJobPageCount) & "페이지를 한 파일로 병합했습니다.)"
        End If
    Else
        msg = "변환이 완료되었습니다. " & CStr(gJobPageCount) & "페이지를 개별 파일로 저장했습니다." & vbCrLf & _
              "첫 파일: " & PageOutputNameEx(outputFile, gJobPages(1), gJobPageCount, False)
    End If
    If Len(gJobParamsSummary) > 0 Then
        msg = msg & vbCrLf & vbCrLf & gJobParamsSummary
    End If
    MsgBox msg, vbInformation, title
End Sub

Private Sub RunAutoConvert(ByVal filePath As String)
    Dim title As String
    Dim ext As String
    Dim pageCount As Long
    Dim outPath As String
    Dim mergeOutput As Boolean
    title = AppTitleString()
    If Len(GetBackendExePath()) = 0 Then
        MsgBox "변환 백엔드 파일(faxeng32.exe / faxeng64.exe)을 찾을 수 없습니다.", vbCritical, title
        Exit Sub
    End If
    If Not IsSupportedInputFile(filePath, ext) Then
        MsgBox "읽을 수 있는 지원 이미지 파일을 지정하세요." & vbCrLf & filePath, vbExclamation, title
        Exit Sub
    End If
    gOutputCodec = "g3"
    gOutputContainer = "tiff"
    gFaxRes = "fine"
    outPath = DefaultOutputPath(filePath)
    If ext = "tif" Or ext = "tiff" Then
        pageCount = GetTiffPageCount(filePath)
    Else
        pageCount = 1
    End If
    If SetJobPageRange(1, pageCount) <= 0 Then
        MsgBox "페이지 범위를 확인하세요.", vbExclamation, title
        Exit Sub
    End If
    mergeOutput = (gJobPageCount > 1 And CanMergeOutputFormat())
    If JobDestinationsExist(outPath, mergeOutput) Then
        If MsgBox("같은 이름의 출력 파일이 있습니다. 덮어쓸까요?" & vbCrLf & outPath, _
                  vbQuestion Or vbYesNo Or vbDefaultButton2, title) <> vbYes Then Exit Sub
    End If
    frmProgress.SetupJob filePath, outPath, "adaptive", mergeOutput
    frmProgress.Show vbModal
    ShowJobResultDialog title, outPath, mergeOutput
End Sub

Public Sub Main()
    Dim rawCmd As String
    Dim autoMode As Boolean
    Dim filePath As String
    rawCmd = Trim$(Command$)
    ParseCommandLine rawCmd, autoMode, filePath
    If Len(filePath) > 0 Then filePath = ResolveFullPath(filePath)
    If autoMode Then
        RunAutoConvert filePath
    Else
        gInitialInputPath = filePath
        On Error Resume Next
        frmMain.Show
        On Error GoTo 0
    End If
End Sub
