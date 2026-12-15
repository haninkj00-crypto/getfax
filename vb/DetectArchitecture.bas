Attribute VB_Name = "DetectArchitecture"
Private Declare Function IsProcessorFeaturePresent Lib "kernel32" (ByVal ProcessorFeature As Long) As Long
Private Const PF_AVX2_INSTRUCTIONS_AVAILABLE As Long = 40

Public Function Is64BitWindows() As Boolean
    Is64BitWindows = (UCase$(Environ$("PROCESSOR_ARCHITEW6432")) = "AMD64") Or _
                     (UCase$(Environ$("PROCESSOR_ARCHITECTURE")) = "AMD64")
End Function

Public Function SupportsAVX2() As Boolean
    On Error GoTo Fallback
    ' 32비트 Windows(특히 Win95)에서는 API 호출 자체를 건너뜀
    If Not Is64BitWindows() Then Exit Function
    SupportsAVX2 = (IsProcessorFeaturePresent(PF_AVX2_INSTRUCTIONS_AVAILABLE) <> 0)
    Exit Function
Fallback:
    SupportsAVX2 = False
End Function

Public Function GetBackendExePath() As String
    Dim baseDir As String
    Dim candidate As String

    baseDir = App.path
    If Right$(baseDir, 1) <> "\" Then baseDir = baseDir & "\"

    If Is64BitWindows() Then
        If SupportsAVX2() Then
            candidate = baseDir & "faxeng64_avx2.exe"
            If Len(Dir$(candidate)) > 0 Then
                GetBackendExePath = candidate
                Exit Function
            End If
        End If

        candidate = baseDir & "faxeng64.exe"
        If Len(Dir$(candidate)) > 0 Then
            GetBackendExePath = candidate
            Exit Function
        End If
    End If

    ' 32비트 Windows이거나 64비트 백엔드가 없을 때 32비트로 폴백
    candidate = baseDir & "faxeng32.exe"
    If Len(Dir$(candidate)) > 0 Then
        GetBackendExePath = candidate
    End If
End Function
