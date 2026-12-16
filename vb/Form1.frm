VERSION 5.00
Begin VB.Form frmMain 
   Caption         =   "getfax 1.1"
   ClientHeight    =   3900
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6150
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   3900
   ScaleWidth      =   6150
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton aboutbox 
      Caption         =   "정보"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4920
      TabIndex        =   17
      Top             =   120
      Width           =   975
   End
   Begin VB.CheckBox chkMergePages 
      Caption         =   "한 파일로 병합 (TIFF)"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   18
      ToolTipText     =   "TIFF(.tif/.tiff) 형식에서 2페이지 이상일 때 하나의 파일로 합칩니다."
      Top             =   2460
      Value           =   1  'Checked
      Width           =   3615
   End
   Begin VB.CommandButton cmdSetOptions 
      Caption         =   "값 설정"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   360
      TabIndex        =   16
      Top             =   3360
      Width           =   1575
   End
   Begin VB.CommandButton ExecuteButton 
      Caption         =   "변환 실행"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4080
      TabIndex        =   15
      Top             =   3360
      Width           =   1575
   End
   Begin VB.OptionButton OptionValueApply 
      Caption         =   "고정 값 사용"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   4080
      TabIndex        =   10
      Top             =   2880
      Width           =   1815
   End
   Begin VB.OptionButton OptionValueFull 
      Caption         =   "전체 탐색"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   2640
      TabIndex        =   9
      Top             =   2880
      Width           =   1215
   End
   Begin VB.OptionButton OptionvalueAdaptive 
      Caption         =   "자동 추천"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   1200
      TabIndex        =   8
      Top             =   2880
      Width           =   1215
   End
   Begin VB.CheckBox IsFull 
      Caption         =   "전체"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4680
      TabIndex        =   7
      Top             =   2040
      Width           =   975
   End
   Begin VB.ComboBox PageNumberTo 
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   3120
      TabIndex        =   6
      Text            =   "2"
      Top             =   2040
      Width           =   735
   End
   Begin VB.ComboBox PageNumberFrom 
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1920
      TabIndex        =   5
      Text            =   "1"
      Top             =   2040
      Width           =   735
   End
   Begin VB.CommandButton BrowseOutputPath 
      Caption         =   "찾아보기"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4920
      TabIndex        =   4
      Top             =   1560
      Width           =   975
   End
   Begin VB.TextBox OutputPath 
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   360
      TabIndex        =   3
      Text            =   "출력 파일 경로"
      Top             =   1560
      Width           =   4215
   End
   Begin VB.CommandButton BrowseInputPath 
      Caption         =   "찾아보기"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4920
      TabIndex        =   2
      Top             =   720
      Width           =   975
   End
   Begin VB.TextBox InputPath 
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   360
      TabIndex        =   1
      Text            =   "입력 파일 경로"
      Top             =   720
      Width           =   4215
   End
   Begin VB.Label Label1 
      Caption         =   "성능:"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   14
      Top             =   2880
      Width           =   615
   End
   Begin VB.Label btw 
      Caption         =   "~"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   135
      Left            =   2760
      TabIndex        =   13
      Top             =   2160
      Width           =   255
   End
   Begin VB.Label PageNumLabel 
      Caption         =   "페이지 번호:"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   360
      TabIndex        =   12
      Top             =   2040
      Width           =   1335
   End
   Begin VB.Label output 
      AutoSize        =   -1  'True
      Caption         =   "저장 위치"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   360
      TabIndex        =   11
      Top             =   1200
      Width           =   840
   End
   Begin VB.Label input 
      AutoSize        =   -1  'True
      Caption         =   "원본 파일"
      BeginProperty Font 
         Name            =   "굴림"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   840
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' 페이지 수 조회 및 명령행 처리는 GuiSupport.bas가 맡습니다.
Private mPageCount As Long
Private mInputValid As Boolean
Private mOutputValid As Boolean
Private mUpdatingPages As Boolean
Private mLastInputPath As String
Private mSaveFilterIndex As Long
Private Sub aboutbox_Click()
' frmAbout을 모달 창으로 표시
    frmAbout.Show vbModal, Me
End Sub

' 폼 시작 시 경로, 페이지 선택, 실행 버튼의 초기 상태를 맞춥니다.
Private Sub Form_Load()
    Dim initPath As String
    Me.Caption = AppTitleString()
    If Len(GetBackendExePath()) = 0 Then
        MsgBox "변환 백엔드 파일(faxeng32.exe / faxeng64.exe)을 찾을 수 없습니다.", _
               vbCritical, Me.Caption
        Unload Me
        Exit Sub
    End If
    InputPath.Text = ""
    OutputPath.Text = ""
    OptionvalueAdaptive(0).value = True

    PageNumberFrom.Clear
    PageNumberTo.Clear
    PageNumberFrom.AddItem "1"
    PageNumberTo.AddItem "1"
    PageNumberFrom.ListIndex = 0
    PageNumberTo.ListIndex = 0
    IsFull.value = 0
    chkMergePages.value = 1
    gCustomChosen = False
    mLastInputPath = ""
    mSaveFilterIndex = 1
    EnsureOutputDefaults

    initPath = gInitialInputPath
    gInitialInputPath = ""
    If Len(initPath) > 0 Then
        InputPath.Text = initPath
        If mInputValid And Len(OutputPath.Text) = 0 Then OutputPath.Text = DefaultOutputPath(initPath)
    Else
        UpdateInputState
        UpdateOutputState
    End If
End Sub

' 입력 대화상자는 취소 시 기존 경로를 유지하고, 선택된 경로를 텍스트 상자에 반영합니다.
Private Sub BrowseInputPath_Click()
    Dim selectedPath As String
    selectedPath = SelectOpenFile(Me.hWnd, _
        "이미지 파일|*.tif;*.tiff;*.png;*.jpg;*.jpeg;*.bmp;*.pgm|모든 파일|*.*", _
        InputPath.Text)
    If Len(selectedPath) > 0 Then InputPath.Text = selectedPath
End Sub

Private Sub BrowseOutputPath_Click()
    Dim selectedPath As String
    Dim filterStr As String
    Dim idx As Long
    filterStr = "G3 TIFF - Fine (204x196)|*.tif;*.tiff|" & _
                "G3 TIFF - 일반 (204x98)|*.tif;*.tiff|" & _
                "G3 TIFF - SuperFine (204x392)|*.tif;*.tiff|" & _
                "G4 TIFF - Fine (204x196)|*.tif;*.tiff|" & _
                "G4 TIFF - 일반 (204x98)|*.tif;*.tiff|" & _
                "G4 TIFF - SuperFine (204x392)|*.tif;*.tiff|" & _
                "G3 원본 데이터 - Fine (*.g3)|*.g3|" & _
                "G3 원본 데이터 - 일반 (*.g3)|*.g3|" & _
                "G3 원본 데이터 - SuperFine (*.g3)|*.g3|" & _
                "G4 원본 데이터 - Fine (*.g4)|*.g4|" & _
                "G4 원본 데이터 - 일반 (*.g4)|*.g4|" & _
                "G4 원본 데이터 - SuperFine (*.g4)|*.g4|" & _
                "모든 파일|*.*"
    idx = IIf(mSaveFilterIndex > 0, mSaveFilterIndex, 1)
    selectedPath = SelectSaveFileEx(Me.hWnd, filterStr, OutputPath.Text, idx)
    If Len(selectedPath) > 0 Then
        mSaveFilterIndex = idx
        ApplySaveFilterSelection idx
        OutputPath.Text = selectedPath
        SyncOutputFromExtension selectedPath
        UpdateMergeOptionState
    End If
End Sub

Private Sub InputPath_Change()
    UpdateInputState
End Sub

Private Sub OutputPath_Change()
    SyncOutputFromExtension OutputPath.Text
    UpdateOutputState
End Sub

' 전체 페이지 선택은 1부터 마지막 페이지까지로 고정하고 수동 범위 입력을 막습니다.
Private Sub IsFull_Click()
    mUpdatingPages = True
    If IsFull.value = 1 Then
        PageNumberFrom.ListIndex = 0
        PageNumberTo.ListIndex = PageNumberTo.ListCount - 1
    End If
    PageNumberFrom.Enabled = (IsFull.value = 0 And mPageCount > 1)
    PageNumberTo.Enabled = (IsFull.value = 0 And mPageCount > 1)
    mUpdatingPages = False
    UpdateMergeOptionState
End Sub

Private Sub PageNumberFrom_Change()
    If mUpdatingPages Then Exit Sub
    ValidatePageSelection
    UpdateMergeOptionState
End Sub

Private Sub PageNumberFrom_Click()
    If mUpdatingPages Then Exit Sub
    ValidatePageSelection
    UpdateMergeOptionState
End Sub

Private Sub PageNumberTo_Change()
    If mUpdatingPages Then Exit Sub
    ValidatePageSelection
    UpdateMergeOptionState
End Sub

Private Sub PageNumberTo_Click()
    If mUpdatingPages Then Exit Sub
    ValidatePageSelection
    UpdateMergeOptionState
End Sub

Private Sub OptionValueApply_Click(Index As Integer)
    If Not OptionValueApply(Index).value Then Exit Sub
    gOptionsAccepted = False
    appyCustomOptions.Show vbModal, Me
    If gOptionsAccepted Then
        gCustomChosen = True
    Else
        OptionvalueAdaptive(0).value = True
    End If
    UpdateOptionButton
End Sub
Private Sub OptionvalueAdaptive_Click(Index As Integer)
    UpdateOptionButton
End Sub
Private Sub OptionValueFull_Click(Index As Integer)
    UpdateOptionButton
End Sub
' 고정 값 사용 중에 값을 다시 고칠 수 있게 합니다. 취소하면 이전 값을 그대로 씁니다.
Private Sub cmdSetOptions_Click()
    gOptionsAccepted = False
    appyCustomOptions.Show vbModal, Me
    If gOptionsAccepted Then gCustomChosen = True
End Sub
Private Sub UpdateOptionButton()
    cmdSetOptions.Enabled = OptionValueApply(2).value
End Sub
' 변환은 모달 진행 창(frmProgress)이 수행합니다. 여기서는 입력 검사만 하고 결과를 안내합니다.
Private Sub ExecuteButton_Click()
    Dim mode As String
    Dim firstPage As Long
    Dim lastPage As Long
    Dim mergeOutput As Boolean
    UpdateInputState
    UpdateOutputState
    If Not mInputValid Then
        MsgBox "읽을 수 있는 지원 이미지 파일을 지정하세요.", vbExclamation, Me.Caption
        Exit Sub
    End If
    If Not mOutputValid Then
        MsgBox "저장할 출력 파일 경로를 확인하세요.", vbExclamation, Me.Caption
        Exit Sub
    End If
    If OptionValueFull(1).value Then
        mode = "full"
    ElseIf OptionValueApply(2).value Then
        mode = "apply"
    Else
        mode = "adaptive"
    End If
    ' 고정 값 사용인데 아직 값을 정하지 않았다면 옵션 창부터 엽니다.
    If mode = "apply" And Not gCustomChosen Then
        gOptionsAccepted = False
        appyCustomOptions.Show vbModal, Me
        If Not gOptionsAccepted Then Exit Sub
        gCustomChosen = True
    End If
    ' 나중에 "1,3,5-8" 같은 페이지 지정 UI로 바꿀 때 이 구간만 SetJobPages로 교체하면 됩니다.
    If Not ReadSelectedPageRange(firstPage, lastPage) Then
        MsgBox "페이지 범위를 확인하세요.", vbExclamation, Me.Caption
        Exit Sub
    End If
    If SetJobPageRange(firstPage, lastPage) <= 0 Then
        MsgBox "페이지 범위를 확인하세요.", vbExclamation, Me.Caption
        Exit Sub
    End If
    mergeOutput = (chkMergePages.value = 1 And CanMergeOutputFormat() And gJobPageCount > 1)
    If JobDestinationsExist(OutputPath.Text, mergeOutput) Then
        If MsgBox("같은 이름의 출력 파일이 있습니다. 덮어쓸까요?", _
                  vbQuestion Or vbYesNo Or vbDefaultButton2, Me.Caption) <> vbYes Then Exit Sub
    End If
    ExecuteButton.Enabled = False
    frmProgress.SetupJob InputPath.Text, OutputPath.Text, mode, mergeOutput
    frmProgress.Show vbModal, Me
    UpdateExecuteState
    ' 모달 창이 닫힌 뒤에는 frmProgress를 다시 참조하지 않고 공용 결과 변수만 읽습니다.
    ShowJobResultDialog Me.Caption, OutputPath.Text, mergeOutput
End Sub
Private Sub UpdateInputState()
    Dim ext As String
    mInputValid = False
    mPageCount = 1
    If IsSupportedInputFile(InputPath.Text, ext) Then
        mInputValid = True
        If ext = "tif" Or ext = "tiff" Then mPageCount = GetTiffPageCount(InputPath.Text)
    End If
    ConfigurePageLists
    UpdateExecuteState
End Sub

Private Function ReadSelectedPageRange(ByRef firstPage As Long, ByRef lastPage As Long) As Boolean
    If IsFull.value = 1 Then
        firstPage = 1
        lastPage = mPageCount
    ElseIf mPageCount > 1 Then
        If Not IsNumeric(PageNumberFrom.Text) Or Not IsNumeric(PageNumberTo.Text) Then Exit Function
        firstPage = CLng(Val(PageNumberFrom.Text))
        lastPage = CLng(Val(PageNumberTo.Text))
    Else
        firstPage = 1
        lastPage = 1
    End If
    If firstPage < 1 Or lastPage < firstPage Or lastPage > mPageCount Then Exit Function
    ReadSelectedPageRange = True
End Function

Private Sub UpdateMergeOptionState()
    Dim firstPage As Long
    Dim lastPage As Long
    Dim selectedCount As Long
    Dim canMerge As Boolean
    selectedCount = 0
    If ReadSelectedPageRange(firstPage, lastPage) Then
        selectedCount = lastPage - firstPage + 1
    End If
    canMerge = (selectedCount > 1 And CanMergeOutputFormat())
    chkMergePages.Enabled = canMerge
    If Not CanMergeOutputFormat() Then
        chkMergePages.ToolTipText = "원본 G3/G4(.g3/.g4) 형식은 단일 페이지 전용이라 병합할 수 없습니다."
    Else
        chkMergePages.ToolTipText = "TIFF(.tif/.tiff) 형식에서 2페이지 이상일 때 하나의 파일로 합칩니다."
    End If
End Sub

' 입력 TIFF가 바뀔 때 페이지 목록을 다시 만들고 기존 범위가 유효하면 보존합니다.
Private Sub ConfigurePageLists()
    Dim oldFrom As Long
    Dim oldTo As Long
    Dim i As Long
    Dim fromPage As Long
    Dim toPage As Long
    mUpdatingPages = True
    oldFrom = Val(PageNumberFrom.Text)
    oldTo = Val(PageNumberTo.Text)
    If mPageCount < 1 Then mPageCount = 1
    PageNumberFrom.Clear
    PageNumberTo.Clear
    For i = 1 To mPageCount
        PageNumberFrom.AddItem CStr(i)
        PageNumberTo.AddItem CStr(i)
    Next i
    If mLastInputPath <> InputPath.Text Then
        mLastInputPath = InputPath.Text
        fromPage = 1
        toPage = mPageCount
    Else
        fromPage = oldFrom
        If fromPage < 1 Or fromPage > mPageCount Then fromPage = 1
        toPage = oldTo
        If toPage < 1 Or toPage > mPageCount Then toPage = mPageCount
    End If
    PageNumberFrom.ListIndex = fromPage - 1
    PageNumberTo.ListIndex = toPage - 1
    PageNumberFrom.Enabled = (IsFull.value = 0 And mPageCount > 1)
    PageNumberTo.Enabled = (IsFull.value = 0 And mPageCount > 1)
    IsFull.Enabled = (mPageCount > 1)
    If mPageCount = 1 Then IsFull.value = 0
    mUpdatingPages = False
    UpdateMergeOptionState
End Sub

Private Sub ValidatePageSelection()
    Dim a As Long
    Dim b As Long
    If mPageCount < 1 Then Exit Sub
    If Not IsNumeric(PageNumberFrom.Text) Or Not IsNumeric(PageNumberTo.Text) Then Exit Sub
    a = CLng(Val(PageNumberFrom.Text))
    b = CLng(Val(PageNumberTo.Text))
    If a < 1 Or a > mPageCount Or b < 1 Or b > mPageCount Then Exit Sub
    If a > b Then
        mUpdatingPages = True
        If PageNumberFrom.Name = "PageNumberFrom" Then
            PageNumberTo.ListIndex = a - 1
        End If
        mUpdatingPages = False
    End If
End Sub

Private Sub UpdateOutputState()
    Dim folder As String
    Dim p As Long
    Dim ext As String
    Dim slash As Long
    mOutputValid = False
    If Len(Trim$(OutputPath.Text)) = 0 Then GoTo Finish
    p = LastPosition(OutputPath.Text, ".")
    slash = LastPosition(OutputPath.Text, "\")
    If p <= slash Then GoTo Finish
    ext = LCase$(Mid$(OutputPath.Text, p + 1))
    If ext <> "tif" And ext <> "tiff" And ext <> "g3" And ext <> "g4" Then GoTo Finish
    If slash = 0 Then
        folder = App.path
    ElseIf slash = 3 And Mid$(OutputPath.Text, 2, 1) = ":" Then
        folder = Left$(OutputPath.Text, 3)
    Else
        folder = Left$(OutputPath.Text, slash - 1)
    End If
    If Len(Dir$(folder, vbDirectory)) > 0 Then mOutputValid = True
Finish:
    UpdateMergeOptionState
    UpdateExecuteState
End Sub

Private Sub UpdateExecuteState()
    ExecuteButton.Enabled = (mInputValid And mOutputValid)
End Sub
