VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmACCS439_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "กำหนดหมายเลขครุภัณฑ์สำรวจ"
   ClientHeight    =   6825
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   7110
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6825
   ScaleWidth      =   7110
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdChoose 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   60
      TabIndex        =   11
      Top             =   6375
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   5790
      TabIndex        =   10
      Top             =   6375
      Width           =   1230
   End
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Height          =   1065
      Left            =   60
      TabIndex        =   0
      Top             =   120
      Width           =   6975
      Begin VB.CommandButton cmdDefine 
         Caption         =   "กำหนดเลข"
         Height          =   375
         Left            =   5550
         TabIndex        =   14
         Top             =   150
         Width           =   1335
      End
      Begin VB.CommandButton cmdImport 
         Caption         =   "นำเข้าไฟล์"
         Height          =   375
         Left            =   5550
         TabIndex        =   13
         Top             =   600
         Width           =   1335
      End
      Begin EMS.SmartTextBox txtSurveyTypeCode 
         Height          =   315
         Left            =   1485
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   615
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtSurveyNo1 
         Height          =   315
         Left            =   2230
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   615
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtSurveyNo2 
         Height          =   315
         Left            =   3015
         TabIndex        =   3
         Top             =   615
         Width           =   930
         _ExtentX        =   1640
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtSurveyNo3 
         Height          =   315
         Left            =   4200
         TabIndex        =   4
         Top             =   615
         Width           =   570
         _ExtentX        =   1005
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin EMS.SmartTextBox txtSurveyTypeName 
         Height          =   315
         Left            =   1485
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   240
         Width           =   3285
         _ExtentX        =   5794
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   16777215
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   0
         BeginProperty TextFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSComDlg.CommonDialog importFromCsv 
         Left            =   4560
         Top             =   480
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
      Begin VB.Label lblOffEqNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "หมายเลขครุภัณฑ์"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   210
         TabIndex        =   9
         Top             =   675
         Width           =   1200
      End
      Begin VB.Label lblOffEqTypeName 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ประเภทครุภัณฑ์"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   8
         Top             =   300
         Width           =   1110
      End
      Begin VB.Label lblDash 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   2080
         TabIndex        =   7
         Top             =   675
         Width           =   75
      End
      Begin VB.Label lblDash 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   2840
         TabIndex        =   6
         Top             =   675
         Width           =   105
      End
      Begin VB.Label lblDash 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "-"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   4020
         TabIndex        =   5
         Top             =   675
         Width           =   75
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   5085
      Left            =   60
      TabIndex        =   12
      Top             =   1230
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   8969
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmACCS439_1.frx":0000
      FormatStyle(2)  =   "frmACCS439_1.frx":015C
      FormatStyle(3)  =   "frmACCS439_1.frx":020C
      FormatStyle(4)  =   "frmACCS439_1.frx":02C0
      FormatStyle(5)  =   "frmACCS439_1.frx":0398
      FormatStyle(6)  =   "frmACCS439_1.frx":0450
      FormatStyle(7)  =   "frmACCS439_1.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmACCS439_1.frx":0550
   End
End
Attribute VB_Name = "frmACCS439_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS439_1"
Private Const SCREEN_ID = "ACCS439_1"
Private Const TITLE_NAME = "กำหนดหมายเลขครุภัณฑ์สำรวจ"

Private Enum GCOL
   C_SEQ_NO
   C_SURVEY_TYPE_CODE
   C_SURVEY_NO
   C_RUNNING_NO
   C_YEAR
   C_SURVEY_ID
   C_COUNT
End Enum

Private Const C_MAX_LEN_RUNNING_NO = 5
Private Const C_MAX_LEN_YEAR = 3

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mCArrayTmp As CgrdArray

Private mSelected As Boolean
Private mSurveyTypeCode As String
Private mSurveyTypeName As String
Private mQuantity As Long
Private mSurveyNo1 As String
Private mSurveyNo2 As String
Private mSurveyNo3 As String

Private mMainMode As Enum_ScrMode
Private Enum COL_IMPORT
   C_EQ_TYPE_CODE
   C_EQ_NO_1
   C_EQ_NO_2
   C_EQ_NO_3
   C_COUNT
End Enum

'###############################################
'##                                              Property                                                    ##
'###############################################


Public Property Let Mode(value As Enum_ScrMode)
    mMainMode = value
End Property

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_CGRD_ARRAY() As CgrdArray
   Set P_CGRD_ARRAY = mCArray
End Property

Public Property Set P_CGRD_ARRAY(value As CgrdArray)
   Set mCArrayTmp = value
End Property

Public Property Let P_SURVEY_TYPE_CODE(value As String)
   mSurveyTypeCode = value
End Property

Public Property Let P_SURVEY_TYPE_NAME(value As String)
   mSurveyTypeName = value
End Property

Public Property Let P_QUANTITY(value As Long)
   mQuantity = value
End Property

Public Property Let P_SURVEY_NO_1(value As String)
   mSurveyNo1 = value
End Property

Public Property Let P_SURVEY_NO_2(value As String)
   mSurveyNo2 = value
End Property

Public Property Let P_SURVEY_NO_3(value As String)
   mSurveyNo3 = value
End Property

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then Exit Sub

   Call InitForm_Style(Me, blnSetGrid:=True)
   Call InitialMode
   Call InitialGrid
   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdDefine_Click()
On Error GoTo ErrHandle
   
   If Not ValidateHeader Then
      GoTo BEFORE_EXIT
   End If
   
   Call DefineSurveyNo
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDefine_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdImport_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      GoTo BEFORE_EXIT
   End If

   Dim i As Long
   Dim mPath As String
   Dim mImportDataCArray As CgrdArray
   Set mImportDataCArray = New CgrdArray
   Call mImportDataCArray.init(GCOL.C_COUNT)
   Call ClearSurveyNo
   Call SelectFile(mPath)
   Screen.MousePointer = vbHourglass
   If mPath = "" Then GoTo BEFORE_EXIT

   If Not ImportFile(mPath, mImportDataCArray) Then GoTo BEFORE_EXIT

   If mImportDataCArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   For i = 1 To mCArray.ItemCount
      mCArray(i, GCOL.C_SURVEY_TYPE_CODE) = mImportDataCArray(i, GCOL.C_SURVEY_TYPE_CODE)
      mCArray(i, GCOL.C_SURVEY_NO) = mImportDataCArray(i, GCOL.C_SURVEY_NO)
      mCArray(i, GCOL.C_RUNNING_NO) = mImportDataCArray(i, GCOL.C_RUNNING_NO)
      mCArray(i, GCOL.C_YEAR) = mImportDataCArray(i, GCOL.C_YEAR)
   Next i

   mCGridEx.Rebind

   Call MsgBox(GetMsg(Import_Complete), vbInformation)
   Screen.MousePointer = vbHourglass
BEFORE_EXIT:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   Screen.MousePointer = vbDefault
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdImport_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectFile(PathName As String)
On Error GoTo ErrHandle

   importFromCsv.FileName = ""
   importFromCsv.DialogTitle = "ระบุชื่อ File"
   importFromCsv.InitDir = gAppPathReport
   importFromCsv.DefaultExt = "csv"
   importFromCsv.Flags = cdlOFNOverwritePrompt
   importFromCsv.Filter = "CSV (*.csv)|*.csv"
   importFromCsv.FilterIndex = 1
   importFromCsv.ShowOpen

   PathName = importFromCsv.FileName

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFIle")
   Err.Raise gErrhandler.LastErrNo, "SelectFIle", gErrhandler.LastErrMsg
End Function

Private Function ImportFile(pPath As String, ByRef pImportDataCArray As CgrdArray) As Boolean
On Error GoTo ErrHandle
   Dim cls As clsImportFile

   Dim FileData As TextStream
   Dim arrData As Collection
   Dim pData() As String
   Dim pTmpData() As String
   Dim i As Long, j As Long
   Dim mTypeCode As String, mEqNo1 As String, mEqNo2 As String, mEqNo3 As String

   ImportFile = False

   Set cls = New clsImportFile
   Set pImportDataCArray = New CgrdArray
   pImportDataCArray.init (GCOL.C_COUNT)

   If Not cls.OpenFile(pPath, FileData, COL_IMPORT.C_COUNT) Then GoTo BEFORE_EXIT
   If Not cls.readFile(FileData) Then GoTo BEFORE_EXIT
   Set arrData = cls.data

   If Not mQuantity = arrData.count Then
      MsgBox GetMsg(Invalid_Data, "จำนวนหมายเลขครุภัณฑ์"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   ReDim pTmpData(GCOL.C_COUNT) As String
   For i = 1 To arrData.count
      ReDim pData(COL_IMPORT.C_COUNT) As String
      pData = arrData(i)

      mTypeCode = pData(COL_IMPORT.C_EQ_TYPE_CODE)
      mEqNo1 = pData(COL_IMPORT.C_EQ_NO_1)
      mEqNo2 = pData(COL_IMPORT.C_EQ_NO_2)
      mEqNo3 = pData(COL_IMPORT.C_EQ_NO_3)

      If Not ValidateImportFileEqNo(mTypeCode, mEqNo1, mEqNo2, mEqNo3, i) Then
         GoTo BEFORE_EXIT
      End If
      
      pTmpData(GCOL.C_SEQ_NO) = i
      pTmpData(GCOL.C_SURVEY_TYPE_CODE) = mTypeCode
      pTmpData(GCOL.C_SURVEY_NO) = mEqNo1
      pTmpData(GCOL.C_RUNNING_NO) = mEqNo2
      pTmpData(GCOL.C_YEAR) = mEqNo3
      
      pImportDataCArray.Add pTmpData
   Next i
 
   ImportFile = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ImportFile")
   Err.Raise gErrhandler.LastErrNo, "ImportFile", gErrhandler.LastErrMsg
End Function

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   
   If Not ValidateGrid Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   mSelected = False
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##               Common Event                ##
'###############################################

Private Sub grdData_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   
   Select Case grdData.COL - 1
      Case GCOL.C_RUNNING_NO
         If (KeyAscii < vbKey0 Or KeyAscii > vbKey9) And KeyAscii <> vbKeyBack Then
            KeyAscii = 0
            GoTo BEFORE_EXIT
         End If
         
         If Len(grdData.value(GCOL.C_RUNNING_NO + 1)) >= C_MAX_LEN_RUNNING_NO And KeyAscii <> vbKeyBack Then
            KeyAscii = 0
            GoTo BEFORE_EXIT
         End If
         
      Case GCOL.C_YEAR
'         If (KeyAscii < vbKey0 Or KeyAscii > vbKey9) And (KeyAscii < vbKeyA Or KeyAscii > vbKeyZ) And (KeyAscii < Asc("a") Or KeyAscii > Asc("z")) And KeyAscii <> vbKeyBack Then
'            KeyAscii = 0
'            GoTo BEFORE_EXIT
'         End If
         
         If Len(grdData.value(GCOL.C_YEAR + 1)) >= C_MAX_LEN_YEAR And KeyAscii <> vbKeyBack Then
            KeyAscii = 0
            GoTo BEFORE_EXIT
         End If
         
      Case Else
         GoTo BEFORE_EXIT
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   
   mCArray(grdData.row, GCOL.C_SURVEY_NO) = grdData.value(GCOL.C_SURVEY_NO + 1)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyUp")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyNo1_Change()
On Error GoTo ErrHandle

   Call ClearSurveyNo
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyNo1_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyNo1_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtSurveyNo1)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyNo1_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyNo2_Change()
On Error GoTo ErrHandle
   
   Call ClearSurveyNo
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyNo2_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyNo2_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtSurveyNo2)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyNo2_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyNo3_Change()
On Error GoTo ErrHandle
   
   Call ClearSurveyNo
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyNo3_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyNo3_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtSurveyNo3)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyNo3_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSurveyTypeName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtSurveyTypeName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSurveyTypeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub InitialGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสประเภทครุภัณฑ์", 25, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสครุภัณฑ์", 25, jgexAlignCenter)
   
   Select Case mMainMode
      Case Initial, Ready
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Running No.", 25, jgexAlignCenter)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ปี พ.ศ.", 15, jgexAlignCenter)
      Case Add, Edit
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "Running No.", 25, jgexAlignCenter)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ปี พ.ศ.", 15, jgexAlignCenter)
      Case Else
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "Running No.", 25, jgexAlignCenter)
         Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditTextBox, "ปี พ.ศ.", 15, jgexAlignCenter)
   End Select
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   grdData.AllowEdit = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim obj As control
   Dim i As Integer
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.alignMent = vbLeftJustify
         obj.inputStyle = eNormal
         obj.maxLength = 0
         obj.MaxValue = 0
         obj.TabStop = True
         obj.BackColor = &HFFFFFF
         obj.ForeColor = &H0&
         obj.DisableBackColor = &HE0E0E0
         obj.DisableForeColor = &H0&
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CommandButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is ComboBox Then
         obj.TabStop = True
      ElseIf TypeOf obj Is OptionButton Then
         obj.TabStop = True
      ElseIf TypeOf obj Is CheckBox Then
         obj.TabStop = True
      End If
   Next
   
   txtSurveyTypeName.Enabled = False
   txtSurveyTypeName.maxLength = 100
   txtSurveyTypeName.alignMent = vbLeftJustify
   
   txtSurveyTypeCode.Enabled = False
   txtSurveyTypeCode.inputStyle = eNormal
   txtSurveyTypeCode.MaxValue = 9999
   txtSurveyTypeCode.maxLength = 4
   txtSurveyTypeCode.alignMent = vbCenter
    
   txtSurveyNo1.Enabled = False
   txtSurveyNo1.alignMent = vbCenter
   txtSurveyNo2.alignMent = vbCenter
   txtSurveyNo3.alignMent = vbCenter
   
   txtSurveyNo1.inputStyle = eNormal
   txtSurveyNo2.inputStyle = eNumberOnly
  
   txtSurveyNo1.MaxValue = 9999
   txtSurveyNo2.MaxValue = 99999
   
   txtSurveyNo1.maxLength = 4
   txtSurveyNo2.maxLength = C_MAX_LEN_RUNNING_NO
   txtSurveyNo3.maxLength = C_MAX_LEN_YEAR
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   txtSurveyTypeName.tabIndex = Index
   Index = Index + 1
   txtSurveyTypeName.tabIndex = Index
   Index = Index + 1
   txtSurveyNo1.tabIndex = Index
   Index = Index + 1
   txtSurveyNo2.tabIndex = Index
   Index = Index + 1
   txtSurveyNo3.tabIndex = Index
   Index = Index + 1
   cmdDefine.tabIndex = Index
   Index = Index + 1
   cmdImport.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdChoose.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   Screen.MousePointer = vbDefault
   
   mSelected = False
   
   txtSurveyTypeName.Text = mSurveyTypeName
   txtSurveyTypeCode.Text = mSurveyTypeCode
   txtSurveyNo1.Text = mSurveyNo1
   txtSurveyNo3.Text = mSurveyNo3

'   If mCArrayTmp.ItemCount = 0 Then
'      Call SetDefaultSurveyNo
'   Else
'      txtSurveyNo1.Text = mSurveyNo1
'      txtSurveyNo2.Text = mSurveyNo2
'      txtSurveyNo3.Text = mSurveyNo3
'
'      Call CloneCgrdArray(mCArray, mCArrayTmp)
'      mCGridEX.Rebind
'   End If

   If mSurveyNo2 = "" Or mCArrayTmp.ItemCount = 0 Then
      Call SetDefaultSurveyNo
   Else
      txtSurveyNo1.Text = mSurveyNo1
      txtSurveyNo2.Text = mSurveyNo2
      txtSurveyNo3.Text = mSurveyNo3

      Call CloneCgrdArray(mCArray, mCArrayTmp)
      mCGridEx.Rebind
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub InitialMode()
On Error GoTo ErrHandle

   Select Case mMainMode
      Case Initial, Ready
         txtSurveyNo1.Enabled = False
         txtSurveyNo2.Enabled = False
         txtSurveyNo3.Enabled = False
         cmdDefine.Visible = False
         cmdImport.Visible = False
         cmdChoose.Visible = False

      Case Add, Edit
         'txtSurveyNo1.Enabled = True
         txtSurveyNo2.Enabled = True
         txtSurveyNo3.Enabled = True
         cmdDefine.Visible = True
         cmdImport.Visible = True
         cmdChoose.Visible = True

   Case Else
         'txtSurveyNo1.Enabled = True
         txtSurveyNo2.Enabled = True
         txtSurveyNo3.Enabled = True
         cmdDefine.Visible = True
         cmdImport.Visible = True
         cmdChoose.Visible = True

   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSurveyNo()
On Error GoTo ErrHandle
   
   Dim i As Long
   
   For i = 1 To mCArray.ItemCount
      mCArray(i, GCOL.C_RUNNING_NO) = ""
      mCArray(i, GCOL.C_YEAR) = ""
   Next i
   
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSurveyNo")
   Err.Raise gErrhandler.LastErrNo, "ClearSurveyNo", gErrhandler.LastErrMsg
End Sub

Private Sub SetDefaultSurveyNo()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim strData(GCOL.C_COUNT) As String
   
   mCArray.Clear
   mCGridEx.Rebind
   
   For i = 1 To mQuantity
      strData(GCOL.C_SEQ_NO) = i
      strData(GCOL.C_SURVEY_TYPE_CODE) = txtSurveyTypeCode.Text
      strData(GCOL.C_SURVEY_NO) = txtSurveyNo1.Text

      strData(GCOL.C_SURVEY_ID) = mCArrayTmp(i, GCOL.C_SURVEY_ID)
      
      mCArray.Add (strData)
   Next i
   
   mCGridEx.Rebind
   cmdChoose.Enabled = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetDefaultSurveyNo")
   Err.Raise gErrhandler.LastErrNo, "SetDefaultSurveyNo", gErrhandler.LastErrMsg
End Sub

Private Sub DefineSurveyNo()
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim lngSeqNo As Long
   Dim strSeqNo1 As String
   Dim strSeqNo2 As String
   Dim strSeqNo3 As String
   Dim formatSeqNo2 As String
   Dim LastRow As Integer
   
   For i = 1 To Len(txtSurveyNo2.Text)
      formatSeqNo2 = formatSeqNo2 & "0"
   Next
   
   LastRow = 1
   
   lngSeqNo = CLng(txtSurveyNo2.Text)
   For i = LastRow To mCArray.ItemCount
      strSeqNo2 = Format$(CStr(lngSeqNo), formatSeqNo2)
      mCArray(i, GCOL.C_SURVEY_NO) = txtSurveyNo1.Text
      mCArray(i, GCOL.C_RUNNING_NO) = strSeqNo2
      mCArray(i, GCOL.C_YEAR) = txtSurveyNo3.Text
      lngSeqNo = lngSeqNo + 1
   Next i
   
   mCGridEx.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DefineSurveyNo")
   Err.Raise gErrhandler.LastErrNo, "DefineSurveyNo", gErrhandler.LastErrMsg
End Sub

Private Sub CloneCgrdArray(mCArrayOld As CgrdArray, mCArrayNew As CgrdArray)
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim strData(GCOL.C_COUNT) As String
   
   mCArrayOld.Clear
   For i = 1 To mCArrayNew.ItemCount
      strData(GCOL.C_SEQ_NO) = mCArrayNew(i, GCOL.C_SEQ_NO)
      strData(GCOL.C_SURVEY_TYPE_CODE) = mCArrayNew(i, GCOL.C_SURVEY_TYPE_CODE)
      strData(GCOL.C_SURVEY_NO) = mCArrayNew(i, GCOL.C_SURVEY_NO)
      strData(GCOL.C_RUNNING_NO) = mCArrayNew(i, GCOL.C_RUNNING_NO)
      strData(GCOL.C_YEAR) = mCArrayNew(i, GCOL.C_YEAR)
      strData(GCOL.C_SURVEY_ID) = mCArrayNew(i, GCOL.C_SURVEY_ID)
      
      mCArrayOld.Add strData
   Next i
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CloneCgrdArray")
   Err.Raise gErrhandler.LastErrNo, "CloneCgrdArray", gErrhandler.LastErrMsg
End Sub

Private Function ValidateHeader() As Boolean
On Error GoTo ErrHandle
   
   ValidateHeader = False
   
   If Not AccValidate_LenghWithUnit(txtSurveyNo2.Text, "Running No.", 4, 5, True, , "หลัก") Then
      mLock.UnlockUI
      If txtSurveyNo2.Enabled And txtSurveyNo2.Visible Then
         txtSurveyNo2.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtSurveyNo3.Text, "ปี พ.ศ.", 2, 3, False) Then
      mLock.UnlockUI
      If txtSurveyNo3.Enabled And txtSurveyNo3.Visible Then
         txtSurveyNo3.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(txtSurveyNo3.Text) > 2 Then
      If IsNumeric(txtSurveyNo3.Text) Then
         mLock.UnlockUI
         MsgBox GetMsg(Invalid_Data, "ปี พ.ศ.", vbCrLf & "[ ตัวเลขต้องเท่ากับ 2 หลัก ]" & vbCrLf), vbExclamation, MSG_TITLE_EXCLAMATION
         If txtSurveyNo3.Enabled And txtSurveyNo3.Visible Then
            txtSurveyNo3.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         If Not IsNumeric(left$(txtSurveyNo3.Text, 2)) Then
            mLock.UnlockUI
            MsgBox GetMsg(Invalid_Data, "ปี พ.ศ.", vbCrLf & "[ ตัวอักษรต้องอยู่ตำแหน่งสุดท้ายและ 1 ตัวอักษรเท่านั้น ]"), vbExclamation, MSG_TITLE_EXCLAMATION
            If txtSurveyNo3.Enabled And txtSurveyNo3.Visible Then
               txtSurveyNo3.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Not IsNumeric(txtSurveyNo3.Text) Then
         mLock.UnlockUI
         MsgBox GetMsg(Invalid_Data, "ปี พ.ศ.", vbCrLf & "[ ตัวเลขต้องเท่ากับ 2 หลัก ]"), vbExclamation, MSG_TITLE_EXCLAMATION
         If txtSurveyNo3.Enabled And txtSurveyNo3.Visible Then
            txtSurveyNo3.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateHeader = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHeader")
   Err.Raise gErrhandler.LastErrNo, "ValidateHeader", gErrhandler.LastErrMsg
End Function

Private Function ValidateImportFileEqNo(pTypeCode As String, pEqNo1 As String, pEqNo2 As String, pEqNo3 As String, row As Long) As Boolean
On Error GoTo ErrHandle

   Dim strRow As String
   Dim i As Long

   ValidateImportFileEqNo = False

   strRow = " บรรทัดที่ " & row + 1 & " "

   If Not Trim$(pTypeCode) = Trim$(mSurveyTypeCode) Then
      mLock.UnlockUI
      MsgBox GetMsg(Invalid_Data, "รหัสประเภทครุภัณฑ์" & strRow, vbCrLf & "[ ต้องกรอกเป็นรหัสประเภทครุภัณฑ์เดียวกันกับข้อมูลลงทะเบียนคุมสินทรัพย์ ]" & vbCrLf), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(pEqNo1, "รหัสครุภัณฑ์" & strRow, 2, 4, True) Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   If Not Trim$(pEqNo1) = Trim$(mSurveyNo1) Then
      mLock.UnlockUI
      MsgBox GetMsg(Invalid_Data, "รหัสครุภัณฑ์" & strRow, vbCrLf & "[ ต้องกรอกเป็นรหัสครุภัณฑ์สำรวจเดียวกันกับข้อมูลลงทะเบียนคุมสินทรัพย์ ]" & vbCrLf), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not IsNumeric(pEqNo2) Then
      mLock.UnlockUI
      MsgBox GetMsg(Invalid_Data, "Running No." & strRow, vbCrLf & "[ ต้องเป็นตัวเลขเท่านั้น ]"), vbExclamation, MSG_TITLE_EXCLAMATION
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_LenghWithUnit(pEqNo2, "Running No." & strRow, 4, 5, True, , "หลัก") Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(pEqNo3, "ปี พ.ศ." & strRow, 2, 3, False) Then
      mLock.UnlockUI
      GoTo BEFORE_EXIT
   End If

   If Len(pEqNo3) > 2 Then
      If IsNumeric(pEqNo3) Then
         mLock.UnlockUI
         MsgBox GetMsg(Invalid_Data, "ปี พ.ศ." & strRow, vbCrLf & "[ ตัวเลขต้องเท่ากับ 2 หลัก ]" & vbCrLf), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      Else
         If Not IsNumeric(left$(pEqNo3, 2)) Then
            mLock.UnlockUI
            MsgBox GetMsg(Invalid_Data, "ปี พ.ศ." & strRow, vbCrLf & "[ ตัวอักษรต้องอยู่ตำแหน่งสุดท้ายและ 1 ตัวอักษรเท่านั้น ]"), vbExclamation, MSG_TITLE_EXCLAMATION
            GoTo BEFORE_EXIT
         End If
      End If
   Else
      If Not IsNumeric(pEqNo3) Then
         mLock.UnlockUI
         MsgBox GetMsg(Invalid_Data, "ปี พ.ศ." & strRow, vbCrLf & "[ ตัวเลขต้องเท่ากับ 2 หลัก ]"), vbExclamation, MSG_TITLE_EXCLAMATION
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateImportFileEqNo = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateImportFileEqNo")
   Err.Raise gErrhandler.LastErrNo, "ValidateImportFileEqNo", gErrhandler.LastErrMsg
End Function

Private Function ValidateGrid() As Boolean
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim pEqNo3 As String
   
   ValidateGrid = False
   
   For i = 1 To mCArray.ItemCount
      If Len(mCArray(i, GCOL.C_RUNNING_NO)) = 0 Then
         MsgBox GetMsg(Missing_Data, "Running No."), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If grdData.Enabled And grdData.Visible Then
            grdData.SetFocus
            grdData.COL = GCOL.C_RUNNING_NO + 1
            grdData.row = i
         End If
         GoTo BEFORE_EXIT
      End If
      If Not AccValidate_LenghWithUnit(mCArray(i, GCOL.C_RUNNING_NO), "Running No.", 4, 5, True, , "หลัก") Then
         mLock.UnlockUI
         If grdData.Enabled And grdData.Visible Then
            grdData.SetFocus
            grdData.COL = GCOL.C_RUNNING_NO + 1
            grdData.row = i
         End If
         GoTo BEFORE_EXIT
      End If
      If Not IsNumeric(mCArray(i, GCOL.C_RUNNING_NO)) Then
         MsgBox GetMsg(Invalid_Data, "Running No.", vbCrLf & "[ ต้องเป็นตัวเลขเท่านั้น ]"), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If grdData.Enabled And grdData.Visible Then
            grdData.SetFocus
            grdData.COL = GCOL.C_RUNNING_NO + 1
            grdData.row = i
         End If
         GoTo BEFORE_EXIT
      End If
      
      pEqNo3 = mCArray(i, GCOL.C_YEAR)
      If Len(pEqNo3) = 0 Then
         MsgBox GetMsg(Missing_Data, "ปี พ.ศ."), vbExclamation, MSG_TITLE_EXCLAMATION
         mLock.UnlockUI
         If grdData.Enabled And grdData.Visible Then
            grdData.SetFocus
            grdData.COL = GCOL.C_YEAR + 1
            grdData.row = i
         End If
         GoTo BEFORE_EXIT
      End If
      If Len(pEqNo3) > 2 Then
         If IsNumeric(pEqNo3) Then
            mLock.UnlockUI
            MsgBox GetMsg(Invalid_Data, "ปี พ.ศ.", vbCrLf & "[ ตัวเลขต้องเท่ากับ 2 หลัก ]" & vbCrLf), vbExclamation, MSG_TITLE_EXCLAMATION
            If grdData.Enabled And grdData.Visible Then
               grdData.SetFocus
               grdData.COL = GCOL.C_YEAR + 1
               grdData.row = i
            End If
            GoTo BEFORE_EXIT
         Else
            If Not IsNumeric(left$(pEqNo3, 2)) Then
               mLock.UnlockUI
               MsgBox GetMsg(Invalid_Data, "ปี พ.ศ.", vbCrLf & "[ ตัวอักษรต้องอยู่ตำแหน่งสุดท้ายและ 1 ตัวอักษรเท่านั้น ]"), vbExclamation, MSG_TITLE_EXCLAMATION
               If grdData.Enabled And grdData.Visible Then
                  grdData.SetFocus
                  grdData.COL = GCOL.C_YEAR + 1
                  grdData.row = i
               End If
               GoTo BEFORE_EXIT
            End If
         End If
      Else
         If Not IsNumeric(pEqNo3) Then
            mLock.UnlockUI
            MsgBox GetMsg(Invalid_Data, "ปี พ.ศ.", vbCrLf & "[ ตัวเลขต้องเท่ากับ 2 หลัก ]"), vbExclamation, MSG_TITLE_EXCLAMATION
            If grdData.Enabled And grdData.Visible Then
               grdData.SetFocus
               grdData.COL = GCOL.C_YEAR + 1
               grdData.row = i
            End If
            GoTo BEFORE_EXIT
         End If
      End If
   Next i
   
   ValidateGrid = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateGrid")
   Err.Raise gErrhandler.LastErrNo, "ValidateGrid", gErrhandler.LastErrMsg
End Function


