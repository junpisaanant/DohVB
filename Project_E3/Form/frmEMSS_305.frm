VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS_305 
   BackColor       =   &H00FFFFFF&
   Caption         =   "ค้นหารายชื่อช่าง"
   ClientHeight    =   6075
   ClientLeft      =   3465
   ClientTop       =   4110
   ClientWidth     =   5775
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   6075
   ScaleWidth      =   5775
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdClose 
      Caption         =   "ปิด"
      Height          =   300
      Left            =   4560
      TabIndex        =   8
      Top             =   5640
      Width           =   1100
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   300
      Left            =   90
      TabIndex        =   7
      Top             =   5640
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ค้นหา"
      ForeColor       =   &H00000000&
      Height          =   2205
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   5535
      Begin VB.ComboBox cboOfficerType 
         Height          =   315
         Left            =   1530
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1380
         Width           =   1815
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   4320
         TabIndex        =   5
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdFind 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   4320
         TabIndex        =   4
         Top             =   240
         Width           =   1100
      End
      Begin EMS.SmartTextBox txtFirstName 
         Height          =   315
         Left            =   1530
         TabIndex        =   2
         Top             =   660
         Width           =   2055
         _extentx        =   3625
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   14936298
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS_305.frx":0000
         textfont        =   "frmEMSS_305.frx":002C
      End
      Begin EMS.SmartTextBox txtLastName 
         Height          =   315
         Left            =   1530
         TabIndex        =   3
         Top             =   1020
         Width           =   2055
         _extentx        =   3625
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   14936298
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS_305.frx":0058
         textfont        =   "frmEMSS_305.frx":0084
      End
      Begin MSMask.MaskEdBox mskCardID 
         Height          =   300
         Left            =   1530
         TabIndex        =   1
         Top             =   300
         Width           =   2055
         _ExtentX        =   3625
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16777215
         ForeColor       =   0
         MaxLength       =   17
         Mask            =   "#-####-#####-##-#"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtPosName 
         Height          =   315
         Left            =   1530
         TabIndex        =   13
         Top             =   1740
         Width           =   2055
         _extentx        =   3625
         _extenty        =   556
         borderstyle     =   0
         bordercolor     =   0
         disablebackcolor=   14936298
         disableforecolor=   0
         maxlength       =   0
         maxvalue        =   0
         scrollbars      =   0
         tabonenter      =   0
         text            =   ""
         fixlength       =   0
         textfont        =   "frmEMSS_305.frx":00B0
         textfont        =   "frmEMSS_305.frx":00DC
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ประเภทตำแหน่ง"
         Height          =   255
         Left            =   210
         TabIndex        =   15
         Top             =   1380
         Width           =   1215
      End
      Begin VB.Label Label3 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อตำแหน่ง"
         Height          =   255
         Left            =   210
         TabIndex        =   14
         Top             =   1740
         Width           =   1215
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "นามสกุล"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   840
         TabIndex        =   11
         Top             =   1020
         Width           =   585
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ชื่อ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   1230
         TabIndex        =   10
         Top             =   660
         Width           =   195
      End
      Begin VB.Label Label8 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บัตร ประจำตัวประชาชน"
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   -165
         TabIndex        =   9
         Top             =   240
         Width           =   1620
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3135
      Left            =   90
      TabIndex        =   6
      Top             =   2400
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   5530
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      ForeColorInfoText=   8421504
      ForeColorHeader =   0
      AllowEdit       =   0   'False
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      GridLinesColor  =   8421504
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSS_305.frx":0108
      FormatStyle(2)  =   "frmEMSS_305.frx":0264
      FormatStyle(3)  =   "frmEMSS_305.frx":0314
      FormatStyle(4)  =   "frmEMSS_305.frx":03C8
      FormatStyle(5)  =   "frmEMSS_305.frx":04A0
      FormatStyle(6)  =   "frmEMSS_305.frx":0558
      FormatStyle(7)  =   "frmEMSS_305.frx":0638
      ImageCount      =   0
      PrinterProperties=   "frmEMSS_305.frx":0658
   End
End
Attribute VB_Name = "frmEMSS_305"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 5
Private Const CONST_CARD_ID = 0
Private Const CONST_FIRST_NAME = 1
Private Const CONST_LAST_NAME = 2
Private Const CONST_ENGINEER_ID = 3
Private Const CONST_OFFICER_ID = 4

Private mMP As Long

'Service Variable
Private mServiceOption As String
Private mEngineerID As String
Private mCardID As String
Private mFirstName As String
Private mLastName As String
Private mOfficerType As String
Private mPosName As String
Private mOfficerID As String

Private mCGridEx As CGridEX
Private mCArray As CGrdArray

Private Const TITLE_NAME As String = "ข้อมูลรายชื่อช่าง"
Private Const MODULE_NAME As String = "frmEMSS_305"
Private mLock As clsLockUI
Private mSelect As Boolean

Public Property Get EngineerID() As String
On Error GoTo ErrHandle

   EngineerID = mEngineerID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_EngineerID")
   err.Raise gErrhandler.LastErrNo, "PropGet_EngineerID", gErrhandler.LastErrMsg
End Property

Public Property Get OfficerID() As String
   OfficerID = mOfficerID
End Property

Public Property Get CardID() As String
On Error GoTo ErrHandle

   CardID = mCardID

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_CardID")
   err.Raise gErrhandler.LastErrNo, "PropGet_CardID", gErrhandler.LastErrMsg
End Property

Public Property Get FIRSTNAME() As String
On Error GoTo ErrHandle

   FIRSTNAME = mFirstName

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_FirstName")
   err.Raise gErrhandler.LastErrNo, "PropGet_FirstName", gErrhandler.LastErrMsg
End Property

Public Property Get LASTNAME() As String
On Error GoTo ErrHandle

   LASTNAME = mLastName

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_LastName")
   err.Raise gErrhandler.LastErrNo, "PropGet_LastName", gErrhandler.LastErrMsg
End Property

Public Property Get gSelect() As Boolean
On Error GoTo ErrHandle

   gSelect = mSelect

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_gSelect")
   err.Raise gErrhandler.LastErrNo, "PropGet_gSelect", gErrhandler.LastErrMsg
End Property

Private Sub cboOfficerType_Click()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   Index = cboOfficerType.listindex
   
   Select Case Index
      Case 0
         mOfficerType = "G"
      Case 1
         mOfficerType = "C"
      Case 2
         mOfficerType = "E"
      Case 3
         mOfficerType = "T"
      Case Else
         mOfficerType = ""
   End Select
   
   Call ClearGird
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboOfficerType_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   mskCardID.Text = gConstCardIDFormat
   txtFirstName.Text = ""
   txtLastName.Text = ""
   cboOfficerType.listindex = -1
   txtPosName.Text = ""
   
   Call ClearGird
   cmdSelect.Enabled = False
   
   Me.Enabled = True
   If mskCardID.Enabled Then
      mskCardID.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGird()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   cmdSelect.Enabled = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGird")
   err.Raise gErrhandler.LastErrNo, "ClearGird", gErrhandler.LastErrMsg
End Sub

Private Sub cmdClose_Click()
On Error GoTo ErrHandle

   mSelect = False
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If Not SearchEngineer Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SearchEngineer() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRecordCount As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strServiceOption As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   Dim pData() As String
   Dim strLike As String
   Dim strCardID As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   SearchEngineer = False
   
   strServiceName = "E3_SrhEngineer"
   
   mCArray.Clear
   mCGridEx.Rebind
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "SERVICE_OPTION", mServiceOption) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If mskCardID.Text = gConstCardIDFormat Then
      strCardID = ""
   Else
      strCardID = Replace(mskCardID.Text, "-", "")
   End If
   If Not SASDAddVar(gSASc, lngSin, "CARD_ID", strCardID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "FIRSTNAME", txtFirstName.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "LASTNAME", txtLastName.Text) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "OFFICER_TYPE", mOfficerType) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "POS_NAME", txtPosName.Text) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSASc, lngSout, lngRetCode, strRetMsg, True) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRecordCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_ENGINEER_ID) = SASDGetValue(gSASc, lngSout, "ENGINEER_ID")
   aString(CONST_CARD_ID) = SASDGetValue(gSASc, lngSout, "CARD_ID")
   aString(CONST_FIRST_NAME) = SASDGetValue(gSASc, lngSout, "FIRSTNAME")
   aString(CONST_LAST_NAME) = SASDGetValue(gSASc, lngSout, "LASTNAME")
   aString(CONST_OFFICER_ID) = SASDGetValue(gSASc, lngSout, "OFFICER_ID")
   
   For i = 0 To lngRecordCount - 1
   
      pData(CONST_ENGINEER_ID) = GetParam(aString(CONST_ENGINEER_ID), aStart(CONST_ENGINEER_ID), aEof(CONST_ENGINEER_ID))
      pData(CONST_CARD_ID) = FormatMask(GetParam(aString(CONST_CARD_ID), aStart(CONST_CARD_ID), aEof(CONST_CARD_ID)), gConstCardIDMask)
      pData(CONST_FIRST_NAME) = GetParam(aString(CONST_FIRST_NAME), aStart(CONST_FIRST_NAME), aEof(CONST_FIRST_NAME))
      pData(CONST_LAST_NAME) = GetParam(aString(CONST_LAST_NAME), aStart(CONST_LAST_NAME), aEof(CONST_LAST_NAME))
      pData(CONST_OFFICER_ID) = GetParam(aString(CONST_OFFICER_ID), aStart(CONST_OFFICER_ID), aEof(CONST_OFFICER_ID))
      
      If Not mCArray.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   mCGridEx.Rebind
   grdData.ColumnAutoResize = True
   
   SearchEngineer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "SearchEngineer")
   err.Raise gErrhandler.LastErrNo, "SearchEngineer", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   
   If Not SelectEngineer Then
      GoTo BEFORE_EXIT:
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle

   mMP = Screen.MousePointer
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Call InitForm_Style(Me)
   Call CenterForm(Me)
   Call InitGrid
   cmdSelect.Enabled = False
   mSelect = False
   
   mskCardID.Mask = gConstCardIDMask
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   
   Screen.MousePointer = vbDefault
   
   cboOfficerType.Clear
   cboOfficerType.AddItem "ข้าราชการ"
   cboOfficerType.AddItem "พนักงานราชการ"
   cboOfficerType.AddItem "ลูกจ้างประจำ"
   cboOfficerType.AddItem "ลูกจ้างชั่วคราว"
   cboOfficerType.listindex = -1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function SelectEngineer() As Boolean
On Error GoTo ErrHandle

   SelectEngineer = False
   
   If grdData.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mEngineerID = mCArray.data(grdData.RowIndex(grdData.row), CONST_ENGINEER_ID)
   mCardID = mCArray.data(grdData.RowIndex(grdData.row), CONST_CARD_ID)
   mFirstName = mCArray.data(grdData.RowIndex(grdData.row), CONST_FIRST_NAME)
   mLastName = mCArray.data(grdData.RowIndex(grdData.row), CONST_LAST_NAME)
   mOfficerID = mCArray(grdData.row, CONST_OFFICER_ID)
   
   mSelect = True
   Me.Hide

   SelectEngineer = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectEngineer")
   err.Raise gErrhandler.LastErrNo, "SelectEngineer", gErrhandler.LastErrMsg
End Function

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False
   
   If mskCardID.Text = gConstCardIDFormat And Len(Trim$(txtFirstName.Text)) + Len(Trim$(txtLastName.Text)) + Len(Trim$(txtPosName.Text)) = 0 And mOfficerType = "" Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskCardID.Enabled Then
         mskCardID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mskCardID.Text <> gConstCardIDFormat And Len(Replace(Replace(mskCardID.Text, "-", ""), "_", "")) <> 13 Then
      MsgBox GetMsg(Invalid_Data, "เลขที่บัตรประจำตัวประชาชน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskCardID.Enabled Then
         mskCardID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัตรประจำตัวประชาชน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "นามสกุล", 3, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ENGINEER_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "OFFICER_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 8

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(CONST_COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Screen.MousePointer = mMP
   Set frmEMSS_305 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not SelectEngineer Then
      GoTo BEFORE_EXIT:
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SelectEngineer Then
      GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardID_Change()
On Error GoTo ErrHandle

   Call ClearGird

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardID_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskCardID_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskCardID)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskCardID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFirstName_Change()
On Error GoTo ErrHandle

   Call ClearGird
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFirstName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtFirstName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtFirstName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFirstName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLastName_Change()
On Error GoTo ErrHandle

   Call ClearGird

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLastName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtLastName_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtLastName)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtLastName_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosName_Change()
On Error GoTo ErrHandle
   
   Call ClearGird
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPosName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPosName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPosName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                                Property                                                 ##
'###############################################

Public Property Let SetServiceOption(sOption As String)
   mServiceOption = sOption
End Property

