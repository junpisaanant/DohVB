VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA43 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเอกสาร พ.1-02"
   ClientHeight    =   5925
   ClientLeft      =   2985
   ClientTop       =   2220
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5925
   ScaleWidth      =   8400
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame fraCondition 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1635
      Left            =   70
      TabIndex        =   5
      Top             =   30
      Width           =   8235
      Begin VB.ComboBox cboPayStatus 
         Height          =   315
         Left            =   1590
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   1140
         Width           =   1460
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   2655
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   765
         Width           =   375
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   4875
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   765
         Width           =   375
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   315
         Left            =   6780
         TabIndex        =   1
         Top             =   600
         Width           =   1300
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   315
         Left            =   6780
         TabIndex        =   0
         Top             =   240
         Width           =   1300
      End
      Begin EMS.SmartTextBox txtF102No 
         Height          =   315
         Left            =   1620
         TabIndex        =   10
         Top             =   390
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   1620
         TabIndex        =   14
         Top             =   765
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3840
         TabIndex        =   15
         Top             =   765
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblStatus 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะการจ่าย"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   495
         TabIndex        =   13
         Top             =   1140
         Width           =   1005
      End
      Begin VB.Label lblF102No 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   690
         TabIndex        =   11
         Top             =   390
         Width           =   840
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ใบเบิก"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   735
         TabIndex        =   9
         Top             =   765
         Width           =   795
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H80000009&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3570
         TabIndex        =   8
         Top             =   765
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   3
      Top             =   5505
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   7010
      TabIndex        =   4
      Top             =   5505
      Width           =   1300
   End
   Begin GridEX20.GridEX grdData 
      Height          =   3690
      Left            =   60
      TabIndex        =   2
      Top             =   1755
      Width           =   8250
      _ExtentX        =   14552
      _ExtentY        =   6509
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      FormatStylesCount=   7
      FormatStyle(1)  =   "frmEMSSA43.frx":0000
      FormatStyle(2)  =   "frmEMSSA43.frx":015C
      FormatStyle(3)  =   "frmEMSSA43.frx":020C
      FormatStyle(4)  =   "frmEMSSA43.frx":02C0
      FormatStyle(5)  =   "frmEMSSA43.frx":0398
      FormatStyle(6)  =   "frmEMSSA43.frx":0450
      FormatStyle(7)  =   "frmEMSSA43.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSSA43.frx":0550
   End
End
Attribute VB_Name = "frmEMSSA43"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSSA43"
Private Const SCREEN_ID = "EMSSA43"
Private Const TITLE_NAME = "ค้นหาเอกสาร พ.1-02"

Private Enum GCOL
   C_SEQUENCE
   C_F102_NO
   C_F102_DATE
   C_FLAG_REC
   C_REQ_STATUS_DESC
   C_F102_ID
   C_REQ_STATUS
   C_COUNT
End Enum

Private Const CA_F102_DATE_FROM As Integer = 0
Private Const CA_F102_DATE_TO As Integer = 1

Private Const CBO_PAY_STATUS_WAIT As Integer = 0
Private Const CBO_PAY_STATUS_CLOSE As Integer = 1
Private Const CBO_PAY_STATUS_ALL As Integer = 2

Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private mSelected As Boolean
Private mF102ID As String
Private mF102No As String


'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SELECTED() As Boolean
   P_SELECTED = mSelected
End Property

Public Property Get P_F102_ID() As String
   P_F102_ID = mF102ID
End Property

Public Property Get P_F102_NO() As String
   P_F102_NO = mF102No
End Property


'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
    
   Set mLock = New clsLockUI
   Call mLock.init(Me)

   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True)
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If Not ValidateCondition Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListF102ForPay Then
      GoTo BEFORE_EXIT
   End If
   
   cmdChoose.Enabled = True

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearCondition
   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdChoose_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Call ChooseClick

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(index))
   
   mLock.UnlockUI
   If mskDate(index).Enabled Then
      mskDate(index).SetFocus
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub cboPayStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboPayStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_DblClick()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ChooseClick
   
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

Private Sub mskDate_Change(index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_GotFocus(index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetHighLightMaskEdBox(mskDate(index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF102No_Change()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClearGrid
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF102No_Change")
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
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 7, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-02", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่จัดทำ", 13, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะการจ่าย", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะจัดซื้อจัดจ้าง", 20, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "F102_ID", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "REQ_STATUS", 0, jgexAlignCenter, , , False)
   
   m_TotalWidth = 100

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialGrid")
   Err.Raise gErrhandler.LastErrNo, "InitialGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetControlProperty()
On Error GoTo ErrHandle
   
   Dim i As Integer
   
   Call ResetControlProperty(Me)
   
   For i = 0 To cmdDate.count - 1
      cmdDate(i).Picture = LoadResPicture("CALENDAR", 0)
   Next i
   
   txtF102No.MaxLength = 20
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim index As Integer
   
   index = 0
   txtF102No.tabIndex = index
   index = index + 1
   mskDate(CA_F102_DATE_FROM).tabIndex = index
   index = index + 1
   cmdDate(CA_F102_DATE_FROM).tabIndex = index
   index = index + 1
   mskDate(CA_F102_DATE_TO).tabIndex = index
   index = index + 1
   cmdDate(CA_F102_DATE_TO).tabIndex = index
   index = index + 1
   cboPayStatus.tabIndex = index
   index = index + 1
   cmdSearch.tabIndex = index
   index = index + 1
   cmdClear.tabIndex = index
   index = index + 1
   grdData.tabIndex = index
   index = index + 1
   cmdChoose.tabIndex = index
   index = index + 1
   cmdExit.tabIndex = index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle
   
   Me.Caption = TITLE_NAME & " [" & SCREEN_ID & "]"
   
   mSelected = False
   cmdChoose.Enabled = False
   
   cboPayStatus.Clear
   cboPayStatus.AddItem PAY_STATUS_WAIT_DESC
   cboPayStatus.AddItem PAY_STATUS_CLOSE_DESC
   cboPayStatus.AddItem ALL_DESC
   cboPayStatus.listindex = CBO_PAY_STATUS_ALL
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearCondition()
On Error GoTo ErrHandle
   
   Dim obj As control
   
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
         obj.tag = ""
      ElseIf TypeOf obj Is MaskEdBox Then
         obj.Text = ClearMskEd(obj)
         obj.tag = ""
      End If
   Next
   
   cboPayStatus.listindex = CBO_PAY_STATUS_ALL
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearCondition")
   Err.Raise gErrhandler.LastErrNo, "ClearCondition", gErrhandler.LastErrMsg
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEx.Rebind
   
   cmdChoose.Enabled = False
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ChooseClick()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mSelected = True
   
   mF102ID = mCArray(grdData.row, GCOL.C_F102_ID)
   mF102No = mCArray(grdData.row, GCOL.C_F102_NO)
   
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ChooseClick")
   Err.Raise gErrhandler.LastErrNo, "ChooseClick", gErrhandler.LastErrMsg
End Sub

Private Function EncodePayStatus(index As Integer) As String
On Error GoTo ErrHandle
   
   Select Case index
      Case CBO_PAY_STATUS_WAIT
         EncodePayStatus = PAY_STATUS_WAIT
      Case CBO_PAY_STATUS_CLOSE
         EncodePayStatus = PAY_STATUS_CLOSE
      Case CBO_PAY_STATUS_ALL
         EncodePayStatus = ALL
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EncodePayStatus")
   Err.Raise gErrhandler.LastErrNo, "EncodePayStatus", gErrhandler.LastErrMsg
End Function

Private Function DecodeFlagRec(value As String) As String
On Error GoTo ErrHandle
   
   Select Case value
      Case FLAG_REC_NO
         DecodeFlagRec = FLAG_REC_NO_DESC
      Case FLAG_REC_PARTIAL
         DecodeFlagRec = FLAG_REC_PARTIAL_DESC
      Case FLAG_REC_CLOSE
         DecodeFlagRec = FLAG_REC_CLOSE_DESC
   End Select
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DecodeFlagRec")
   Err.Raise gErrhandler.LastErrNo, "DecodeFlagRec", gErrhandler.LastErrMsg
End Function

Private Function ValidateCondition() As Boolean
On Error GoTo ErrHandle
   
   Dim enErrType As Enum_ErrorType
   
   ValidateCondition = False
   
   If Len(txtF102No.Text) = 0 _
   And mskDate(CA_F102_DATE_FROM).Text = gConstMskDate _
   And mskDate(CA_F102_DATE_TO).Text = gConstMskDate _
   And cboPayStatus.listindex = CBO_PAY_STATUS_ALL Then
      MsgBox GetMsg(Require_Condition), vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF102No.Text, lblF102No.Caption, 1, 20, False, False) Then
      mLock.UnlockUI
      If txtF102No.Enabled And txtF102No.Visible Then
         txtF102No.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(CA_F102_DATE_FROM), mskDate(CA_F102_DATE_TO), "วันที่ใบเบิก (จาก) ", "วันที่ใบเบิก (ถึง) ", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(CA_F102_DATE_FROM).Enabled And mskDate(CA_F102_DATE_TO).Visible Then
               mskDate(CA_F102_DATE_FROM).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(CA_F102_DATE_TO).Enabled And mskDate(CA_F102_DATE_TO).Visible Then
               mskDate(CA_F102_DATE_TO).SetFocus
            End If
      End Select
      GoTo BEFORE_EXIT
   End If
   
   ValidateCondition = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCondition")
   Err.Raise gErrhandler.LastErrNo, "ValidateCondition", gErrhandler.LastErrMsg
End Function

Private Function ListF102ForPay() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim lngRetCode As Long
   Dim strRetMsg As String
   
   Dim i As Integer
   Dim lngRowCount As Long
   Dim lngColCount As Long
   Dim strData() As String
   Dim cls As clsPipeData
   
   Dim strOrgID As String
   Dim strF102No As String
   Dim strF102DateFrom As String
   Dim strF102DateTo As String
   Dim strPayStatus As String
   
   ListF102ForPay = False
   
   strServiceName = "E10_LstF102ForPay"
   
   mCArray.Clear
   mCGridEx.Rebind

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strOrgID = gUser.ORG_ID
   strF102No = txtF102No.Text
   strF102DateFrom = DateDMY2YMD(mskDate(CA_F102_DATE_FROM).Text)
   strF102DateTo = DateDMY2YMD(mskDate(CA_F102_DATE_TO).Text)
   strPayStatus = EncodePayStatus(cboPayStatus.listindex)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", strOrgID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "F102_NO", strF102No) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "S_F102_DATE", strF102DateFrom) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "E_F102_DATE", strF102DateTo) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "PAY_STATUS", strPayStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If
      
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg) Then
      GoTo BEFORE_EXIT
   End If
   
   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   
   ReDim strData(GCOL.C_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .init(gSaSc, ColumnPipe, lngRowCount, GCOL.C_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
            
      Call .SetValue(GCOL.C_F102_ID, "F102_ID")
      Call .SetValue(GCOL.C_F102_NO, "F102_NO")
      Call .SetValue(GCOL.C_F102_DATE, "F102_DATE")
      Call .SetValue(GCOL.C_FLAG_REC, "FLAG_REC")
      Call .SetValue(GCOL.C_REQ_STATUS, "REQ_STATUS")
      Call .SetValue(GCOL.C_REQ_STATUS_DESC, "REQ_STATUS_DESC")
      
      For i = 1 To lngRowCount
         strData(GCOL.C_SEQUENCE) = i
         strData(GCOL.C_F102_ID) = .GetValue(GCOL.C_F102_ID)
         strData(GCOL.C_F102_NO) = .GetValue(GCOL.C_F102_NO)
         strData(GCOL.C_F102_DATE) = ThaiDate(.GetValue(GCOL.C_F102_DATE))
         strData(GCOL.C_FLAG_REC) = DecodeFlagRec(.GetValue(GCOL.C_FLAG_REC))
         strData(GCOL.C_REQ_STATUS) = .GetValue(GCOL.C_REQ_STATUS)
         strData(GCOL.C_REQ_STATUS_DESC) = .GetValue(GCOL.C_REQ_STATUS_DESC)
         
         If Not mCArray.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   mCGridEx.Rebind
   
   ListF102ForPay = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListF102ForPay")
   Err.Raise gErrhandler.LastErrNo, "ListF102ForPay", gErrhandler.LastErrMsg
End Function
