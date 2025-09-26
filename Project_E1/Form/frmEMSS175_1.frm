VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS175_1 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7185
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   11100
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7185
   ScaleWidth      =   11100
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2610
      TabIndex        =   7
      Top             =   6750
      Width           =   1230
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3870
      TabIndex        =   8
      Top             =   6750
      Width           =   1230
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8400
      TabIndex        =   9
      Top             =   6750
      Width           =   1230
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1350
      TabIndex        =   6
      Top             =   6750
      Width           =   1230
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   90
      TabIndex        =   5
      Top             =   6750
      Width           =   1230
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1155
      Left            =   60
      TabIndex        =   13
      Top             =   0
      Width           =   10875
      Begin EMS.SmartTextBox txtFrameGrpDesc 
         Height          =   315
         Left            =   2040
         TabIndex        =   1
         Top             =   660
         Width           =   4365
         _ExtentX        =   7699
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   40
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin EMS.SmartTextBox txtFrameGrpName 
         Height          =   315
         Left            =   2040
         TabIndex        =   0
         Top             =   300
         Width           =   1185
         _ExtentX        =   2090
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   10
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
         Id              =   ""
         FixLength       =   -1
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
      Begin VB.Label lblBudgetYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสกลุ่มกรอบ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   990
         TabIndex        =   15
         Top             =   345
         Width           =   975
      End
      Begin VB.Label lblOrderNo 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ชื่อกลุ่มกรอบอัตรากำลัง"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   345
         TabIndex        =   14
         Top             =   705
         Width           =   1590
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   705
      Left            =   60
      TabIndex        =   12
      Top             =   6000
      Width           =   10875
      Begin VB.CommandButton cmdDeleteDetail 
         Caption         =   "ลบรายการ"
         Height          =   375
         Left            =   9480
         TabIndex        =   4
         Top             =   180
         Width           =   1230
      End
      Begin VB.CommandButton cmdAddDetail 
         Caption         =   "เพิ่มรายการ"
         Height          =   375
         Left            =   8190
         TabIndex        =   3
         Top             =   180
         Width           =   1230
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4725
      Left            =   60
      TabIndex        =   2
      Top             =   1170
      Width           =   10875
      _ExtentX        =   19182
      _ExtentY        =   8334
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS175_1.frx":0000
      Column(2)       =   "frmEMSS175_1.frx":017C
      Column(3)       =   "frmEMSS175_1.frx":0298
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS175_1.frx":03BC
      FormatStyle(2)  =   "frmEMSS175_1.frx":0518
      FormatStyle(3)  =   "frmEMSS175_1.frx":05C8
      FormatStyle(4)  =   "frmEMSS175_1.frx":067C
      FormatStyle(5)  =   "frmEMSS175_1.frx":0754
      FormatStyle(6)  =   "frmEMSS175_1.frx":080C
      ImageCount      =   0
      PrinterProperties=   "frmEMSS175_1.frx":08EC
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   9690
      TabIndex        =   10
      Top             =   6750
      Width           =   1230
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   9690
      TabIndex        =   11
      Top             =   6750
      Width           =   1230
   End
End
Attribute VB_Name = "frmEMSS175_1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS175_1"
Private Const SCREEN_ID = "EMSS175_1"
Private Const TITLE_NAME = "กลุ่มกรอบอัตรากำลัง"
Private Enum COL
   seq = 0
   EQ_DESCRIPTION
   RENT_GROUP_NAME
   EQ_FRAME_GRP_ID
   EQ_FRAME_GRP_NAME
   EQ_FRAME_GRP_DESC
   EQ_TYPE_CODE
   RENT_GROUP_CODE
   count
End Enum
Private mOldGrpName As String
Private mEqFrameID As String
Private mEqFrameGrpID As String
Private iMode As Enum_ScrMode
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private BUDGET_EQUIP_TYPE As String
Private m_Cancel As Boolean

Public Property Let mEQ_FRAME_ID(val As String)
   mEqFrameID = val
End Property
Private Sub ClearData()
On Error GoTo ErrHandle

   Call ClearGrid
   txtFrameGrpName.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   Call ClearData
   Call SetButton(Add)
   mLock.UnlockUI
   txtFrameGrpName.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAddDetail_Click()
On Error GoTo ErrHandle
   Dim data() As String
   Dim i As Long
   Dim frm As frmEMSS175_6
   Set frm = New frmEMSS175_6
   

   frm.gCOLUMN_COUNT_CODE = COL.count
   frm.gCODE_FOR_CHECKBOX = mArray

   frm.Show vbModal
   
   ReDim data(COL.count) As String

   If frm.SelectCancel Then GoTo BEFORE_EXIT
   mArray.Clear

   For i = 0 To frm.gARRAY_RENT_GROUP.ItemCount - 1
         
      data(COL.seq) = i + 1
      data(COL.EQ_TYPE_CODE) = frm.gARRAY_RENT_GROUP(i + 1, 1)
      data(COL.RENT_GROUP_CODE) = frm.gARRAY_RENT_GROUP(i + 1, 2)
      
      data(COL.EQ_DESCRIPTION) = data(COL.EQ_TYPE_CODE) & "-" & data(COL.RENT_GROUP_CODE)
      data(COL.RENT_GROUP_NAME) = frm.gARRAY_RENT_GROUP(i + 1, 3)
      mArray.Add data
   Next i

   mGridEX.Rebind
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAddDetail_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   
   
   
   Call ClearGrid
   
   txtFrameGrpName.Text = mOldGrpName
   If iMode = edit Then Call GetData
   
   Call SetButton(Ready)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
Dim sDetail As String
   
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      'mLock.UnlockUI: If txtRenterCode.Enabled Then txtRenterCode.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not DeleteData Then GoTo BEFORE_EXIT
   Call ClearData
   txtFrameGrpName.Text = ""
   Call SetButton(Initial)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long

DeleteData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_GRP_ID", mArray(grdData.row, COL.EQ_FRAME_GRP_ID)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_DelFrameGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Call Message Show Add Data Complete
   Call GetResMsg(0, GetMsg(Delete_Data_Ready), , vbExclamation, MSG_TITLE_INFORMATION)

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Sub cmdDeleteDetail_Click()
On Error GoTo ErrHandle
   
   Dim row As Long
   
   Dim sDetail As String

   sDetail = "รายการ" & TITLE_NAME
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
    row = grdData.row
    Call mArray.Remove(row)
    mGridEX.Rebind
   If mArray.ItemCount <= 0 Then
      cmdDeleteDetail.enabled = False
      GoTo BEFORE_EXIT
   End If
   If row > mArray.ItemCount Then row = mArray.ItemCount
   grdData.row = row
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDeleteDetail_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdDeleteDetail_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   mOldGrpName = txtFrameGrpName.Text
   Call SetButton(edit)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

      Unload Me
      m_Cancel = True
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
ValidateData = False
   
   If txtFrameGrpName.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รหัสกลุ่มกรอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFrameGrpName.enabled Then txtFrameGrpName.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If txtFrameGrpDesc.Text = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, "ชื่อกลุ่มกรอบ"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If txtFrameGrpDesc.enabled Then txtFrameGrpDesc.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If mArray.ItemCount <= 0 Then
      Call GetResMsg(0, GetMsg(Missing_Data, "รายละเอียดกลุ่มกรอบ อย่างน้อย 1 รายการ "), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI: If cmdAddDetail.enabled Then cmdAddDetail.SetFocus
      GoTo BEFORE_EXIT
   End If
   
ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not ValidateData Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   Else
      If Not UpdateData Then GoTo BEFORE_EXIT
   End If
   
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

      
   Dim frm As frmEMSS175_2
   Set frm = New frmEMSS175_2
   
   frm.mEQ_FRAME_ID = mEqFrameID
   Load frm
   
   frm.Show vbModal
   
   If frm.Cancel Then GoTo BEFORE_EXIT
   
   txtFrameGrpName.Text = frm.mGRP_NAME
   mEqFrameGrpID = frm.pEQ_FRAME_GRP_ID
   Call GetData
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call InitForm_Style(Me, True, True, True)

   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   Call initGrid
   Call SetButton(Initial)
   m_Cancel = True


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
   Set mLock = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS175_1 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub grdData_DblClick()
On Error GoTo ErrHandle

   If Not MyChooseClick Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_DblClick")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle

   If KeyCode = 13 Then
      If Not MyChooseClick Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
   
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสกลุ่มเครื่องจักรกล", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อกลุ่มเครื่องจักรกล", 3, jgexAlignLeft)
   
   m_TotalWidth = 6
      
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   
   Call mArray.init(COL.count)
   Call mGridEX.InitObject(grdData, mArray, , False)
   
   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
   
    grdData.Columns(1).Width = 1035
    grdData.Columns(2).Width = 2505
    grdData.Columns(3).Width = 5220



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Sub GetData()
On Error GoTo ErrHandle
   
   If Not LoadData Then
      Call SetButton(Initial)
   Else
      Call SetButton(Ready)
   End If
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Sub
Private Function AddVar(ByRef pSASD As Long) As Boolean
On Error GoTo ErrHandle
   Dim i As Long
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_GRP_DESC", Trim$(txtFrameGrpDesc.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_GRP_NAME", Trim$(txtFrameGrpName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_GRP_ID", mEqFrameGrpID) Then GoTo BEFORE_EXIT
   For i = 1 To mArray.ItemCount
      
      If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_GROUP_CODE", mArray(i, COL.RENT_GROUP_CODE), i - 1) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_TYPE_CODE", mArray(i, COL.EQ_TYPE_CODE), i - 1) Then GoTo BEFORE_EXIT
   Next i
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT_D", mArray.ItemCount) Then GoTo BEFORE_EXIT
   
   AddVar = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddVar")
   Err.Raise gErrhandler.LastErrNo, "AddVar", gErrhandler.LastErrMsg
End Function

Private Function UpdateData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As String

   UpdateData = False
   pSASD = gSaSc.SASDAlloc
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_UpdFrameGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT

   UpdateData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As String
   InsertData = False
   pSASD = gSaSc.SASDAlloc
   
   If Not AddVar(pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_InsFrameGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   mEqFrameGrpID = SASDGetValue(gSaSc, rcode, "EQ_FRAME_GRP_ID")

   InsertData = True
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function
Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As String
Dim pdata() As String
Dim RowCount As Long

Dim cls As clsPipeData
Dim i As Long

   LoadData = False
   txtFrameGrpDesc.Text = ""
   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_GRP_NAME", Trim$(txtFrameGrpName.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_FRAME_ID", mEqFrameID) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E1_LstFrameRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   RowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))
    
   Set cls = New clsPipeData
   If Not cls.init(gSaSc, RowPipe, RowCount, COL.count, rcode) Then GoTo BEFORE_EXIT
   
   For i = 0 To RowCount - 1
      ReDim pdata(COL.count) As String
      Call cls.SetValue(i, "RECORD")
      pdata(COL.seq) = i + 1
      
      pdata(COL.EQ_FRAME_GRP_ID) = cls.GetValue(i)
      pdata(COL.EQ_FRAME_GRP_NAME) = cls.GetValue(i)
      pdata(COL.EQ_FRAME_GRP_DESC) = cls.GetValue(i)
      pdata(COL.EQ_TYPE_CODE) = cls.GetValue(i)
      pdata(COL.RENT_GROUP_CODE) = cls.GetValue(i)
      pdata(COL.RENT_GROUP_NAME) = cls.GetValue(i)
      pdata(COL.EQ_DESCRIPTION) = pdata(COL.EQ_TYPE_CODE) & "-" & pdata(COL.RENT_GROUP_CODE)
      mArray.Add pdata
      
   Next i
   txtFrameGrpDesc.Text = pdata(COL.EQ_FRAME_GRP_DESC)
   LoadData = True
   
BEFORE_EXIT:
   mGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Function MyChooseClick() As Boolean
On Error GoTo ErrHandle

   MyChooseClick = False
   


   MyChooseClick = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyChooseClick")
   Err.Raise gErrhandler.LastErrNo, "MyChooseClick", gErrhandler.LastErrMsg
End Function

Private Sub txtFrameGrpName_Change()
On Error GoTo ErrHandle
   
   If iMode <> Ready Then GoTo BEFORE_EXIT
   
   Call ClearGrid
   Call SetButton(Initial)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtFrameGrpName_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mArray.ItemCount > 0 Then
      mArray.Clear
      mGridEX.Rebind
   End If
   
   txtFrameGrpDesc.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(sMode As Enum_ScrMode)
On Error GoTo ErrHandle
   
   If sMode = Ready And mArray.ItemCount <= 0 Then sMode = Initial
   
   Call SetMode(Me, sMode)
   Select Case sMode
      Case Initial, Ready
         txtFrameGrpDesc.Locked = True
         cmdAddDetail.Visible = False
         cmdDeleteDetail.Visible = False
      Case Add, edit
         
         txtFrameGrpDesc.Locked = False
         cmdAddDetail.Visible = True
         cmdDeleteDetail.Visible = mArray.ItemCount > 0
   End Select
   iMode = sMode
   grdData.enabled = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub txtFrameGrpName_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii <> 13 Or iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   Call GetData

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtFrameGrpName_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
