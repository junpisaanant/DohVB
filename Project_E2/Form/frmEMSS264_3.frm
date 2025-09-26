VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS264_3 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "เลือกศูนย์เครื่องจักรกล"
   ClientHeight    =   5160
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7185
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   7185
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   5100
      Left            =   45
      TabIndex        =   0
      Top             =   45
      Width           =   7125
      Begin VB.CommandButton cmdOrder 
         Caption         =   "เลื่อนไปล่างสุด"
         Height          =   360
         Index           =   3
         Left            =   5745
         TabIndex        =   6
         Top             =   1440
         Width           =   1185
      End
      Begin VB.CommandButton cmdOrder 
         Caption         =   "เลื่อนลง"
         Height          =   360
         Index           =   2
         Left            =   5745
         TabIndex        =   5
         Top             =   1035
         Width           =   1185
      End
      Begin VB.CommandButton cmdOrder 
         Caption         =   "เลื่อนขึ้น"
         Height          =   360
         Index           =   1
         Left            =   5745
         TabIndex        =   4
         Top             =   630
         Width           =   1185
      End
      Begin VB.CommandButton cmdOrder 
         Caption         =   "เลื่อนไปบนสุด"
         Height          =   360
         Index           =   0
         Left            =   5745
         TabIndex        =   3
         Top             =   225
         Width           =   1185
      End
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         Caption         =   "ปิด"
         Height          =   360
         Left            =   5745
         MaskColor       =   &H80000012&
         TabIndex        =   2
         Top             =   4440
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdAct 
         Appearance      =   0  'Flat
         Caption         =   "ตกลง"
         Height          =   360
         Index           =   0
         Left            =   5745
         MaskColor       =   &H80000012&
         TabIndex        =   1
         Top             =   4005
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin GridEX20.GridEX grdDataDemo1 
         Height          =   4575
         Left            =   180
         TabIndex        =   7
         Top             =   225
         Width           =   5295
         _ExtentX        =   9340
         _ExtentY        =   8070
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmEMSS264_3.frx":0000
         FormatStyle(2)  =   "frmEMSS264_3.frx":00E0
         FormatStyle(3)  =   "frmEMSS264_3.frx":023C
         FormatStyle(4)  =   "frmEMSS264_3.frx":02EC
         FormatStyle(5)  =   "frmEMSS264_3.frx":03A0
         FormatStyle(6)  =   "frmEMSS264_3.frx":0478
         FormatStyle(7)  =   "frmEMSS264_3.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSS264_3.frx":0550
      End
   End
End
Attribute VB_Name = "frmEMSS264_3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Const MODULE_NAME = "frmEMSS264_3"
Private Const SCREEN_ID = "EMSS264_3"
Private Const TITLE_NAME = "จัดลำดับหน่วยงาน"

Private mArrayDemo1 As CgrdArray
Private WithEvents mGridEXDemo1 As CGridEX
Attribute mGridEXDemo1.VB_VarHelpID = -1

Private mSCREEN_NO As String
Private mLock As clsLockUI
Private iMode As Enum_ScrMode
Private Const FilterPic = "CSV (*.csv)|*.csv"

'Private mGridEXDemo1 As CGridEX

Private Const CONST_SERVICE_OPTION_1 = "1"
Private Const CONST_SERVICE_OPTION_2 = "2"

Private Const CONST_MASTER_RENTER_CODE = "00000"

Private mRENTER_CODE As String
Private mRENTER_NAME_LIKE As String
Private mRENTER_TAX_ID As String
Private mRENTER_PARENT_ID As String
Private m_OPTION_STATUS As Boolean
Private m_Cancel As Boolean

Public Property Let gRENTER_CODE(pData As String)
   mRENTER_CODE = pData
End Property

Public Property Let gRENTER_NAME_LIKE(pData As String)
   mRENTER_NAME_LIKE = pData
End Property

Public Property Let gRENTER_TAX_ID(pData As String)
   mRENTER_TAX_ID = pData
End Property

Public Property Let gRENTER_PARENT_ID(pData As String)
   mRENTER_PARENT_ID = pData
End Property

Public Property Let gOPTION_STATUS(pData As Boolean)
   m_OPTION_STATUS = pData
End Property

Public Property Get SelectCancel() As Boolean
   SelectCancel = m_Cancel
End Property

'Public Property Let gMODULE_NAME(pData As String)
'   Set MODULE_NAME = pData
'End Property

'================================== Sub Program ==================================

'Private Sub InitGridDemo1()
'On Error GoTo ErrHandle
'   Dim m_GXColumns() As GXColumn
'   Dim m_ColCount As Long
'   Dim m_TotalWidth As Long
'   Set mArrayDemo1 = New CgrdArray
'   Set mGridEXDemo1 = New CGridEX
'
'   Call modUtil.Grid_Init_Default(grdDataDemo1, False, True, True)
'
'   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสศูนย์เครื่องจักรกล", 15, jgexAlignCenter)
'   Call modUtil.AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อศูนย์เครื่องจักรกล", 30, jgexAlignLeft)
'
'   m_TotalWidth = 45
'
'   Call modUtil.CrateGrid(grdDataDemo1, m_GXColumns, m_TotalWidth, 350)
'   Call mArrayDemo1.Init(2)
'   Call mGridEXDemo1.InitObject(grdDataDemo1, mArrayDemo1, , False)
'   mGridEXDemo1.AutoSortColumn = False
'   mGridEXDemo1.NotColumnResize = True
'
''   grdDataDemo1.FrozenColumns = 2
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "initGrid")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Public Property Get OrgCount() As Long
On Error GoTo ErrHandle
   OrgCount = mArrayDemo1.ItemCount
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_OrgCount")
   Err.Raise gErrhandler.LastErrNo, "PropGet_OrgCount", gErrhandler.LastErrMsg
End Property


Public Property Get orgId(ByVal Index As Long) As String
On Error GoTo ErrHandle
   orgId = mArrayDemo1(Index + 1, 2)
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_OrgID")
   Err.Raise gErrhandler.LastErrNo, "PropGet_OrgID", gErrhandler.LastErrMsg
End Property


Private Sub LoadGridDataDemo1()
   Dim pData(2) As String

   mArrayDemo1.Clear

   pData(0) = "250-00"
   pData(1) = "ส่วนบริหารเครื่องจักรกล"
   mArrayDemo1.Add (pData)

   pData(0) = "241-00"
   pData(1) = "ส่วนเครื่องจักรงานทาง"
   mArrayDemo1.Add (pData)

   pData(0) = "242-00"
   pData(1) = "ส่วนยานพาหนะและเครื่องจักรทั่วไป"
   mArrayDemo1.Add (pData)

   pData(0) = "243-00"
   pData(1) = "ส่วนวิชาการและแผนงาน"
   mArrayDemo1.Add (pData)

   pData(0) = "244-00"
   pData(1) = "ส่วนบริหารพัสดุ"
   mArrayDemo1.Add (pData)

   pData(0) = "245-00"
   pData(1) = "ส่วนสื่อสารและไฟฟ้า"
   mArrayDemo1.Add (pData)

   mGridEXDemo1.Rebind
End Sub



Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

  m_Cancel = False

   Select Case Index
      Case 0 'OK
         If grdDataDemo1.row <= 0 Then
            'Call ShowMsg(MSG_ORG_ERR_0039, vbInformation)
            mLock.UnlockUI
            Exit Sub
         End If
         m_Cancel = True
         
      Case 1 'Cancel
         m_Cancel = False
         
   End Select
   Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOrder_Click(Index As Integer)
On Error GoTo ErrHandle
Dim idx As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If grdDataDemo1.row <= 0 Then GoTo BEFORE_EXIT
   idx = grdDataDemo1.RowIndex(grdDataDemo1.row)
   Select Case Index
      Case 0 'Move First
         If idx > 1 Then
      
            mArrayDemo1.MoveRow 1, idx
            grdDataDemo1.Refetch True
            grdDataDemo1.RowSelected(1) = True
         End If
         
      Case 1 'Move Pre
         If idx > 1 Then
            mArrayDemo1.MoveRow idx - 1, idx
            grdDataDemo1.RefreshRowIndex idx - 1
            grdDataDemo1.RefreshRowIndex idx
            grdDataDemo1.RowSelected(grdDataDemo1.row - 1) = True
         End If
      Case 2 'Move Next
         If idx < mArrayDemo1.ItemCount Then
            mArrayDemo1.MoveRow idx + 1, idx
            grdDataDemo1.RefreshRowIndex idx
            grdDataDemo1.RefreshRowIndex idx + 1
            grdDataDemo1.RowSelected(grdDataDemo1.row + 1) = True
         End If
         
      Case 3 'Move Last
         If idx < mArrayDemo1.ItemCount Then
            mArrayDemo1.MoveRow mArrayDemo1.ItemCount, idx
            grdDataDemo1.Refetch True
            grdDataDemo1.RowSelected(mArrayDemo1.ItemCount) = True
         End If
   End Select
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrder_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

'=================================================================================

'===================================== Event =====================================

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim i As Long
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   'mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   
'   Me.tag = mSCREEN_NO

'   cmdAdd.Tag = "ADD"
'   cmdEdit.Tag = "EDIT"
'   cmdDelete.Tag = "DELETE"
'   cmdSearch.Tag = "SEARCH"
'   cmdDoc_no.Tag = "SEARCH"
'   cmdPrint.Tag = "PRINT"

   Call InitForm_Style(Me, True, True, True)
   iMode = Initial

   Call init_grid
   Call LoadData
   Screen.MousePointer = vbDefault
   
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

'Private Sub Form_Activate()
'On Error GoTo ErrHandle
'   If Not mLock.LockUI Then
'      Exit Sub
'   End If
'
'   frmMain.lblScreenName.Caption = TITLE_NAME
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'
'BEFORE_EXIT:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Exit Sub
'ErrHandle:
'   If Not mLock Is Nothing Then mLock.UnlockUI
'   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub init_grid()
On Error GoTo ErrHandle
Dim COL As JSColumn
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
        
   
   Set mArrayDemo1 = New CgrdArray
   Set mGridEXDemo1 = New CGridEX
   grdDataDemo1.AllowAddNew = False
   grdDataDemo1.AllowDelete = False
   grdDataDemo1.AllowEdit = False
      
   grdDataDemo1.Columns.Clear
   
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รหัสหน่วยงาน", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน", 3, jgexAlignLeft)
   
'   Set COL = grdDataDemo1.Columns.Add("รหัสหน่วยงาน", jgexText, jgexEditNone)
'   COL.Width = 300
'   COL.HeaderAlignment = jgexAlignCenter
'
'   Set COL = grdDataDemo1.Columns.Add("ชื่อหน่วยงาน", jgexText, jgexEditNone)
'   COL.Width = 1000
'   COL.HeaderAlignment = jgexAlignCenter
'
'
   m_TotalWidth = 6

   Call CrateGrid(grdDataDemo1, m_GXColumns, m_TotalWidth)

   Call mArrayDemo1.init(3)

   Call mGridEXDemo1.InitObject(grdDataDemo1, mArrayDemo1, , True)
    
'   Set mArrayDemo1 = New CgrdArray
'   mArrayDemo1.init (3)
'   Set mGridEXDemo1 = New CGridEX
'   Call mGridEXDemo1.InitObject(grdDataDemo1, mArrayDemo1, , True)
'   mGridEXDemo1.Rebind
   'Call Theme_SetGrid(mGridEXDemo1)
   grdDataDemo1.Columns(1).Width = 300
   grdDataDemo1.Columns(2).Width = 1000
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "init_grid")
   Err.Raise gErrhandler.LastErrNo, "init_grid", gErrhandler.LastErrMsg
End Sub



Private Function LoadData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim i As Long, n As Long
Dim j As Long
Dim arr(0 To 2) As String
Dim sCode As String, sName As String
Dim rcode As Long

   LoadData = False
   
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then
      GoTo BEFORE_EXIT
   End If
   
   'Prepair input
   'If Not SASC_AddValue("USER_ID", CStr(g_UserInfo.UserID), ErrMsg) Then Exit Function
   If Not SASDAddVar(gSASc, pSASD, "USER_NAME", gUserName) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "RENTER_NAME_LIKE", mRENTER_NAME_LIKE) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "RENTER_TAX_ID_LIKE", mRENTER_TAX_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "SERVICE_OPTION", CONST_SERVICE_OPTION_1) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "RENTER_PARENT_ID", mRENTER_PARENT_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, pSASD, "FLAG_LEVEL", ACTIVE_CODE) Then
      GoTo BEFORE_EXIT
   End If
         
   'Call service
   If Not CallService(gSASc, "E2_LstRenter", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   n = val(gSASc.SASDGetValue(rcode, "RECORD_COUNT"))
   If n < 1 Then GoTo BEFORE_EXIT
   
   mArrayDemo1.Clear
   
   If mRENTER_CODE = CONST_MASTER_RENTER_CODE Then
      j = 1
   Else
      j = 0
   End If
   
   For i = j To n - 1
      arr(0) = gSASc.SASDGetValue(rcode, "RENTER_CODE" & "[" & i & "]")
      arr(1) = gSASc.SASDGetValue(rcode, "RENTER_FIRST_NAME" & "[" & i & "]")
      arr(2) = gSASc.SASDGetValue(rcode, "RENTER_ID" & "[" & i & "]")
      Call mArrayDemo1.Add(arr)
   Next i
      
   mGridEXDemo1.Rebind
   
   LoadData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

'=================================================================================

'==================================== Button =====================================

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   m_Cancel = False
   Me.Hide
   'Unload Me

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'=================================================================================


