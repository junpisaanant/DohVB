VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS531 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7020
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11745
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7020
   ScaleWidth      =   11745
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6495
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11715
      Begin GridEX20.GridEX grdData 
         Height          =   5685
         Left            =   120
         TabIndex        =   3
         Top             =   660
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   10028
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         PreviewRowLines =   3
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         SelectionStyle  =   1
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         ItemCount       =   1
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS531.frx":0000
         FormatStyle(2)  =   "frmACCS531.frx":015C
         FormatStyle(3)  =   "frmACCS531.frx":020C
         FormatStyle(4)  =   "frmACCS531.frx":02C0
         FormatStyle(5)  =   "frmACCS531.frx":0398
         FormatStyle(6)  =   "frmACCS531.frx":0450
         FormatStyle(7)  =   "frmACCS531.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS531.frx":0550
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   1920
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   270
         Width           =   4305
         _ExtentX        =   7594
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1170
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   270
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หน่วยงาน"
         Height          =   195
         Left            =   420
         TabIndex        =   6
         Top             =   270
         Width           =   690
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10290
      TabIndex        =   1
      Top             =   6570
      Width           =   1335
   End
   Begin VB.CommandButton cmdSelect 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   6570
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS531"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmACCS531"
Private Const SCREEN_ID = "ACCS531"
Private Const TITLE_NAME = "ข้อมูลรายการงานค้างดำเนินงาน"

Private mLock As clsLockUI
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode

Private mFromMainMenu As Boolean

Private Enum COL
   C_WARN_DESC
   C_ORG_NAME
   C_WARN_TYPE
   C_BUDGET_YEAR
   C_TB_MM_MONTH
   C_ORG_ID
   C_COUNT
End Enum

Public Property Let P_FROM_MAIN_MENU(pValue As Boolean)
   mFromMainMenu = pValue
End Property


Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabindex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   grdData.TabIndex = Index
   Index = Index + 1
   cmdSelect.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   txtOrgCode.TabIndex = Index
   Index = Index + 1
   txtOrgName.TabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetProperty()
On Error GoTo ErrHandle

   txtOrgCode.Enabled = False
   txtOrgCode.TabStop = False
   txtOrgCode.alignment = vbCenter
   
   txtOrgName.Enabled = False
   txtOrgName.TabStop = False
   txtOrgName.alignment = vbLeftJustify
   
   grdData.Enabled = True
   grdData.TabStop = True
   
   cmdSelect.TabStop = True
   cmdExit.TabStop = True
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetProperty")
   Err.Raise gErrhandler.LastErrNo, "SetProperty", gErrhandler.LastErrMsg
End Sub

Private Sub InitData()
On Error GoTo ErrHandle

   Call InitForm_Style(Me, False, True, True)
   
   txtOrgCode.Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.ORG_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitData")
   Err.Raise gErrhandler.LastErrNo, "InitData", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงานต้นสังกัด / ผู้แจ้ง", 2, jgexAlignLeft)
   
   m_TotalWidth = 6
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   
   Call mCArray.init(COL.C_COUNT)
      
   Call mCGridEX.InitObject(grdData, mCArray, , False)

   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData
   
   Dim sORG_ID As String
   Dim sORG_CENTER As String
   
   LoadData = False

   mCArray.Clear
   
   sORG_ID = gUser.ORG_ID
   sORG_CENTER = gUser.ORG_CENTER
      
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", sORG_CENTER) Then GoTo BEFORE_EXIT
      
   If Not modUtil.CallService(gSaSc, "A5_LstWarning", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   Set cls = New clsPipeData
   
   If Not cls.init(gSaSc, ColumnPipe, rowCount, COL.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL.C_ORG_NAME, "ORG_NAME")
   Call cls.SetValue(COL.C_WARN_DESC, "WARN_DESC ")
   Call cls.SetValue(COL.C_WARN_TYPE, "WARN_TYPE")
   Call cls.SetValue(COL.C_BUDGET_YEAR, "BUDGET_YEAR")
   Call cls.SetValue(COL.C_TB_MM_MONTH, "TB_MM_MONTH")
   Call cls.SetValue(COL.C_ORG_ID, "ORG_ID")

   For i = 0 To rowCount - 1
      pData(COL.C_ORG_NAME) = cls.GetValue(COL.C_ORG_NAME)
      pData(COL.C_WARN_DESC) = cls.GetValue(COL.C_WARN_DESC)
      pData(COL.C_WARN_TYPE) = cls.GetValue(COL.C_WARN_TYPE)
      pData(COL.C_BUDGET_YEAR) = cls.GetValue(COL.C_BUDGET_YEAR)
      pData(COL.C_TB_MM_MONTH) = cls.GetValue(COL.C_TB_MM_MONTH)
      pData(COL.C_ORG_ID) = cls.GetValue(COL.C_ORG_ID)
     
      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub SelectData()
On Error GoTo ErrHandle

   Dim frm As Form
   
   If Not mCArray.ItemCount > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not grdData.row > 0 Then
      GoTo BEFORE_EXIT
   End If
   
   Select Case mCArray(grdData.row, COL.C_WARN_TYPE)
      Case 1
'         If Not CheckScreenPermission("ACCS515", "ACCS515") Then
'            GoTo BEFORE_EXIT
'         End If
        
         Set frm = New frmACCS515
         frm.P_FROM_WARNING_PAGE = True
         frm.P_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
         frm.P_MONTH = mCArray(grdData.row, COL.C_TB_MM_MONTH)
      
      Case 2
'         If Not CheckScreenPermission("ACCS513", "ACCS513") Then
'            GoTo BEFORE_EXIT
'         End If
                  
         Set frm = New frmACCS513
         frm.P_FROM_WARNING_PAGE = True
         frm.P_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
         frm.pFrom501 = mFromMainMenu
     
      Case 3
'         If Not CheckScreenPermission("ACCS502", "ACCS502") Then
'            GoTo BEFORE_EXIT
'         End If
                  
         Set frm = New frmACCS502
         frm.P_FROM_WARNING_PAGE = True
         frm.P_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
         
      Case 4
'         If Not CheckScreenPermission("ACCS504", "ACCS504") Then
'            GoTo BEFORE_EXIT
'         End If
                 
         Set frm = New frmACCS504
         frm.P_FROM_WARNING_PAGE = True
         frm.P_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
         
      Case 5
'        If Not CheckScreenPermission("ACCS509", "ACCS509") Then
'            GoTo BEFORE_EXIT
'         End If

         Set frm = New frmACCS509
         frm.P_FROM_WARNING_PAGE = True
         frm.P_BUDGET_YEAR = mCArray(grdData.row, COL.C_BUDGET_YEAR)
         
      Case Else
         GoTo BEFORE_EXIT
      
   End Select
   
   Call Openform_Child(frm, , True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
End Sub

Public Function ReloadData() As Boolean
On Error GoTo ErrHandle
   
   ReloadData = False
   
   If Not LoadData Then
      cmdSelect.Enabled = False
      GoTo BEFORE_EXIT
   End If
   
   If mCArray.ItemCount > 0 Then
      cmdSelect.Enabled = True
   Else
      cmdSelect.Enabled = False
   End If
   
   ReloadData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ReloadData")
   Err.Raise gErrhandler.LastErrNo, "ReloadData", gErrhandler.LastErrMsg
End Function

Private Sub cmdSelect_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectData
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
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
   
   Call initGrid
   Call SetProperty
   Call SetTabindex
   Call InitData
   If Not LoadData Then
      cmdSelect.Enabled = False
      GoTo BEFORE_EXIT
   Else
      If mCArray.ItemCount > 0 Then
         cmdSelect.Enabled = True
      Else
         cmdSelect.Enabled = False
      End If
   End If
   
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

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   If Not mFromMainMenu Then
      Call Openform_Child(frmACCM501, , True)
   End If
   Call DoExit

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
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

   Call SelectData
   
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
