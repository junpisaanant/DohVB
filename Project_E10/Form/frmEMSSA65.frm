VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSA65 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   9345
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   14145
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   9345
   ScaleWidth      =   14145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   360
      Left            =   10335
      TabIndex        =   6
      Top             =   6630
      Width           =   1365
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00E8EFE0&
      Height          =   6555
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   11700
      Begin GridEX20.GridEX grdData 
         Height          =   5775
         Left            =   90
         TabIndex        =   2
         Top             =   675
         Width           =   11505
         _ExtentX        =   20294
         _ExtentY        =   10186
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmEMSSA65.frx":0000
         Column(2)       =   "frmEMSSA65.frx":00C8
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSSA65.frx":016C
         FormatStyle(2)  =   "frmEMSSA65.frx":02C8
         FormatStyle(3)  =   "frmEMSSA65.frx":0378
         FormatStyle(4)  =   "frmEMSSA65.frx":042C
         FormatStyle(5)  =   "frmEMSSA65.frx":0504
         FormatStyle(6)  =   "frmEMSSA65.frx":05BC
         ImageCount      =   0
         PrinterProperties=   "frmEMSSA65.frx":069C
      End
      Begin EMS.SmartTextBox txtOrgCode 
         Height          =   315
         Left            =   1620
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   270
         Width           =   585
         _ExtentX        =   1032
         _ExtentY        =   556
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Left            =   2280
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   270
         Width           =   3585
         _ExtentX        =   6324
         _ExtentY        =   556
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
      Begin VB.Label lblOrg 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล"
         Height          =   195
         Left            =   240
         TabIndex        =   5
         Top             =   270
         Width           =   1260
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   360
      Left            =   0
      TabIndex        =   0
      Top             =   6630
      Width           =   1365
   End
End
Attribute VB_Name = "frmEMSSA65"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSSA65"
Private Const SCREEN_ID As String = "EMSSA65"
Private Const TITLE_NAME As String = "รายการงานค้างดำเนินการ "

Private iMode As Enum_ScrMode
Private mSrhOrgVal As String
Private mBlnAdjSrhOrg As Boolean

Private Enum GCOL
   C_ORDER_NO = 0
   C_WARN_DESC
   C_ORG_NAME
   C_WARN_DOC_DESC
   C_WARN_DOC_NO
   C_WARN_DOC_DATE
   C_WARN_TYPE
   C_DOC_ORG_ID
   C_WARN_ID
   C_BUDGET_YEAR
   C_COUNT
End Enum

Private Enum enum_WarningType
   F101_TO_F122 = 1
   F101_TO_F128
   OFFICE_MAT_ADJUST
End Enum

Private mCArray As CgrdArray
Private mCGridEx As CGridEX
Private mLngSOut As Long
Private mLngSIn As Long
Private bFormMainMenu As Boolean

Public Event UnloadForm()

Private frmGoto As Form

Private WithEvents frmF128 As frmEMSSA14
Attribute frmF128.VB_VarHelpID = -1
Private WithEvents frmF122 As frmEMSSA20
Attribute frmF122.VB_VarHelpID = -1
Private WithEvents frmAdjust As frmEMSSA19
Attribute frmAdjust.VB_VarHelpID = -1

Public Property Let P_SASD_OUT(pVal As Long)
   mLngSOut = pVal
End Property

Public Property Let P_SASD_IN(pVal As Long)
   mLngSIn = pVal
End Property

Public Property Let P_FORM_MAIN_MENU(pVal As Boolean)
   bFormMainMenu = pVal
End Property

Public Property Let P_SRH_ORG(val As String)
   mSrhOrgVal = val
End Property

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray

   Call Grid_Init_Default(grdData, True, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "การดำเนินการ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อหน่วยงาน หรือ ผู้แจ้ง", 6, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทเอกสาร", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เอกสาร", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "WARN_TYPE", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "DOC_ORG_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "WARN_ID", 1, jgexAlignLeft, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "BUDGET_YEAR", 1, jgexAlignLeft, , , False)
   
   
   m_TotalWidth = 29
   
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, GRID_ROW_HEADER_WIDTH)
   Call mCArray.init(GCOL.C_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True
   
   With grdData.Columns
      .Item(1).Width = 795
      .Item(2).Width = 3585
      .Item(3).Width = 2895
      .Item(4).Width = 1215
      .Item(5).Width = 1380
      .Item(6).Width = 1335
      .Item(7).Width = 390
      .Item(8).Width = 390
      .Item(9).Width = 390
      .Item(10).Width = 390
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer

   Call SetSmartTextBoxProperty(txtOrgCode, i, True)
   Call SetSmartTextBoxProperty(txtOrgName, i, True)
   Call SetCtrlProperty(grdData, i)
   Call SetCtrlProperty(cmdChoose, i)
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(ScrMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Select Case ScrMode
      Case Initial
         grdData.Enabled = False
         cmdChoose.Enabled = False
      Case Ready
         grdData.Enabled = True
         cmdChoose.Enabled = True
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
Dim StillHasWarning As Boolean

   If Not bFormMainMenu Then
      Load frmEMSMA01
      Call Openform_Child(frmEMSMA01, frmMain.hwnd, True)
   End If
   
   Unload Me
   RaiseEvent UnloadForm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectData()
On Error GoTo ErrHandle
Dim GridRow As Integer
Dim WarningType As String
Dim WarningDocNO As String
Dim WarningID As String
Dim WarningBudgetYear As String
Dim WarningOrgID As String
Dim reqType As String
Dim cOrg As clsOrg

   GridRow = grdData.row
   
   If GridRow <= 0 And GridRow > mCArray.ItemCount Then GoTo BEFORE_EXIT
   
   WarningBudgetYear = mCArray(GridRow, GCOL.C_BUDGET_YEAR)
   WarningDocNO = mCArray(GridRow, GCOL.C_WARN_DOC_NO)
   WarningType = mCArray(GridRow, GCOL.C_WARN_TYPE)
   WarningID = mCArray(GridRow, GCOL.C_WARN_ID)
   WarningOrgID = mCArray(GridRow, GCOL.C_DOC_ORG_ID)
   
   Select Case WarningType
      Case F101_TO_F128
         If Not CheckScreenPermission(FORM_MENU_TAB0_CODE, F128_OBJ_CODE) Then
            GoTo BEFORE_EXIT
         End If

         If Not CheckScreenPermission(F128_OBJ_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If

         Set frmF128 = New frmEMSSA14
         Set frmGoto = frmF128
               
         Load frmGoto

         frmGoto.P_F101_ID = WarningID
        
         If Not frmGoto.GetF101 Then
            Set frmGoto = Nothing
            Set frmF128 = Nothing
            GoTo BEFORE_EXIT
         End If
         frmGoto.P_FLAG = True
      
      Case F101_TO_F122
         If Not CheckScreenPermission(FORM_MENU_TAB0_CODE, F122_OBJ_CODE) Then
            GoTo BEFORE_EXIT
         End If
         
         If Not CheckScreenPermission(F122_OBJ_CODE, SERVICE_CODE_ADD, "เพิ่ม") Then
            GoTo BEFORE_EXIT
         End If
         
         Set frmF122 = New frmEMSSA20
         Set frmGoto = frmF122
         
         Load frmGoto
         
         If Not frmGoto.SetDataFromWarning(WarningID, WarningDocNO) Then
            GoTo BEFORE_EXIT
         End If
         
      Case OFFICE_MAT_ADJUST
         If Not CheckScreenPermission(FORM_MENU_TAB0_CODE, ADJ_OBJ_CODE) Then
            GoTo BEFORE_EXIT
         End If

         Set frmAdjust = New frmEMSSA19
         Set frmGoto = frmAdjust

         frmGoto.P_ADJ_ID = WarningID
         frmGoto.P_ADJ_ORG_ID = WarningOrgID
         frmGoto.P_FLAG = True
         
         Load frmGoto
         If Not frmGoto.GetData(True) Then
            Set frmGoto = Nothing
            Set frmAdjust = Nothing
            GoTo BEFORE_EXIT
         End If
         
         Call frmGoto.SetModeAfterGetData
         
   End Select

   Call Openform_Child(frmGoto, frmMain.hwnd, True)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectData")
   Err.Raise gErrhandler.LastErrNo, "SelectData", gErrhandler.LastErrMsg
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

Private Sub cmdChoose_Click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cmdChoose_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadDataIntoGrid(ByRef lngSin As Long, ByRef lngSout As Long) As Boolean
On Error GoTo ErrHandle
Dim Rowcount As Long
Dim i As Long
Dim cls As clsPipeData

   mCArray.Clear
   mCGridEx.Rebind

   Rowcount = val(SASDGetValue(gSaSc, lngSout, row_count))
   ReDim pData(GCOL.C_COUNT) As String
   
   Set cls = New clsPipeData
   
   With cls
   
      Call .init(gSaSc, ColumnPipe, Rowcount, GCOL.C_COUNT, lngSout)
   
      Call .SetValue(GCOL.C_WARN_DESC, "WARN_DESC")
      Call .SetValue(GCOL.C_ORG_NAME, "ORG_NAME")
      Call .SetValue(GCOL.C_WARN_DOC_DESC, "WARN_DOC_DESC")
      Call .SetValue(GCOL.C_WARN_DOC_NO, "WARN_DOC_NO")
      Call .SetValue(GCOL.C_WARN_DOC_DATE, "WARN_DOC_DATE")
      Call .SetValue(GCOL.C_WARN_TYPE, "WARN_TYPE")
      Call .SetValue(GCOL.C_DOC_ORG_ID, "DOC_ORG_ID")
      Call .SetValue(GCOL.C_WARN_ID, "WARN_ID")
      Call .SetValue(GCOL.C_BUDGET_YEAR, "BUDGET_YEAR")
      
      For i = 0 To Rowcount - 1
         pData(GCOL.C_ORDER_NO) = str(i + 1)
         pData(GCOL.C_WARN_DESC) = .GetValue(GCOL.C_WARN_DESC)
         pData(GCOL.C_ORG_NAME) = .GetValue(GCOL.C_ORG_NAME)
         pData(GCOL.C_WARN_DOC_DESC) = .GetValue(GCOL.C_WARN_DOC_DESC)
         pData(GCOL.C_WARN_DOC_NO) = .GetValue(GCOL.C_WARN_DOC_NO)
         pData(GCOL.C_WARN_DOC_DATE) = ThaiDate(.GetValue(GCOL.C_WARN_DOC_DATE))
         pData(GCOL.C_WARN_TYPE) = .GetValue(GCOL.C_WARN_TYPE)
         pData(GCOL.C_DOC_ORG_ID) = .GetValue(GCOL.C_DOC_ORG_ID)
         pData(GCOL.C_WARN_ID) = .GetValue(GCOL.C_WARN_ID)
         pData(GCOL.C_BUDGET_YEAR) = .GetValue(GCOL.C_BUDGET_YEAR)

         mCArray.Add pData
               
      Next i

   End With
   
   mCGridEx.Rebind

   LoadDataIntoGrid = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataIntoGrid")
   Err.Raise gErrhandler.LastErrNo, "LoadDataIntoGrid", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   mLock.init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call InitCtrlProperty

   Dim sSrhOrg As String
   
   mBlnAdjSrhOrg = CheckHavePermission(ADJ_OBJ_CODE, ADJ_SERVICE_CODE_SEARCH_ORG)
   If mBlnAdjSrhOrg Then
      sSrhOrg = "Y"
   Else
      sSrhOrg = "N"
   End If
   
   txtOrgCode.Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName.Text = gUser.Org_Name

   iMode = Initial
   Call SetLocalMode(iMode)

   If mLngSOut = 0 Then 'Not Load Yet
      If Not E10_LoadWarningData(sSrhOrg, mLngSIn, mLngSOut) Then GoTo BEFORE_EXIT
   End If
   
   If Not LoadDataIntoGrid(mLngSIn, mLngSOut) Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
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

   Set mCArray = Nothing
   Set mCGridEx = Nothing
   Set frmGoto = Nothing

   If Not frmF128 Is Nothing Then Set frmF128 = Nothing
   If Not frmAdjust Is Nothing Then Set frmAdjust = Nothing

   Set mLock = Nothing
   Set frmEMSSA65 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearResult()
On Error GoTo ErrHandle

   iMode = Initial
   Call SetLocalMode(iMode)

   mCArray.Clear
   mCGridEx.Rebind
   Dim sSrhOrg As String
   
   If mBlnAdjSrhOrg Then
      sSrhOrg = "Y"
   Else
      sSrhOrg = "N"
   End If

   Set frmGoto = Nothing
   If Not E10_LoadWarningData(sSrhOrg, mLngSIn, mLngSOut) Then GoTo BEFORE_EXIT
   If Not LoadDataIntoGrid(mLngSIn, mLngSOut) Then GoTo BEFORE_EXIT
   
   iMode = Ready
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearResult")
   Err.Raise gErrhandler.LastErrNo, "ClearResult", gErrhandler.LastErrMsg
End Sub

Private Sub frmF128_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ClearResult
   Set frmF128 = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmF128_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmF122_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   ClearResult
   Set frmF122 = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmF122_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub frmAdjust_UnloadForm()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   ClearResult
   Set frmAdjust = Nothing

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "frmAdjust_UnloadForm")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


