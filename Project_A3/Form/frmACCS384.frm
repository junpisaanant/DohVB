VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS384 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียดการลงบัญชี"
      Height          =   375
      Left            =   30
      TabIndex        =   26
      Top             =   6740
      Width           =   1905
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   12
      Top             =   -90
      Width           =   11715
      Begin VB.Frame fraReceive 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกรับเช็คเงินคืน"
         Height          =   1305
         Left            =   150
         TabIndex        =   17
         Top             =   5310
         Width           =   11415
         Begin VB.CommandButton cmdRVCheque 
            Caption         =   "บันทึกรับเช็คเงินคืน"
            Height          =   375
            Left            =   5280
            TabIndex        =   9
            Top             =   800
            Width           =   2235
         End
         Begin VB.CommandButton cmdCalenSave 
            Height          =   315
            Left            =   2895
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   300
            Width           =   375
         End
         Begin VB.CommandButton cmdOpenfrm306 
            Caption         =   "บันทึกรับเช็คเงินคืนและจัดทำเช็คเพื่อจ่าย"
            Height          =   375
            Left            =   7680
            TabIndex        =   10
            Top             =   800
            Width           =   3555
         End
         Begin MSMask.MaskEdBox mskDateSave 
            Height          =   315
            Left            =   1725
            TabIndex        =   6
            Top             =   300
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.ComboSelect cboReceiveName 
            Height          =   315
            Left            =   5445
            TabIndex        =   8
            Top             =   300
            Width           =   4035
            _ExtentX        =   7117
            _ExtentY        =   556
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   222
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            RoleName        =   "ชื่อผู้จัดทำ"
         End
         Begin VB.Label lblReceiveName 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อผู้บันทึก"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4590
            TabIndex        =   23
            Top             =   360
            Width           =   735
         End
         Begin VB.Label lblDateSave 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ได้รับเงินคืน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   240
            TabIndex        =   18
            Top             =   330
            Width           =   1365
         End
      End
      Begin VB.Frame fraCancel 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   825
         Left            =   150
         TabIndex        =   21
         Top             =   5310
         Width           =   11415
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ยกเลิกบันทึกรับเช็ค"
            Height          =   375
            Left            =   9000
            TabIndex        =   22
            Top             =   120
            Width           =   2235
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1665
         Left            =   150
         TabIndex        =   13
         Top             =   120
         Width           =   11415
         Begin VB.ComboBox cboRecStatus 
            Height          =   315
            Left            =   1815
            Style           =   2  'Dropdown List
            TabIndex        =   20
            Top             =   1120
            Width           =   3855
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   5
            Top             =   750
            Width           =   1335
         End
         Begin VB.ComboBox cboRevenueType 
            Height          =   315
            Left            =   4560
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   750
            Width           =   3855
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   4
            Top             =   345
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   2580
            TabIndex        =   1
            Top             =   330
            Width           =   375
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   3000
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   345
            Width           =   5430
            _ExtentX        =   9578
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin MSMask.MaskEdBox mskOrgId 
            Height          =   315
            Left            =   1815
            TabIndex        =   0
            Top             =   345
            Width           =   720
            _ExtentX        =   1270
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtYear 
            Height          =   315
            Left            =   1815
            TabIndex        =   24
            Top             =   750
            Width           =   585
            _ExtentX        =   1032
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   16777215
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
         Begin VB.Label lblYear 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "ปีงบประมาณ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   840
            TabIndex        =   25
            Top             =   810
            Width           =   870
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   795
            TabIndex        =   19
            Top             =   1180
            Width           =   900
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ประเภทรายรับที่ขอถอนคืน"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2520
            TabIndex        =   15
            Top             =   810
            Width           =   1935
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   975
            TabIndex        =   14
            Top             =   390
            Width           =   720
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3405
         Left            =   150
         TabIndex        =   16
         Top             =   1860
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   6006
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
         FormatStyle(1)  =   "frmACCS384.frx":0000
         FormatStyle(2)  =   "frmACCS384.frx":015C
         FormatStyle(3)  =   "frmACCS384.frx":020C
         FormatStyle(4)  =   "frmACCS384.frx":02C0
         FormatStyle(5)  =   "frmACCS384.frx":0398
         FormatStyle(6)  =   "frmACCS384.frx":0450
         FormatStyle(7)  =   "frmACCS384.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS384.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   11
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS384"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS384"
Private Const SCREEN_ID As String = "ACCS384"
Private Const TITLE_NAME As String = "บันทึกรับเงินคืน (จากการขอถอนคืน)"
Private CountAct As Long

Public Event UnloadForm()

Private Enum COL
    D_RECEIVE_ID = 0
    D_CHEQUE_ID
    D_CHEQUE_DATE
    D_CHEQUE_NO
    D_WD_DOC_NO
    D_DOC_NO
    D_REVENUE_TYPE
    D_CHEQUE_AMT
    D_RECEIVE_STATUS
    D_COUNT
End Enum

Private Enum COL_JR
   C_JR_BUDGET_YEAR
   C_JR_JR_FLAG
   C_JR_JOURNAL_DESC
   C_JR_EF_TYPE
   C_JR_ACC_ID
   C_JR_ACC_CODE
   C_JR_ACC_NAME
   C_JR_JR_AMT
   C_JR_COUNT
End Enum

Enum RECEIVE_STATUS
   STATUS_N = 0
   STATUS_Y
End Enum

Private Enum COL_REVENUE_TYPE
   C_REVENUE_TYPE_ID
   C_REVENUE_TYPE_NAME
   C_COUNT
End Enum

Private mRECEIVE_STATUS As String
Private lstIndex As Long

Private mClsOrg As clsOrg

Private mDOC_RECEIVE_DATE As String

Private sCode As String
Private sPayee As String

Private out_ORG_ID As String

Private tmpGridRow As Long
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mCArray_Rev As CgrdArray
Private mCArrayJournal As CgrdArray

Private mClsJournal As clsAccJournal

Private engine As String
Private blnEOF As Boolean
Private mFlagForWarning As Boolean
Private mDocId As String

Public Property Let P_FLAG_FOR_WARNING(value As Boolean)
   mFlagForWarning = value
End Property

Public Property Let P_DOC_ID(value As String)
   mDocId = value
End Property

Private Sub cboRecStatus_Change()
On Error GoTo ErrHandle

   Call ClearGrid
  
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRecStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cboRecStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearGrid

   If cboRecStatus.listindex = RECEIVE_STATUS.STATUS_N Then
      fraReceive.Visible = True
      fraCancel.Visible = False
   Else
      fraReceive.Visible = False
      fraCancel.Visible = True
   End If

      cmdDetail.Visible = False
      cmdDetail.Enabled = False
 
  
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRecStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cboRevenueType_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call ClearGrid

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboRevenueType_click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not DelReceiveCheque Then GoTo BEFORE_EXIT
   
   If Not LoadData(False) Then
      Call ClearData
      Call ClearSaveReceiveDoc
      cmdRVCheque.Enabled = False
      cmdOpenfrm306.Enabled = False
   Else
      mLock.UnlockUI
      mCGridEX.Grid.SetFocus
      Call ClearData
      Call ActivateSaveReceiveDoc
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Call ClearField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDetail_Click()
On Error GoTo ErrHandle
Dim frm2 As frmJournalTracking
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set frm2 = New frmJournalTracking
  If Not frm2.SelectCancel Then
      
         frm2.P_ORG_ID = gUser.ORG_ID
         frm2.P_ORG_CENTER = gUser.ORG_CENTER
         frm2.P_DOC_TYPE = "A109"
         frm2.P_DOC_ID = mCArray(grdData.Row, COL.D_RECEIVE_ID)
         frm2.P_SERVICE_OPTION = "T"
         frm2.P_APP_CODE = "A3"
         Load frm2
         Call Openform_Child(frm2, frmMain.hwnd, True)
   End If
 
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDetailAccount_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

   Call DoExit
   
   If mFlagForWarning Then
      RaiseEvent UnloadForm
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdFind_Click()
On Error GoTo ErrHandle
      
      Call OnCmdOrgClick(mskOrgId, txtOrgName, mClsOrg)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdFind_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdRVCheque_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Date(mskDateSave.Text, True, , lblDateSave.Caption) Then
        mLock.UnlockUI
        mskDateSave.SetFocus
        GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(cboReceiveName.Text, "ชื่อผู้บันทึก", 1, 100, True, True) Then
        mLock.UnlockUI
        If cboReceiveName.Enabled Then cboReceiveName.SetFocus
        GoTo BEFORE_EXIT
   End If

      If Not LookUpAccJournal Then
         GoTo BEFORE_EXIT
      End If
      
       If Not InsertData Then GoTo BEFORE_EXIT
       mskDateSave.Text = gConstMskDate
       tmpGridRow = grdData.Row
       mCArray.Remove grdData.Row
       mCGridEX.Rebind
       If grdData.rowCount > 0 Then
          grdData.Row = tmpGridRow - 1
       Else
          Call ClearData
          Call ClearSaveReceiveDoc
          cmdRVCheque.Enabled = False
          cmdOpenfrm306.Enabled = False
       End If
    
       If Not LoadData(False) Then
          Call ClearData
          Call ClearSaveReceiveDoc
          cmdRVCheque.Enabled = False
          cmdOpenfrm306.Enabled = False
       Else
          mLock.UnlockUI
          mCGridEX.Grid.SetFocus
          Call ClearData
          Call ActivateSaveReceiveDoc
       End If

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRVCheque_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOpenfrm306_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS306
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCS306


   If Not Validate_Date(mskDateSave.Text, True, , lblDateSave.Caption) Then
      mLock.UnlockUI
      mskDateSave.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Lengh(cboReceiveName.Text, "ชื่อผู้บันทึก", 1, 100, True, True) Then
        mLock.UnlockUI
        If cboReceiveName.Enabled Then cboReceiveName.SetFocus
        GoTo BEFORE_EXIT
   End If

    If Not LookUpAccJournal Then
        GoTo BEFORE_EXIT
    End If
      
   If Not InsertData Then
      GoTo BEFORE_EXIT
   End If

   If mCArray.ItemCount > 0 Then
      frm.P_ACCS384_RECEIVE_ID = mCArray(grdData.Row, COL.D_RECEIVE_ID)
      frm.P_FLAG_ACCS384 = True
   End If

   If Not LoadData(False) Then
      Call ClearData
      Call ClearSaveReceiveDoc
      cmdRVCheque.Enabled = False
      cmdOpenfrm306.Enabled = False
   Else
      mLock.UnlockUI
      mCGridEX.Grid.SetFocus
      Call ClearData
      Call ActivateSaveReceiveDoc
   End If

   Call Openform_Child(frm, frmMain.hwnd, True)

BEFORE_EXIT:
   Set frm = Nothing
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOpenfrm306_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateLoadData Then
      Call ClearGrid
      GoTo BEFORE_EXIT:
   End If
   
   mDocId = ""
   If Not LoadData() Then
      Call ClearData
      Call ClearSaveReceiveDoc
   
   Else
      mLock.UnlockUI
      mCGridEX.Grid.SetFocus
      Call ClearData
   End If

BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   Set mClsOrg = New clsOrg
   
   Me.tag = SCREEN_ID
   
   cmdSearch.tag = "SEARCH"
   cmdRVCheque.tag = "RECEIVE"
   cmdOpenfrm306.tag = "RECEIVE_CHEQUE"
   cmdCancel.tag = "CANCEL"
   
   mClsOrg.ORG_ID = gUser.ORG_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid
   
   cmdDetail.Visible = False
   cmdDetail.Enabled = False
 

   cmdCalenSave.Picture = LoadResPicture("CALENDAR", 0)
   cboReceiveName.Clone = gCboOfficer
   cboReceiveName.LockLevel = cbsOffice
   
   If mFlagForWarning Then
      If Not LoadData() Then
         Call ClearData
         Call ClearSaveReceiveDoc
      Else
         Call ClearData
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

Private Sub cmdCalenSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDateSave)
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDateSave.Enabled Then mskDateSave.SetFocus

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCalen_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
m_TotalWidth = 20

   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ReceiveId", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ChequeId", 0, jgexAlignCenter, , , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เช็ค", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่เช็คเงินคืน", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เอกสารขอถอนคืนเลขที่", 40, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่หนังสือขอถอนคืน", 40, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ประเภทรายรับ", 60, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงินที่ได้รับคืน", 40, jgexAlignRight)
      
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 250)

   Call mCArray.Init(COL.D_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   'set width
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True

   Call InitData
   Call ClearSaveReceiveDoc
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Function LoadData(Optional ByVal isShowMsg As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim rowCount As Long
Dim sData As String
Dim pData() As String
Dim i As Long
Dim pCode As String
Dim pMsg As String
Dim cls As clsPipeData

Dim sREVENUE_TYPE_ID As String

   LoadData = False
   If mCArray.ItemCount > 0 Then mCArray.Clear
  
   If cboRecStatus.listindex = 1 Then
      mRECEIVE_STATUS = "Y"
   Else
      mRECEIVE_STATUS = "N"
   End If
   
   If cboRevenueType.Text <> "" Then
    sREVENUE_TYPE_ID = mCArray_Rev(cboRevenueType.listindex, COL_REVENUE_TYPE.C_REVENUE_TYPE_ID)
   Else
    sREVENUE_TYPE_ID = ""
   End If
   
   out_ORG_ID = mClsOrg.ORG_ID
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_STATUS", mRECEIVE_STATUS) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", txtYear.Text) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REVENUE_TYPE_ID", sREVENUE_TYPE_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_ID", mDocId) Then: GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_LstForReceive", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg) Then: GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   rowCount = val(sData)

   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, columnpipe, rowCount, COL.D_COUNT, rcode) Then GoTo BEFORE_EXIT

   ReDim pData(COL.D_COUNT - 1) As String

   
   Call cls.SetValue(COL.D_RECEIVE_ID, "RECEIVE_ID")
   Call cls.SetValue(COL.D_CHEQUE_ID, "CHEQUE_ID")
   Call cls.SetValue(COL.D_CHEQUE_DATE, "CHEQUE_DATE")
   Call cls.SetValue(COL.D_CHEQUE_NO, "CHEQUE_NO")
   Call cls.SetValue(COL.D_WD_DOC_NO, "WD_DOC_NO")
   Call cls.SetValue(COL.D_DOC_NO, "DOC_NO")
   Call cls.SetValue(COL.D_REVENUE_TYPE, "REVENUE_TYPE")
   Call cls.SetValue(COL.D_CHEQUE_AMT, "CHEQUE_AMT")
   Call cls.SetValue(COL.D_RECEIVE_STATUS, "RECEIVE_STATUS")
   
   For i = 0 To rowCount - 1
      pData(COL.D_RECEIVE_ID) = cls.GetValue(COL.D_RECEIVE_ID)
      pData(COL.D_CHEQUE_ID) = cls.GetValue(COL.D_CHEQUE_ID)
      pData(COL.D_CHEQUE_DATE) = ThaiDate(cls.GetValue(COL.D_CHEQUE_DATE))
      pData(COL.D_CHEQUE_NO) = cls.GetValue(COL.D_CHEQUE_NO)
      pData(COL.D_WD_DOC_NO) = cls.GetValue(COL.D_WD_DOC_NO)
      pData(COL.D_DOC_NO) = cls.GetValue(COL.D_DOC_NO)
      pData(COL.D_REVENUE_TYPE) = cls.GetValue(COL.D_REVENUE_TYPE)
      pData(COL.D_CHEQUE_AMT) = Format_Number(cls.GetValue(COL.D_CHEQUE_AMT))
      pData(COL.D_RECEIVE_STATUS) = cls.GetValue(COL.D_RECEIVE_STATUS)
      
      mCArray.Add pData
   Next i

   LoadData = True
   
BEFORE_EXIT:
   mCGridEX.Rebind
    If cboRecStatus.listindex = 1 And mCArray.ItemCount > 0 Then
      cmdDetail.Visible = True
      cmdDetail.Enabled = True
   Else
      cmdDetail.Visible = False
      cmdDetail.Enabled = False
   End If
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function ListForJournal() As Boolean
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
   Dim strReceiveDate As String
   
   ListForJournal = False
   
   strServiceName = "A3_LstReceiveJournal"
   
   Set mCArrayJournal = New CgrdArray
   mCArrayJournal.Init (COL_JR.C_JR_COUNT)
   mCArrayJournal.Clear

   lngSin = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strReceiveDate = DateDMY2YMD(mskDateSave.Text)
   
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_ID", mCArray(grdData.Row, COL.D_RECEIVE_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, lngSin, "RECEIVE_DATE", strReceiveDate) Then GoTo BEFORE_EXIT
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then GoTo BEFORE_EXIT
    
   If Not SASDShow_Return_Get(gSaSc, lngSout, lngRetCode, strRetMsg, True) Then GoTo BEFORE_EXIT

   lngRowCount = val(SASDGetValue(gSaSc, lngSout, "ROW_COUNT"))
   lngColCount = val(SASDGetValue(gSaSc, lngSout, "COL_COUNT"))
   ReDim strData(COL_JR.C_JR_COUNT) As String
   Set cls = New clsPipeData
   
   With cls
      If Not .Init(gSaSc, columnpipe, lngRowCount, COL_JR.C_JR_COUNT, lngSout) Then
         GoTo BEFORE_EXIT
      End If
      
      Call .SetValue(COL_JR.C_JR_BUDGET_YEAR, "BUDGET_YEAR")
      Call .SetValue(COL_JR.C_JR_JR_FLAG, "JR_FLAG")
      Call .SetValue(COL_JR.C_JR_JOURNAL_DESC, "JOURNAL_DESC")
      Call .SetValue(COL_JR.C_JR_EF_TYPE, "EF_TYPE")
      Call .SetValue(COL_JR.C_JR_ACC_ID, "ACC_ID")
      Call .SetValue(COL_JR.C_JR_ACC_CODE, "ACC_CODE")
      Call .SetValue(COL_JR.C_JR_ACC_NAME, "ACC_NAME")
      Call .SetValue(COL_JR.C_JR_JR_AMT, "JR_AMT")
      
      For i = 1 To lngRowCount
         strData(COL_JR.C_JR_BUDGET_YEAR) = .GetValue(COL_JR.C_JR_BUDGET_YEAR)
         strData(COL_JR.C_JR_JR_FLAG) = .GetValue(COL_JR.C_JR_JR_FLAG)
         strData(COL_JR.C_JR_JOURNAL_DESC) = .GetValue(COL_JR.C_JR_JOURNAL_DESC)
         strData(COL_JR.C_JR_EF_TYPE) = .GetValue(COL_JR.C_JR_EF_TYPE)
         strData(COL_JR.C_JR_ACC_ID) = .GetValue(COL_JR.C_JR_ACC_ID)
         strData(COL_JR.C_JR_ACC_CODE) = .GetValue(COL_JR.C_JR_ACC_CODE)
         strData(COL_JR.C_JR_ACC_CODE) = .GetValue(COL_JR.C_JR_ACC_CODE)
         strData(COL_JR.C_JR_ACC_NAME) = .GetValue(COL_JR.C_JR_ACC_NAME)
         strData(COL_JR.C_JR_JR_AMT) = .GetValue(COL_JR.C_JR_JR_AMT)
         
         If Not mCArrayJournal.Add(strData) Then
            GoTo BEFORE_EXIT
         End If
      Next i
   End With
   
   ListForJournal = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListChequeForJournal")
   Err.Raise gErrhandler.LastErrNo, "ListChequeForJournal", gErrhandler.LastErrMsg
End Function

Private Function LookUpAccJournal(Optional ByVal pInvertFlag As Boolean = False) As Boolean
On Error GoTo ErrHandle
   
   LookUpAccJournal = False
   
   Dim i As Integer
   Dim strBudgetYear As String
   Dim strOrgID As String
   Dim strJournalDate As String
   Dim strJournalDesc As String
   Dim strEfType As String
   Dim strJrFlag As String
   Dim strJrAmt As String
   Dim strAccID As String
   Dim strTmpEfType As String
   
   If Not ListForJournal() Then
      GoTo BEFORE_EXIT
   End If
   
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize
   
   For i = 1 To mCArrayJournal.ItemCount
      strBudgetYear = mCArrayJournal(i, COL_JR.C_JR_BUDGET_YEAR)
      strOrgID = mClsOrg.ORG_ID
      strJournalDate = DateDMY2YMD(mskDateSave.Text)
      strJournalDesc = mCArrayJournal(i, COL_JR.C_JR_JOURNAL_DESC)
      strEfType = mCArrayJournal(i, COL_JR.C_JR_EF_TYPE)
      strJrFlag = mCArrayJournal(i, COL_JR.C_JR_JR_FLAG)
      strJrAmt = mCArrayJournal(i, COL_JR.C_JR_JR_AMT)
      strAccID = mCArrayJournal(i, COL_JR.C_JR_ACC_ID)
      
      If strEfType <> strTmpEfType Then
         Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, strEfType)
      End If
      
      Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, strAccID, "", "", "")
      strTmpEfType = strEfType
   Next i
   
   If Not mClsJournal.ShowLookUpAccJR Then
      GoTo BEFORE_EXIT
   End If
   
   LookUpAccJournal = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LookUpAccJournal")
   Err.Raise gErrhandler.LastErrNo, "LookUpAccJournal", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   'Set mCArray_Rev = Nothing
   Set frmACCS384 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle

Dim obj As control
   If gUser.ORG_CENTER = "Y" Then
         mskOrgId.Text = gConstOrgAddressFormat
   End If
            
   For Each obj In Me
      If Not obj Is cboRecStatus Then
         If Not ((obj Is txtOrgName Or obj Is mskOrgId) And gUser.ORG_CENTER = "N") Then
            Call ClearControlData(obj)
         End If
      End If
   Next obj
   
   Call ClearGrid
   Call ClearData
   Call ClearSaveReceiveDoc
   mLock.UnlockUI
   If gUser.ORG_CENTER = "Y" Then mskOrgId.SetFocus
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Function ValidateLoadData() As Boolean
On Error GoTo ErrHandle

   Dim enErrType As Enum_ErrorType

   ValidateLoadData = False
   
   If Not AccValidate_Org_Ex(mskOrgId, txtOrgName, lblOrg.Caption, True, mClsOrg) Then
      mLock.UnlockUI
      If mskOrgId.Enabled And mskOrgId.Visible Then
         mskOrgId.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
       
    If Not AccValidate_BudgetYear(txtYear.Text, , False) Then
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then
         txtYear.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
     
   ValidateLoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateLoadData")
   Err.Raise gErrhandler.LastErrNo, "ValidateLoadData", gErrhandler.LastErrMsg
End Function

Private Sub InitData()
On Error GoTo ErrHandle

   mskOrgId.Text = Format_Org(gUser.ORG_FULLCODE, True)
   txtOrgName.Text = gUser.ORG_NAME
   
   If Not GetOrg_Acc(mClsOrg, mskOrgId) Then Exit Sub
   
   If gUser.ORG_CENTER = "N" Then
      mskOrgId.Enabled = False
      cmdFind.Enabled = False
   End If

   cboRecStatus.AddItem ("ยังไม่บันทึกรับ")
   cboRecStatus.AddItem ("บันทึกรับแล้วแต่ยังไม่มีการจัดทำเช็คเพื่อจ่าย")
   cboRecStatus.listindex = RECEIVE_STATUS.STATUS_N

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   Err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Function GetCboRevenueType() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim rowCount As Long
   Dim pData(COL_REVENUE_TYPE.C_COUNT) As String
   Dim i As Long
   Dim cls As clsPipeData

   Dim sSRH_OPTION As String
   Dim sORG_ID As String
   Dim sBUDGET_YEAR As String
   Dim sSEND_FLAG As String

   GetCboRevenueType = False

   Set mCArray_Rev = New CgrdArray
   Call mCArray_Rev.Init(COL_REVENUE_TYPE.C_COUNT)

   sSRH_OPTION = "5"
   sORG_ID = gUser.ORG_ID
   sBUDGET_YEAR = txtYear.Text
   sSEND_FLAG = "Y"

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "SRH_OPTION", sSRH_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SEND_FLAG", sSEND_FLAG) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", sORG_ID) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A2_LstRevenueTypeForRcp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, row_count))

   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, columnpipe, rowCount, COL_REVENUE_TYPE.C_COUNT, rcode) Then
      GoTo BEFORE_EXIT
   End If

   Call cls.SetValue(COL_REVENUE_TYPE.C_REVENUE_TYPE_ID, "REVENUE_TYPE_ID")
   Call cls.SetValue(COL_REVENUE_TYPE.C_REVENUE_TYPE_NAME, "REVENUE_TYPE_NAME")

   cboRevenueType.Clear
   cboRevenueType.AddItem ""

   For i = 1 To rowCount
      pData(COL_REVENUE_TYPE.C_REVENUE_TYPE_ID) = cls.GetValue(COL_REVENUE_TYPE.C_REVENUE_TYPE_ID)
      pData(COL_REVENUE_TYPE.C_REVENUE_TYPE_NAME) = cls.GetValue(COL_REVENUE_TYPE.C_REVENUE_TYPE_NAME)

      cboRevenueType.AddItem pData(COL_REVENUE_TYPE.C_REVENUE_TYPE_NAME)
      mCArray_Rev.Add pData
   Next i

   GetCboRevenueType = True

BEFORE_EXIT:
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetCboRevenueType")
   Err.Raise gErrhandler.LastErrNo, "GetCboRevenueType", gErrhandler.LastErrMsg
End Function

Private Sub ClearData()
On Error GoTo ErrHandle

   If Not mRECEIVE_STATUS = "" Then mRECEIVE_STATUS = ""
   If Not mDocId = "" Then mDocId = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Function InsertData() As Boolean
    On Error GoTo ErrHandle
    Dim pSASD As Long
    Dim rcode As Long
    Dim pCode As String
    Dim pMsg As String
    Dim gRow As Integer
    
   InsertData = False

              
   mDOC_RECEIVE_DATE = DateDMY2YMD(mskDateSave.Text)
   gRow = grdData.Row

   If Trim$(mDOC_RECEIVE_DATE) = "" Then GoTo BEFORE_EXIT

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

    If Not mClsJournal.AddVar_InsAcc(pSASD) Then
       GoTo BEFORE_EXIT
    End If
    
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_ID", mCArray(grdData.Row, COL.D_RECEIVE_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_DATE", mDOC_RECEIVE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RECEIVER_NAME", cboReceiveName.Text) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_InsReceiveCheque", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function DelReceiveCheque() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As String
Dim pMsg As String

   DelReceiveCheque = False

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   If Not SASDAddVar(gSaSc, pSASD, "RECEIVE_ID", mCArray(grdData.Row, COL.D_RECEIVE_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_DelReceiveCheque", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

   DelReceiveCheque = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DelReceiveCheque")
   Err.Raise gErrhandler.LastErrNo, "DelReceiveCheque", gErrhandler.LastErrMsg
End Function

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData.Row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If mCArray(grdData.Row, COL.D_RECEIVE_STATUS) = "N" And gUser.ORG_ID = mClsOrg.ORG_ID Then
      Call ActivateSaveReceiveDoc
   ElseIf gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code And gUser.ORG_ID <> mClsOrg.ORG_ID Then
      Call ClearSaveReceiveDoc
   Else
      Call ActivateSaveReceiveDoc
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_SelectionChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateSave_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDateSave)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateSave_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskOrgId)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgId_KeyDown(KeyCode As Integer, Shift As Integer)
 On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
 
   If KeyCode = 13 Then
      If mskOrgId.Text = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgId, , lblOrg.Caption) Then mLock.UnlockUI: mskOrgId.SetFocus: GoTo BEFORE_EXIT
      If Not GetOrg_Acc(mClsOrg, mskOrgId) Then Call ClearData: GoTo BEFORE_EXIT
      mskOrgId.Text = mClsOrg.ORG_FULLCODE
      txtOrgName.Text = mClsOrg.ORG_NAME
   Else
      Call ClearGrid
      mskOrgId.tag = ""
      txtOrgName.Text = ""
      Call ClearSaveReceiveDoc
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgId_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle
      
   If mCArray.ItemCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call ClearSaveReceiveDoc

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub

Private Sub ClearSaveReceiveDoc()
On Error GoTo ErrHandle

   cmdOpenfrm306.Enabled = False
   cmdRVCheque.Enabled = False
   cmdCancel.Enabled = False
   mskDateSave.Enabled = False
   cmdCalenSave.Enabled = False
   cboReceiveName.Enabled = False
   mskDateSave.Text = gConstMskDate
   cboReceiveName.Text = ""
   out_ORG_ID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSaveReceiveDoc")
   Err.Raise gErrhandler.LastErrNo, "ClearSaveReceiveDoc", gErrhandler.LastErrMsg
End Sub

Private Sub ActivateSaveReceiveDoc()
On Error GoTo ErrHandle

   cmdOpenfrm306.Enabled = cBoolTag(cmdOpenfrm306.tag)
   cmdRVCheque.Enabled = cBoolTag(cmdRVCheque.tag)
   cmdCancel.Enabled = cBoolTag(cmdCancel.tag)
   mskDateSave.Enabled = True
   cmdCalenSave.Enabled = True
   cboReceiveName.Enabled = True
   mskDateSave.Text = gConstMskDate
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ActivateSaveReceiveDoc")
   Err.Raise gErrhandler.LastErrNo, "ActivateSaveReceiveDoc", gErrhandler.LastErrMsg
End Sub

Private Sub ActivateSaveCancel()
On Error GoTo ErrHandle

   cmdCancel.Enabled = cBoolTag(cmdCancel.tag)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ActivateSaveCancel")
   Err.Raise gErrhandler.LastErrNo, "ActivateSaveCancel", gErrhandler.LastErrMsg
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearGrid
   cboRevenueType.Clear
   
   If Len(txtYear.Text) <> 4 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not GetCboRevenueType Then
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
