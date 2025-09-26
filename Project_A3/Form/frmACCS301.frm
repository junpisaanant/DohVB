VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS301 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   8400
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15360
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8400
   ScaleWidth      =   15360
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   16
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   2025
         Left            =   150
         TabIndex        =   17
         Top             =   120
         Width           =   11415
         Begin VB.ComboBox cboDocStatus 
            Height          =   315
            Left            =   1215
            Style           =   2  'Dropdown List
            TabIndex        =   27
            Top             =   1530
            Width           =   2775
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9960
            TabIndex        =   10
            Top             =   750
            Width           =   1335
         End
         Begin VB.ComboBox cboDocType 
            Height          =   315
            ItemData        =   "frmACCS301.frx":0000
            Left            =   1215
            List            =   "frmACCS301.frx":0002
            Style           =   2  'Dropdown List
            TabIndex        =   3
            Top             =   750
            Width           =   2775
         End
         Begin VB.CommandButton cmdCalen 
            Height          =   315
            Left            =   2380
            Picture         =   "frmACCS301.frx":0004
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   1140
            Width           =   375
         End
         Begin VB.CommandButton cmdCalenTo 
            Height          =   315
            Left            =   4840
            Picture         =   "frmACCS301.frx":0704
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   1140
            Width           =   375
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9960
            TabIndex        =   9
            Top             =   345
            Width           =   1335
         End
         Begin VB.CommandButton cmdFind 
            Caption         =   "..."
            Height          =   315
            Left            =   1980
            TabIndex        =   1
            Top             =   330
            Width           =   375
         End
         Begin EMS.SmartTextBox txtDocNo 
            Height          =   315
            Index           =   2
            Left            =   4950
            TabIndex        =   4
            Top             =   750
            Width           =   2895
            _ExtentX        =   5106
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            MaxLength       =   20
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
            Left            =   1215
            TabIndex        =   5
            Top             =   1140
            Width           =   1140
            _ExtentX        =   2011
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
            Left            =   3675
            TabIndex        =   7
            Top             =   1140
            Width           =   1140
            _ExtentX        =   2011
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Left            =   2400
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
            Left            =   1215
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
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -405
            TabIndex        =   26
            Top             =   1590
            Width           =   1500
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ใบสำคัญ"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   -405
            TabIndex        =   22
            Top             =   1170
            Width           =   1500
         End
         Begin VB.Label Label4 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "ถึงวันที่"
            ForeColor       =   &H00000000&
            Height          =   330
            Left            =   2895
            TabIndex        =   21
            Top             =   1170
            Width           =   690
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4200
            TabIndex        =   20
            Top             =   810
            Width           =   615
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใบสำคัญ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   810
            Width           =   975
         End
         Begin VB.Label lblOrg 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "หน่วยงาน"
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   375
            TabIndex        =   18
            Top             =   390
            Width           =   720
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3645
         Left            =   120
         TabIndex        =   23
         Top             =   2220
         Width           =   11400
         _ExtentX        =   20108
         _ExtentY        =   6429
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
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmACCS301.frx":0E04
         FormatStyle(2)  =   "frmACCS301.frx":0F60
         FormatStyle(3)  =   "frmACCS301.frx":1010
         FormatStyle(4)  =   "frmACCS301.frx":10C4
         FormatStyle(5)  =   "frmACCS301.frx":119C
         FormatStyle(6)  =   "frmACCS301.frx":1254
         ImageCount      =   0
         PrinterProperties=   "frmACCS301.frx":1334
      End
      Begin VB.Frame fraReceive 
         BackColor       =   &H00FFFFFF&
         Caption         =   "บันทึกรับใบสำคัญ"
         Height          =   825
         Left            =   150
         TabIndex        =   24
         Top             =   5880
         Width           =   11415
         Begin VB.CommandButton cmdInsVoucherList 
            Caption         =   "บันทึกรับใบสำคัญ"
            Height          =   375
            Left            =   5220
            TabIndex        =   13
            Top             =   240
            Width           =   2235
         End
         Begin VB.CommandButton cmdCalenSave 
            Height          =   315
            Left            =   2780
            Picture         =   "frmACCS301.frx":150C
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   300
            Width           =   375
         End
         Begin VB.CommandButton cmdOpenfrm302 
            Caption         =   "บันทึกรับใบสำคัญและบันทึกข้อมูลการขอเบิกเงิน"
            Height          =   375
            Left            =   7680
            TabIndex        =   14
            Top             =   240
            Width           =   3555
         End
         Begin MSMask.MaskEdBox mskDateSave 
            Height          =   315
            Left            =   1605
            TabIndex        =   11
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
         Begin VB.Label lblDateSave 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับใบสำคัญ "
            ForeColor       =   &H00FF0000&
            Height          =   330
            Left            =   60
            TabIndex        =   25
            Top             =   330
            Width           =   1470
         End
      End
      Begin VB.Frame fraCancel 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   825
         Left            =   150
         TabIndex        =   28
         Top             =   5880
         Width           =   11415
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ส่งคืน"
            Height          =   375
            Left            =   9000
            TabIndex        =   29
            Top             =   240
            Width           =   2235
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   15
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS301"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS301"
Private Const SCREEN_ID As String = "ACCS301"
Private Const TITLE_NAME As String = "บันทึกรับเอกสารใบสำคัญ"
Private CountAct As Long

Public Event UnloadForm()

Private Enum COL
   DOC_TYPE_DESC = 0
   DISP_DOC_NO
   doc_date
   PAYEE1
   detail
   C_DEBIT_AMT
   TOTAL_AMT
   PAYEE2
   REF_ID
   DOC_TYPE
   VL_ID
   doc_no
   C_DEBIT_ID
   C_PAY_PERIOD_NO
   C_DEBIT_DATE
   C_REF_DOC_NO
   count
End Enum

Enum DOC_STATUS
   STATUS_N = 0
   STATUS_Y
End Enum

Private mDOC_TYPE As String
Private mDOC_NO As String
Private mFROM_DOC_DATE As String
Private mTO_DOC_DATE As String
Private lstIndex As Long

Private mClsOrg As clsOrg

Private mDOC_RECEIVE_DATE As String

Private sCode As String
Private sPayee As String

Private out_ORG_ID As String
Private out_VL_ID As String

Private tmpGridRow As Long
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private engine As String
Private blnEOF As Boolean
Private mFlagForWarning As Boolean
Private mDocNo As String
Private mDocId As String

Public Property Let P_FLAG_FOR_WARNING(value As Boolean)
   mFlagForWarning = value
End Property

Public Property Let P_DOC_NO(value As String)
   mDocNo = value
End Property

Public Property Let P_DOC_ID(value As String)
   mDocId = value
End Property

Private Sub cboDocStatus_Change()
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cboDocStatus_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearGrid

   If cboDocStatus.listindex = DOC_STATUS.STATUS_N Then
      fraReceive.Visible = True
      fraCancel.Visible = False
   Else
      fraReceive.Visible = False
      fraCancel.Visible = True
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboDocStatus_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If

End Sub

Private Sub cboDocType_click()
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
   Call gErrhandler.LogError(MODULE_NAME, "cboDocType_click")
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

   If Not DeleteVoucherList Then GoTo BEFORE_EXIT
   
   If Not LoadData(False) Then
      Call ClearData
      Call ClearSaveReceiveDoc
      cmdInsVoucherList.Enabled = False
      cmdOpenfrm302.Enabled = False
   Else
      mLock.UnlockUI
      mCGridEX.Grid.SetFocus
      Call ClearData
      Call ActivateSaveReceiveDoc
      lstIndex = cboDocType.listindex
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

Private Sub cmdInsVoucherList_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   
   If Not Validate_Date(mskDateSave.Text, True, , lblDateSave.Caption) Then
      mLock.UnlockUI
      mskDateSave.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   If Not Validate_Date_FromTo(mCArray(grdData.row, COL.doc_date), mskDateSave.Text, "วันที่เอกสาร", "วันที่บันทึกรับใบสำคัญ", True) Then
      mLock.UnlockUI
      If mskDateSave.Enabled Then mskDateSave.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not InsertData Then GoTo BEFORE_EXIT
   mskDateSave.Text = gConstMskDate
   tmpGridRow = grdData.row
   mCArray.Remove grdData.row
   mCGridEX.Rebind
   If grdData.rowCount > 0 Then
      grdData.row = tmpGridRow - 1
   Else
      Call ClearData
      Call ClearSaveReceiveDoc
      cmdInsVoucherList.Enabled = False
      cmdOpenfrm302.Enabled = False
   End If
   
   If Not LoadData(False) Then
      Call ClearData
      Call ClearSaveReceiveDoc
      cmdInsVoucherList.Enabled = False
      cmdOpenfrm302.Enabled = False
   Else
      mLock.UnlockUI
      mCGridEX.Grid.SetFocus
      Call ClearData
      Call ActivateSaveReceiveDoc
      lstIndex = cboDocType.listindex
   End If
   
BEFORE_EXIT:
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdInsVoucherList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOpenfrm302_Click()
On Error GoTo ErrHandle
Dim frm As frmACCS302
   If Not mLock.LockUI Then
      Exit Sub
   End If

Set frm = New frmACCS302

   
   If Not Validate_Date(mskDateSave.Text, True, , lblDateSave.Caption) Then
      mLock.UnlockUI
      mskDateSave.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_FromTo(mCArray(grdData.row, COL.doc_date), mskDateSave.Text, "วันที่เอกสาร", "วันที่บันทึกรับใบสำคัญ", True) Then
      mLock.UnlockUI
      If mskDateSave.Enabled Then mskDateSave.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not InsertData Then
      GoTo BEFORE_EXIT
   End If

   If mCArray.ItemCount > 0 Then
      frm.P_REFNO = mCArray(grdData.row, COL.doc_no)
      frm.P_SRH_REFNO = mCArray(grdData.row, COL.C_REF_DOC_NO)
      frm.P_REFTYPE = DocToRefType(mCArray(grdData.row, COL.DOC_TYPE))
      frm.P_REFID = mCArray(grdData.row, COL.REF_ID)
      frm.P_VLID = out_VL_ID
      frm.P_DOCDATE = DateDMY2YMD(mskDateSave.Text)
      frm.P_301_FLAG = "301"
   End If
   
   If Not LoadData(False) Then
      Call ClearData
      Call ClearSaveReceiveDoc
      cmdInsVoucherList.Enabled = False
      cmdOpenfrm302.Enabled = False
   Else
      mLock.UnlockUI
      mCGridEX.Grid.SetFocus
      Call ClearData
      Call ActivateSaveReceiveDoc
      lstIndex = cboDocType.listindex
   End If
   
   Call Openform_Child(frm, frmMain.hwnd, True)
   
'   mskDateSave.Text = gConstMskDate
'   tmpGridRow = grdData.row
'   mCArray.Remove grdData.row
'   mCGridEX.Rebind
'   If grdData.Rowcount > 0 Then
'      grdData.row = tmpGridRow - 1
'   Else
'      Call ClearData
'      Call ClearSaveReceiveDoc
'      cmdInsVoucherList.Enabled = False
'      cmdOpenfrm302.Enabled = False
'   End If
   
BEFORE_EXIT:
   Set frm = Nothing
   mLock.UnlockUI
   Exit Sub
ErrHandle:
   mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOpenfrm302_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCalento_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(1))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(1).Enabled Then mskDate(1).SetFocus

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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateLoadData Then
      Call ClearGrid
      GoTo BEFORE_EXIT:
   End If
   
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
   cmdInsVoucherList.tag = "RECEIVE"
   cmdOpenfrm302.tag = "RECEIVE_REQUEST"
   cmdCancel.tag = "CANCEL"
   
   mClsOrg.ORG_ID = gUser.ORG_ID
   Call InitForm_Style(Me, True, True)
   Call initGrid

   cmdCalen.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalenTo.Picture = LoadResPicture("CALENDAR", 0)
   cmdCalenSave.Picture = LoadResPicture("CALENDAR", 0)
   
   If mFlagForWarning Then
      txtDocNo(2).Text = mDocNo
      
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
Private Sub cmdCalen_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClickCalendar(mskDate(0))
   If Not mLock Is Nothing Then mLock.UnlockUI
   If mskDate(0).Enabled Then mskDate(0).SetFocus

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
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใบสำคัญ", 30, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่", 35, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 20, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้เบิก", 50, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายละเอียด", 40, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 25, jgexAlignRight)
      
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)

   Call mCArray.Init(COL.count)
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

Dim sPayPeriodNo As String

   LoadData = False
   If mCArray.ItemCount > 0 Then mCArray.Clear

   'get data
   
   If Not cboDocType.listindex = 0 Then
      mDOC_TYPE = cboDocType.listindex
   Else
      mDOC_TYPE = ""
   End If
   
   If Not Trim$(txtDocNo(2).Text) = "" Then mDOC_NO = txtDocNo(2).Text
   
   mFROM_DOC_DATE = DateDMY2YMD(mskDate(0).Text)
   mTO_DOC_DATE = DateDMY2YMD(mskDate(1).Text)
   
   'ID for insert
   out_ORG_ID = mClsOrg.ORG_ID 'mORG_ID
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", mClsOrg.ORG_ID) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", mDOC_TYPE) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", mDOC_NO) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_ID", mDocId) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "FROM_DOC_DATE", mFROM_DOC_DATE) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TO_DOC_DATE", mTO_DOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", gUser.ORG_CENTER) Then: GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_ORG_ID", gUser.ORG_ID) Then: GoTo BEFORE_EXIT

   If cboDocStatus.listindex = DOC_STATUS.STATUS_N Then
      If Not CallService(gSaSc, "A3_LstForVoucherList", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   Else
      If Not CallService(gSaSc, "A3_LstForCancelVoucherList", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   End If

   sData = gSaSc.SASDGetValue(rcode, "RET_CODE")

   If Not SASDShow_Return_Get(gSaSc, rcode, , , isShowMsg) Then: GoTo BEFORE_EXIT
   
   sData = gSaSc.SASDGetValue(rcode, "ROW_COUNT")
   rowCount = val(sData)

   Set cls = New clsPipeData

   If Not cls.Init(gSaSc, ColumnPipe, rowCount, COL.count, rcode) Then GoTo BEFORE_EXIT

   ReDim pData(COL.count - 1) As String

   ReDim out_DOC_TYPE(rowCount) As String
   ReDim out_REF_ID(rowCount) As String
   ReDim out_Doc_no(rowCount) As String
   
   Call cls.SetValue(COL.DOC_TYPE, "DOC_TYPE")
   Call cls.SetValue(COL.doc_no, "DOC_NO")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.PAYEE1, "REQ_NAME1")
   Call cls.SetValue(COL.PAYEE2, "REQ_NAME2")
   Call cls.SetValue(COL.detail, "DETAIL")
   Call cls.SetValue(COL.TOTAL_AMT, "TOTAL_AMT")
   Call cls.SetValue(COL.REF_ID, "REF_ID")
   
   Call cls.SetValue(COL.C_DEBIT_AMT, "DEBIT_AMT")
   Call cls.SetValue(COL.C_DEBIT_DATE, "DEBIT_DATE")
   Call cls.SetValue(COL.C_DEBIT_ID, "DEBIT_ID")
   Call cls.SetValue(COL.C_PAY_PERIOD_NO, "PAY_PERIOD_NO")
   Call cls.SetValue(COL.C_REF_DOC_NO, "REF_DOC_NO")
   
   If cboDocStatus.listindex = DOC_STATUS.STATUS_Y Then
      Call cls.SetValue(COL.VL_ID, "VL_ID")
   End If

   For i = 0 To rowCount - 1
      pData(COL.DOC_TYPE) = cls.GetValue(COL.DOC_TYPE)
      pData(COL.DOC_TYPE_DESC) = GetDocType(pData(COL.DOC_TYPE))
      
      pData(COL.C_PAY_PERIOD_NO) = cls.GetValue(COL.C_PAY_PERIOD_NO)
      pData(COL.doc_no) = cls.GetValue(COL.doc_no)
      
      pData(COL.DISP_DOC_NO) = FormatDocNoWithPayPeriodNo(pData(COL.doc_no), pData(COL.C_PAY_PERIOD_NO))
      
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.PAYEE1) = cls.GetValue(COL.PAYEE2)
      If pData(COL.PAYEE1) <> "" Then
         sPayee = cls.GetValue(COL.PAYEE1) & ", " & pData(COL.PAYEE1)
      Else
         sPayee = cls.GetValue(COL.PAYEE1)
      End If
      pData(COL.PAYEE1) = sPayee
      pData(COL.detail) = cls.GetValue(COL.detail)
      pData(COL.TOTAL_AMT) = Format_Number(cls.GetValue(COL.TOTAL_AMT))
      pData(COL.REF_ID) = cls.GetValue(COL.REF_ID)
      If cboDocStatus.listindex = DOC_STATUS.STATUS_Y Then
         pData(COL.VL_ID) = cls.GetValue(COL.VL_ID)
      End If
      
      pData(COL.C_DEBIT_AMT) = Format_Number(cls.GetValue(COL.C_DEBIT_AMT))
      pData(COL.C_DEBIT_DATE) = cls.GetValue(COL.C_DEBIT_DATE)
      pData(COL.C_DEBIT_ID) = cls.GetValue(COL.C_DEBIT_ID)
      pData(COL.C_REF_DOC_NO) = cls.GetValue(COL.C_REF_DOC_NO)
      
      mCArray.Add pData
   Next i

   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Set cls = Nothing
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS301 = Nothing
   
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
      If Not obj Is cboDocStatus Then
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
   cboDocType.listindex = 0
   cboDocStatus.listindex = 0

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
     
   If Len(Trim$(txtDocNo(2).Text)) > 20 Then
      Call GetResMsg(0, GetMsg(Invalid_Data), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtDocNo(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo_Ex(mskDate(0), mskDate(1), "วันที่ใบสำคัญ (จาก)", "วันที่ใบสำคัญ (ถึง) ", False, False, False, enErrType) Then
      mLock.UnlockUI
      Select Case enErrType
         Case ERR_TYPE_FROM
            If mskDate(0).Enabled And mskDate(0).Visible Then
               mskDate(0).SetFocus
            End If
         Case ERR_TYPE_TO
            If mskDate(1).Enabled And mskDate(1).Visible Then
               mskDate(1).SetFocus
            End If
      End Select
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

   cboDocType.AddItem ("")
   cboDocType.AddItem ("ใบสั่งซื้อ/ใบสั่งจ้าง")
   cboDocType.AddItem ("ใบสำคัญจ่าย")
   cboDocType.AddItem ("บันทึกขอถอนคืนเงิน")
   
   cboDocType.listindex = 0

   cboDocStatus.AddItem ("ยังไม่บันทึกรับ")
   cboDocStatus.AddItem ("บันทึกรับแล้วยังไม่ทำฎีกา")
   cboDocStatus.listindex = DOC_STATUS.STATUS_N

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "initData")
   Err.Raise gErrhandler.LastErrNo, "initData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearData()
On Error GoTo ErrHandle

   If Not mDOC_TYPE = "" Then mDOC_TYPE = ""
   If Not mDOC_NO = "" Then mDOC_NO = ""
   If Not mFROM_DOC_DATE = "" Then mFROM_DOC_DATE = ""
   If Not mTO_DOC_DATE = "" Then mTO_DOC_DATE = ""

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
   gRow = grdData.row
   
   If Trim$(mDOC_RECEIVE_DATE) = "" Then GoTo BEFORE_EXIT
     
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", mCArray(grdData.row, COL.DOC_TYPE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_ID", mCArray(grdData.row, COL.REF_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_RECEIVE_DATE", mDOC_RECEIVE_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(mCArray(grdData.row, COL.doc_date))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", mCArray(grdData.row, COL.C_REF_DOC_NO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "DEBIT_ID", mCArray(gRow, COL.C_DEBIT_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_PERIOD_NO", mCArray(gRow, COL.C_PAY_PERIOD_NO)) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_InsVoucherList", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   out_VL_ID = gSaSc.SASDGetValue(rcode, "VL_ID")
   InsertData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function

Private Function DeleteVoucherList() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim pCode As String
Dim pMsg As String

   DeleteVoucherList = False
     
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "VL_ID", mCArray(grdData.row, COL.VL_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PAY_PERIOD_NO", mCArray(grdData.row, COL.C_PAY_PERIOD_NO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_TYPE", mCArray(grdData.row, COL.DOC_TYPE)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_ID", mCArray(grdData.row, COL.REF_ID)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_DATE", DateDMY2YMD(mCArray(grdData.row, COL.doc_date))) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REF_DOC_NO", mCArray(grdData.row, COL.C_REF_DOC_NO)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "A3_DelVoucherList", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeleteVoucherList = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteVoucherList")
   Err.Raise gErrhandler.LastErrNo, "DeleteVoucherList", gErrhandler.LastErrMsg
End Function

Private Function GetDocType(ty As String) As String
On Error GoTo ErrHandle
Dim ReturnType As String
   Select Case (ty)
          Case "1"
               ReturnType = "ใบสำคัญจ่าย"
          Case "5"
               ReturnType = "บันทึกขอถอนคืนเงินฯ"
          Case Else
               ReturnType = "ใบสั่งซื้อ/ใบสั่งจ้าง"
   End Select
   GetDocType = ReturnType
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetDocType")
   Err.Raise gErrhandler.LastErrNo, "GetDocType", gErrhandler.LastErrMsg
End Function

Private Function DocToRefType(Dtype As String) As String
On Error GoTo ErrHandle
Dim Rtype As String
   'แปลงเลข Doc_type เพื่อไปใช้ใน Form302
   Select Case Dtype
          Case "1"
               Rtype = "4" '4 = a1_pv
          Case "2"
               Rtype = "1" '1 = a1_f128
          Case "3"
               Rtype = "2" '2 = e6_f128
          Case "4"
               Rtype = "3" '3 = e10_f128
          Case "6"
               Rtype = "6" '3 = e11_f128_1
          Case Else
               Rtype = "5" '5 = a2_withdraw
   End Select
   DocToRefType = Rtype
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DocToRefType")
   Err.Raise gErrhandler.LastErrNo, "DocToRefType", gErrhandler.LastErrMsg
End Function

Private Sub grdData_SelectionChange()
On Error GoTo ErrHandle
   
   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If
   
   If gUser.ORG_CENTER = gOrgCenter.Org_Center_Y_Code And mCArray(grdData.row, COL.DOC_TYPE) = "5" Then ' บันทึกขอถอนเงินคืน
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
   
   Call SetHighLightMaskEdBox(mskDate(index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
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

   cmdOpenfrm302.Enabled = False
   cmdInsVoucherList.Enabled = False
   cmdCancel.Enabled = False
   mskDateSave.Enabled = False
   cmdCalenSave.Enabled = False
   mskDateSave.Text = gConstMskDate
   out_ORG_ID = ""

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearSaveReceiveDoc")
   Err.Raise gErrhandler.LastErrNo, "ClearSaveReceiveDoc", gErrhandler.LastErrMsg
End Sub

Private Sub ActivateSaveReceiveDoc()
On Error GoTo ErrHandle

   cmdOpenfrm302.Enabled = cBoolTag(cmdOpenfrm302.tag)
   cmdInsVoucherList.Enabled = cBoolTag(cmdInsVoucherList.tag)
   cmdCancel.Enabled = cBoolTag(cmdCancel.tag)
   mskDateSave.Enabled = True
   cmdCalenSave.Enabled = True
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
   Call gErrhandler.LogError(MODULE_NAME, "ActivateSaveReceiveDoc")
   Err.Raise gErrhandler.LastErrNo, "ActivateSaveReceiveDoc", gErrhandler.LastErrMsg
End Sub

Private Sub txtDocNo_Change(index As Integer)
On Error GoTo ErrHandle

   Call ClearGrid
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDocNo_GotFocus(index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDocNo(index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDocNo_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

