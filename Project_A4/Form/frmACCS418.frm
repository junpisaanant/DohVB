VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS418 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7605
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12090
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7605
   ScaleWidth      =   12090
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   1400
      TabIndex        =   25
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdSavedoc 
      Caption         =   "บันทึกบัญชี"
      Height          =   375
      Left            =   5480
      TabIndex        =   24
      Top             =   6660
      Width           =   1455
   End
   Begin VB.CommandButton cmdCancelSavedoc 
      Caption         =   "ยกเลิกบันทึกบัญชี"
      Height          =   375
      Left            =   6990
      TabIndex        =   23
      Top             =   6660
      Width           =   1665
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   2760
      TabIndex        =   21
      Top             =   6660
      Width           =   1300
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   6700
      Left            =   0
      TabIndex        =   2
      Top             =   -90
      Width           =   11715
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   5805
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   210
         Width           =   375
      End
      Begin VB.CommandButton cmdSum 
         Caption         =   "สรุปยอดบัญชี"
         Height          =   375
         Left            =   10230
         TabIndex        =   15
         Top             =   180
         Width           =   1335
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   460
         Left            =   30
         TabIndex        =   6
         Top             =   6120
         Width           =   11535
         Begin EMS.SmartTextBox txtUpdatedate 
            Height          =   315
            Left            =   9330
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   80
            Width           =   2115
            _ExtentX        =   3731
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6330
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   80
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3420
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   80
            Width           =   1965
            _ExtentX        =   3466
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   570
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   80
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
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
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   60
            TabIndex        =   14
            Top             =   140
            Width           =   435
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2640
            TabIndex        =   13
            Top             =   140
            Width           =   645
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8340
            TabIndex        =   12
            Top             =   140
            Width           =   885
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5520
            TabIndex        =   11
            Top             =   140
            Width           =   675
         End
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   4620
         TabIndex        =   3
         Top             =   210
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtStatusDoc 
         Height          =   315
         Left            =   7980
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   210
         Width           =   1935
         _ExtentX        =   3413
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
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2640
         TabIndex        =   5
         Top             =   210
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         InputStyle      =   1
         MaxLength       =   4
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
      Begin GridEX20.GridEX grdData 
         Height          =   5445
         Left            =   150
         TabIndex        =   17
         Top             =   640
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   9604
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
         FormatStyle(1)  =   "frmACCS418.frx":0000
         FormatStyle(2)  =   "frmACCS418.frx":015C
         FormatStyle(3)  =   "frmACCS418.frx":020C
         FormatStyle(4)  =   "frmACCS418.frx":02C0
         FormatStyle(5)  =   "frmACCS418.frx":0398
         FormatStyle(6)  =   "frmACCS418.frx":0450
         FormatStyle(7)  =   "frmACCS418.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS418.frx":0550
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ปีงบประมาณ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   1665
         TabIndex        =   20
         Top             =   270
         Width           =   870
      End
      Begin VB.Label Label12 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ลงบัญชี"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Left            =   3735
         TabIndex        =   19
         Top             =   270
         Width           =   825
      End
      Begin VB.Label Label10 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "สถานะ"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7440
         TabIndex        =   18
         Top             =   270
         Width           =   465
      End
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   30
      TabIndex        =   1
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   0
      Top             =   6660
      Width           =   1300
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   22
      Top             =   6660
      Width           =   1300
   End
End
Attribute VB_Name = "frmACCS418"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmACCS418"
Private Const SCREEN_ID As String = "ACCS418"
Private Const efType As String = "EF18"
Private Const TITLE_NAME = " สรุปบัญชีวัสดุคงเหลือประจำปี(อะไหล่)"
Private CountAct As Long
Private mClsJournal As clsAccJournal
Private iMode As Enum_ScrMode
Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private mDoc_id As String
Private mDoc_no As String
Private mConfirm As String
Private lookup As Integer

Private Const HAVE_YESNO_QUESTION = False

Private Const STAT_O = "สรุปบัญชี"
Private Const STAT_C = "ลงบัญชี"

Private Enum col
   C_ACC_NAME
   C_ACC_CODE
   C_DR_AMT
   C_CR_AMT
   C_JOURNAL_DESCRIPTION
   C_ACC_ID
   C_CREATE_USER
   C_UPDATE_USER
   C_CREATE_DATETIME
   C_UPDATE_DATETIME
   C_STATUS
   C_JR_FLAG
   C_COUNT
End Enum

Private mService_option As String
Private mTitle_name As String
Private mScreen_ID As String


Public Property Let p_Title_name(val As String)
   mTitle_name = val
End Property

Public Property Let p_Screen_ID(val As String)
   mScreen_ID = val
End Property

Public Property Let P_Service_Option(val As String)
   mService_option = val
End Property

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle

   iMode = Add

   Call ClearAll
   If grdData.rowCount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   Call SetLocalMode(iMode)
   Call setHeader(True)

   txtYear.SetFocus
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDate(Index))
   
   mLock.UnlockUI
   If mskDate(Index).Enabled Then
      mskDate(Index).SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If MsgBox(GetMsg(Delete_Data_Confirm, mTitle_name), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   If Not DeletePostAcc Then
      GoTo BEFORE_EXIT
   End If

   Call ClearAll
   Call ClearGrid
   
   iMode = Initial
   Call SetMode(Me, iMode)
   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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

Private Sub cmdSavedoc_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   sRow = grdData.row

'===============================

'   Dim sDetail As String
'   sDetail = " บันทึกข้อมูลบัญชีในเดือน " & cboMonth.Text & " ปีงบประมาณ " & txtYear.Text
'   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
'===============================

      If Not LookUpAccJournal Then
         GoTo BEFORE_EXIT
      End If
      
'===============================
' บันทึกบัญชี
  If Not PostAcc Then GoTo BEFORE_EXIT
  If Not LoadData Then GoTo BEFORE_EXIT
'===============================
   
   iMode = Ready
   Call SetLocalMode(iMode)
   
'===============================
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSavedoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Dim frm As frmACCS418s

   Set frm = New frmACCS418s
   frm.P_Service_Option = mService_option
   frm.show vbModal

   If Not frm.P_SELECTED Then
      GoTo BEFORE_EXIT
   End If

   mDoc_id = frm.P_POSTACC_ID

   If Not LoadData Then
      Call ClearAll
      If grdData.rowCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      iMode = Initial
      Call SetLocalMode(iMode)
      GoTo BEFORE_EXIT
   End If

   txtYear.Text = frm.P_BUDGET_YEAR
   mskDate(0).Text = frm.P_POSTDATE



   iMode = Ready
   Call SetLocalMode(iMode)
   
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


Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   frmMain.lblScreenName.Caption = mTitle_name
   frmMain.cStatusBar1.FormNo = mScreen_ID
  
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
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray

   Me.tag = SCREEN_ID
   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdSum.tag = "SUMMARY"
   cmdSavedoc.tag = "POST_AC"
   cmdCancelSavedoc.tag = "CANCEL_POST_AC"
   cmdSearch.tag = "SEARCH"
   
   iMode = Initial

   
   Call InitForm_Style(Me, True, True)
   Call InitGrid
   Call SetTabIndex
   Call setHeader(False)
   Call SetLocalMode(iMode)

   
   txtYear.Enabled = False
   mskDate(0).Enabled = False
   txtStatusDoc.Enabled = False
   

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

Private Sub DoExit()
On Error GoTo ErrHandle
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, True, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัญชี", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Dr.", 6, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Cr.", 6, jgexAlignRight)

   
   m_TotalWidth = 31
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.init(col.C_COUNT)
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
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData
   Dim Olddesc As String
   Dim oldJrFlag As String
   Dim totDr As Double
   Dim drAmt As String
   
   Olddesc = ""

   LoadData = False

   mCArray.Clear


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_YEARLY_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_GetPostAccYearly", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   rowCount = val(SASDGetValue(gSaSc, rcode, "ROW_COUNT"))

   ReDim pData(col.C_COUNT) As String
   Set cls = New clsPipeData
   Call cls.init(gSaSc, ColumnPipe, rowCount, col.C_COUNT, rcode)
   
   Call cls.SetValue(col.C_JOURNAL_DESCRIPTION, "JOURNAL_DESCRIPTION")
   Call cls.SetValue(col.C_ACC_NAME, "ACC_NAME")
   Call cls.SetValue(col.C_ACC_CODE, "ACC_CODE")
   Call cls.SetValue(col.C_DR_AMT, "DR_AMOUNT")
   Call cls.SetValue(col.C_CR_AMT, "CR_AMOUNT")
   Call cls.SetValue(col.C_ACC_ID, "ACC_ID")
   Call cls.SetValue(col.C_CREATE_USER, "CREATE_USER")
   Call cls.SetValue(col.C_UPDATE_USER, "UPDATE_USER")
   Call cls.SetValue(col.C_CREATE_DATETIME, "CREATE_DATETIME")
   Call cls.SetValue(col.C_UPDATE_DATETIME, "UPDATE_DATETIME")
   Call cls.SetValue(col.C_STATUS, "STATUS")
   Call cls.SetValue(col.C_JR_FLAG, "JR_FLAG")

   totDr = 0
   For i = 0 To rowCount - 1
      pData(col.C_JOURNAL_DESCRIPTION) = cls.GetValue(col.C_JOURNAL_DESCRIPTION)
      
      If Olddesc <> pData(col.C_JOURNAL_DESCRIPTION) Then
            pData(col.C_ACC_NAME) = pData(col.C_JOURNAL_DESCRIPTION)
            pData(col.C_ACC_CODE) = ""
            pData(col.C_DR_AMT) = ""
            pData(col.C_CR_AMT) = ""
            mCArray.Add pData
            Olddesc = pData(col.C_JOURNAL_DESCRIPTION)
            If i <> 0 Then oldJrFlag = ""
      End If
      
      pData(col.C_JOURNAL_DESCRIPTION) = Olddesc
      drAmt = cls.GetValue(col.C_DR_AMT)
      pData(col.C_DR_AMT) = Format_Number(drAmt)
      pData(col.C_CR_AMT) = Format_Number(cls.GetValue(col.C_CR_AMT))
      pData(col.C_JR_FLAG) = cls.GetValue(col.C_JR_FLAG)
      
      totDr = totDr + val(drAmt)
        If (pData(col.C_JR_FLAG) = "D") Then
              If (oldJrFlag <> pData(col.C_JR_FLAG)) Then
                    pData(col.C_ACC_NAME) = "   Dr. " & cls.GetValue(col.C_ACC_NAME)
                    pData(col.C_CR_AMT) = ""
              Else
                    pData(col.C_ACC_NAME) = "         " & cls.GetValue(col.C_ACC_NAME)
                    pData(col.C_CR_AMT) = ""
              End If
              
        ElseIf (pData(col.C_JR_FLAG) = "C") Then
              If (oldJrFlag <> pData(col.C_JR_FLAG)) Then
                    pData(col.C_ACC_NAME) = "      Cr. " & cls.GetValue(col.C_ACC_NAME)
                    pData(col.C_DR_AMT) = ""
              Else
                    pData(col.C_ACC_NAME) = "            " & cls.GetValue(col.C_ACC_NAME)
                    pData(col.C_DR_AMT) = ""
              End If
        End If
      
      pData(col.C_ACC_ID) = cls.GetValue(col.C_ACC_ID)
      pData(col.C_ACC_CODE) = cls.GetValue(col.C_ACC_CODE)
      pData(col.C_CREATE_USER) = cls.GetValue(col.C_CREATE_USER)
      pData(col.C_UPDATE_USER) = cls.GetValue(col.C_UPDATE_USER)
      pData(col.C_CREATE_DATETIME) = cls.GetValue(col.C_CREATE_DATETIME)
      pData(col.C_UPDATE_DATETIME) = cls.GetValue(col.C_UPDATE_DATETIME)
      pData(col.C_STATUS) = cls.GetValue(col.C_STATUS)
      
      oldJrFlag = pData(col.C_JR_FLAG)
      
      mCArray.Add pData
   Next i



   txtCreateUser.Text = mCArray(2, col.C_CREATE_USER)
   txtUpdateUser.Text = mCArray(2, col.C_UPDATE_USER)
   txtCreateDate.Text = ThaiDate(mCArray(2, col.C_CREATE_DATETIME))
   txtUpdateDate.Text = ThaiDate(mCArray(2, col.C_UPDATE_DATETIME))

   mConfirm = mCArray(2, col.C_STATUS)
   If mConfirm = "O" Then
      txtStatusDoc.Text = STAT_O
   ElseIf mConfirm = "C" Then
        If totDr = 0 Then
              txtStatusDoc.Text = "ยืนยันการสรุป"
        Else
             txtStatusDoc.Text = STAT_C
        End If
   End If
   
  If totDr = 0 Then
      cmdSavedoc.Caption = "ยืนยันการสรุป"
      cmdCancelSavedoc.Caption = "ยกเลิกยืนยันการสรุป"
 Else
      cmdSavedoc.Caption = "บันทึกบัญชี"
      cmdCancelSavedoc.Caption = "ยกเลิกบันทึกบัญชี"
 End If
    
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


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS417 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

Call FocusGrid

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   '---------------- COMMAND ---------------
   Select Case Mode
      Case Initial
         cmdAdd.Visible = True
         cmdAdd.Enabled = True
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = True
         cmdSearch.Enabled = True
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdSavedoc.Visible = False
         cmdSavedoc.Enabled = False
         cmdCancelSavedoc.Visible = False
         cmdCancelSavedoc.Enabled = False
         cmdSum.Visible = True
         cmdSum.Enabled = False
         
      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = False
         cmdSearch.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdSavedoc.Visible = False
         cmdSavedoc.Enabled = False
         cmdCancelSavedoc.Visible = False
         cmdCancelSavedoc.Enabled = False
         cmdSum.Visible = True
         cmdSum.Enabled = True


      Case Ready
         cmdAdd.Visible = True
         cmdAdd.Enabled = True
         cmdSearch.Visible = True
         cmdSearch.Enabled = True
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdSum.Visible = True
         cmdSum.Enabled = True
         
         cmdSavedoc.Visible = True
         cmdCancelSavedoc.Visible = True
         cmdDelete.Visible = True

         
         If mConfirm = "C" Then
            cmdDelete.Enabled = False
            cmdSavedoc.Enabled = False
            cmdCancelSavedoc.Enabled = True
            cmdSum.Enabled = False
         End If

         If mConfirm = "O" Then
            cmdDelete.Enabled = True
            cmdSavedoc.Enabled = True
            cmdCancelSavedoc.Enabled = False
            cmdSum.Enabled = True
         End If
   End Select
   
' ---------------- CONTROL ---------------
   Select Case Mode
      Case Initial
         Call setHeader(False)

      Case Add
         Call setHeader(True)


      Case Ready
         Call setHeader(False)

   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Sub setHeader(pFlag As Boolean)
On Error GoTo ErrHandle

   mskDate(0).Enabled = pFlag
   cmdDate(0).Enabled = pFlag
   txtYear.Enabled = pFlag



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setHeader")
   Err.Raise gErrhandler.LastErrNo, "setHeader", gErrhandler.LastErrMsg
End Sub



Private Sub FocusGrid()
On Error GoTo ErrHandle
Dim row As Long
   
   row = grdData.row

   If row <= 0 Then
'      cmdDelete.enabled = False
'      cmdEdit.enabled = False
      GoTo BEFORE_EXIT
'   Else
'      cmdDelete.enabled = cBoolTag(cmdDelete.tag)
'      cmdEdit.enabled = cBoolTag(cmdEdit.tag)
   End If
   

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FocusGrid")
   Err.Raise gErrhandler.LastErrNo, "FocusGrid", gErrhandler.LastErrMsg
End Sub



Private Function SumAcc(Optional ByVal notCheck = False) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim retCode As Long
   Dim msgTh As String
   Dim sData As String
   Dim flag As String
   
   If Not notCheck Then
        flag = "Y"
   Else
        flag = "N"
   End If
   
   Dim i As Long

   Dim sBUDGET_YEAR As String
   Dim sPost_Acc_Date As String
   Dim sROW_COUNT As String

   SumAcc = False

   sBUDGET_YEAR = Trim$(txtYear.Text)
   sPost_Acc_Date = Trim$(mskDate(0).Text)


   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_DATE", DateDMY2YMD(sPost_Acc_Date)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "CHECK_FLAG", flag) Then GoTo BEFORE_EXIT
   If Not modUtil.CallService(gSaSc, "A4_SumPostAccYearly", pSASD, rcode, 2000, Add_Data_Fail) Then GoTo BEFORE_EXIT
   
   Call SASDShow_Return_Insert(gSaSc, rcode, retCode)
   
   'sData = gSaSc.SASDGetValue(rcode, ret_code)
   If retCode <> 0 Then
        If (retCode = RET_INVALID_PRECONDITION) And Not notCheck Then
            msgTh = "จะดำเนินงาน สรุปยอดบัญชี ต่อ"
            If HAVE_YESNO_QUESTION Then
                If MsgBox(GetMsg(Confirmation, msgTh), vbYesNo + vbQuestion + vbDefaultButton2, "สรุปยอดบัญชี") = vbYes Then
                    Call CallSASDFree(gSaSc, pSASD, rcode)
                    If SumAcc(True) Then
                        SumAcc = True
                        Exit Function
                    Else
                        GoTo BEFORE_EXIT
                    End If
                Else
                    GoTo BEFORE_EXIT
                End If
            Else
                'Call MsgBox(msgTh, vbCritical, MSG_TITLE_CRITICAL)
                GoTo BEFORE_EXIT
            End If
        Else
            GoTo BEFORE_EXIT
        End If
   End If
   
   mDoc_id = SASDGetValue(gSaSc, rcode, "POST_ACC_YEARLY_ID")


   SumAcc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SumAcc")
   Err.Raise gErrhandler.LastErrNo, "SumAcc", gErrhandler.LastErrMsg
End Function


Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   cmdSum.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1

   cmdAdd.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdSavedoc.tabIndex = Index
   Index = Index + 1
   cmdCancelSavedoc.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub


Private Sub ClearAll()
On Error GoTo ErrHandle

   Dim obj As control
   
  '===============================
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is CheckBox Then
         obj.value = 1
      End If
      If TypeOf obj Is MaskEdBox Then
         obj.Text = "__/__/____"
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = 0
      End If
   Next obj
  '===============================
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearAll")
   Err.Raise gErrhandler.LastErrNo, "ClearAll", gErrhandler.LastErrMsg
End Sub

Private Function ValidateHead() As Boolean
On Error GoTo ErrHandle

   ValidateHead = False
   
   Dim i As Long

  '===============================

      
'         If Len(txtYear.Text) <> 4 Then
'            If Len(txtYear.Text) = 0 Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            ElseIf Len(txtYear.Text) <> 4 Then
'            Call GetResMsg(0, GetMsg(Invalid_Lenght, "ปีงบประมาณ", "4"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            End If
'            mLock.UnlockUI
'            If txtYear.Enabled Then txtYear.SetFocus
'            GoTo BEFORE_EXIT
'         End If

   If Not AccValidate_BudgetYear(txtYear.Text, "ปีงบประมาณ", True) Then
      mLock.UnlockUI
      If txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If

  '===============================
       
   If Not AccValidate_Date(mskDate(0).Text, "วันที่ลงบัญชี", True, True, True) Then
      mLock.UnlockUI
      mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
'       If mskDate(0).Text = gConstMskDate Then
'            Call GetResMsg(0, GetMsg(Missing_Data, "วันที่ลงบัญชี "), , vbExclamation, MSG_TITLE_EXCLAMATION)
'            mLock.UnlockUI
'            mskDate(0).SetFocus
'            GoTo BEFORE_EXIT
'      End If
'
'      If Not AccValidate_Date(mskDate(0).Text, "วันที่ลงบัญชี ", , True) Then
'         mLock.UnlockUI
'         mskDate(0).SetFocus
'         GoTo BEFORE_EXIT
'      End If
  '===============================


    'Dim m As Integer
'    Dim Y As Integer
'
'    'm = DateTime.month(modDate.Str2Date(mskDate(0).Text))
'    Y = DateTime.year(modDate.Str2Date(mskDate(0).Text)) + 543
'
'    If (Y <> txtYear.Text) Then
'
'        Call GetResMsg(0, GetMsg(Missing_Data, "ปีงบประมาณ ไม่ตรงกับวันที่ลงบัญชี"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'
'        mLock.UnlockUI
'        mskDate(0).SetFocus
'
'        GoTo BEFORE_EXIT
'    End If



   ValidateHead = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateHead")
   Err.Raise gErrhandler.LastErrNo, "ValidateHead", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
  '===============================
   If iMode = Add Then
      Call ClearAll
      If grdData.rowCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
      iMode = Initial
   End If
  '===============================
   Call SetLocalMode(iMode)
   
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

Private Sub cmdSum_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   '===============================
   If Not ValidateHead Then
      GoTo BEFORE_EXIT
   End If
   '===============================
   
   Dim sDetail As String
   If grdData.rowCount > 0 Then
         sDetail = "สรุปยอดบัญชีใหม่"
         If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "สรุปยอดบัญชี") = vbNo Then GoTo BEFORE_EXIT
   Else
         sDetail = " ยืนยันสรุปยอดบัญชีในปีงบประมาณ " & txtYear.Text
         If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, "สรุปยอดบัญชี") = vbNo Then GoTo BEFORE_EXIT
   End If
  
   If Not SumAcc Then
      GoTo BEFORE_EXIT
   End If
 
'===============================
    If Not LoadData Then
    Call ClearAll
      If grdData.rowCount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
    iMode = Initial
    Call SetLocalMode(iMode)
    GoTo BEFORE_EXIT
    End If
    
   iMode = Ready
   Call SetLocalMode(iMode)
'===============================
    
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSum_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancelSavedoc_Click()
On Error GoTo ErrHandle

   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   Dim sRow As String
   sRow = grdData.row
   
   '===============================
   
   Dim sDetail As String
   sDetail = " ยกเลิกบันทึกข้อมูลบัญชีในปีงบประมาณ " & txtYear.Text & " "
   
   If MsgBox(GetMsg(Confirmation, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   
   '===============================
   If Not CancelPost Then GoTo BEFORE_EXIT
   If Not LoadData Then GoTo BEFORE_EXIT

   '===============================
   iMode = Ready
   Call SetLocalMode(iMode)

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancelSavedoc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function PostAcc() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sPost_Acc_Date As String
   Dim sFullname As String
   
   PostAcc = False
   sFullname = gUser.FirstName & " " & gUser.LastName
   sPost_Acc_Date = Trim$(mskDate(0).Text)
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not mClsJournal.AddVar_InsAcc(pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_FULLNAME", sFullname) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_DATE", DateDMY2YMD(sPost_Acc_Date)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_YEARLY_ID", mDoc_id) Then GoTo BEFORE_EXIT
   
   If Not modUtil.CallService(gSaSc, "A4_PostAccYearly", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   PostAcc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "ConfirmDoc")
   Err.Raise gErrhandler.LastErrNo, "ConfirmDoc", gErrhandler.LastErrMsg
End Function


Private Function LookUpAccJournal() As Boolean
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
   
   Set mClsJournal = New clsAccJournal
   Call mClsJournal.Initialize
   
         For i = 1 To mCArray.ItemCount
         
                  strBudgetYear = txtYear.Text
                  strOrgID = gUser.ORG_ID
                  strJournalDate = DateDMY2YMD(mskDate(0).Text)
                  strJournalDesc = mCArray(i, col.C_JOURNAL_DESCRIPTION)
                  strEfType = "EF18"
                  strAccID = mCArray(i, col.C_ACC_ID)
                  
                  If mCArray(i, col.C_DR_AMT) <> "" Then
                        strJrFlag = "D"
                        strJrAmt = CDbl(UnFormat_Number(mCArray(i, col.C_DR_AMT)))
                  ElseIf mCArray(i, col.C_CR_AMT) <> "" Then
                        strJrFlag = "C"
                        strJrAmt = CDbl(UnFormat_Number(mCArray(i, col.C_CR_AMT)))
                  End If

                  If mCArray(i, col.C_JOURNAL_DESCRIPTION) <> mCArray(i, col.C_ACC_NAME) Then
  '===============================
                     Call mClsJournal.AddJrDetail(strJrFlag, strJrAmt, strAccID, "", "", "")
                  Else:
                     Call mClsJournal.AddHeader(strBudgetYear, strOrgID, strJournalDate, strJournalDesc, strEfType)
'===============================
                  End If
                  
                     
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


Private Function CancelPost() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   CancelPost = False
   
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_YEARLY_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mService_option) Then GoTo BEFORE_EXIT
    
   If Not modUtil.CallService(gSaSc, "A4_CancelPostAccYearly", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_None(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   CancelPost = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "CancelPost")
   Err.Raise gErrhandler.LastErrNo, "ConfirmDoc", gErrhandler.LastErrMsg
End Function

Private Sub mskDate_GotFocus(Index As Integer)
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDate(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function DeletePostAcc() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sPost_Acc_Date As String
   Dim sPost_Budget_Year As String
   
   DeletePostAcc = False
   
   sPost_Budget_Year = Trim$(txtYear.Text)
   sPost_Acc_Date = Trim$(mskDate(0).Text)
   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mService_option) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sPost_Budget_Year) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_DATE", DateDMY2YMD(sPost_Acc_Date)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "POST_ACC_YEARLY_ID", mDoc_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.ORG_ID) Then GoTo BEFORE_EXIT
   
   
   If Not modUtil.CallService(gSaSc, "A4_DelPostAccYearly", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   DeletePostAcc = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeletePostAcc")
   Err.Raise gErrhandler.LastErrNo, "DeletePostAcc", gErrhandler.LastErrMsg
End Function

Private Sub ClearGrid()
On Error GoTo ErrHandle
   
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   
   mCArray.Clear
   mCGridEX.Rebind
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   Err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
