VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB31 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.uEMSPrintSearch usrPrint 
      Height          =   495
      Left            =   30
      TabIndex        =   18
      Top             =   6600
      Width           =   9000
      _ExtentX        =   15875
      _ExtentY        =   873
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      Height          =   6585
      Left            =   30
      TabIndex        =   8
      Top             =   -30
      Width           =   11655
      Begin VB.Frame fraInput 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1395
         Left            =   120
         TabIndex        =   13
         Top             =   120
         Width           =   11490
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2160
            TabIndex        =   24
            Top             =   240
            Width           =   375
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   6540
            TabIndex        =   20
            Top             =   240
            Width           =   375
         End
         Begin EMS.ComboSelect cboDocStatus 
            Height          =   315
            Left            =   5775
            TabIndex        =   17
            Top             =   615
            Width           =   2205
            _ExtentX        =   3889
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
         End
         Begin EMS.SmartTextBox txtF409 
            Height          =   315
            Left            =   1395
            TabIndex        =   15
            Top             =   615
            Width           =   2505
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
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
         Begin VB.PictureBox Picture2 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   10
            Top             =   0
            Width           =   0
         End
         Begin VB.PictureBox Picture1 
            Height          =   0
            Left            =   0
            ScaleHeight     =   0
            ScaleWidth      =   0
            TabIndex        =   9
            Top             =   0
            Width           =   0
         End
         Begin VB.CommandButton cmdClear 
            Caption         =   "ล้างเงื่อนไข"
            Height          =   375
            Left            =   9750
            TabIndex        =   5
            Top             =   620
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9750
            TabIndex        =   4
            Top             =   230
            Width           =   1395
         End
         Begin VB.CommandButton cmdDateFr 
            Height          =   315
            Left            =   2475
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   990
            Width           =   375
         End
         Begin VB.CommandButton cmdDateTo 
            Height          =   315
            Left            =   6855
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   990
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDateFr 
            Height          =   315
            Left            =   1395
            TabIndex        =   0
            Top             =   990
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDateTo 
            Height          =   315
            Left            =   5775
            TabIndex        =   2
            Top             =   990
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrg 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "###-##"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1054
               SubFormatType   =   0
            EndProperty
            Height          =   315
            Index           =   1
            Left            =   5775
            TabIndex        =   19
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtOrgDesc 
            Height          =   315
            Index           =   1
            Left            =   6945
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   240
            Width           =   2715
            _ExtentX        =   4789
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtOrgDesc 
            Height          =   315
            Index           =   0
            Left            =   2565
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   240
            Width           =   2715
            _ExtentX        =   4789
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin MSMask.MaskEdBox mskOrg 
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "###-##"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1054
               SubFormatType   =   0
            EndProperty
            Height          =   315
            Index           =   0
            Left            =   1395
            TabIndex        =   23
            Top             =   240
            Width           =   735
            _ExtentX        =   1296
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รหัสศูนย์ฯ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   480
            TabIndex        =   26
            Top             =   285
            Width           =   840
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0FFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   5490
            TabIndex        =   25
            Top             =   285
            Width           =   180
         End
         Begin VB.Label lblDocStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4695
            TabIndex        =   16
            Top             =   645
            Width           =   990
         End
         Begin VB.Label lblF409 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.4-09"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   435
            TabIndex        =   14
            Top             =   645
            Width           =   885
         End
         Begin VB.Label lblF20DateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.4-09 จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   180
            TabIndex        =   12
            Top             =   990
            Width           =   1155
         End
         Begin VB.Label lblF20DateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.4-09 ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4590
            TabIndex        =   11
            Top             =   990
            Width           =   1065
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4845
         Left            =   120
         TabIndex        =   6
         Top             =   1560
         Width           =   11460
         _ExtentX        =   20214
         _ExtentY        =   8546
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HeaderStyle     =   2
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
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
         FormatStyle(1)  =   "frmEMSSB31.frx":0000
         FormatStyle(2)  =   "frmEMSSB31.frx":015C
         FormatStyle(3)  =   "frmEMSSB31.frx":020C
         FormatStyle(4)  =   "frmEMSSB31.frx":02C0
         FormatStyle(5)  =   "frmEMSSB31.frx":0398
         FormatStyle(6)  =   "frmEMSSB31.frx":0450
         FormatStyle(7)  =   "frmEMSSB31.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB31.frx":0550
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10215
      TabIndex        =   7
      Top             =   6680
      Width           =   1395
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11880
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSSB31"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Public Event UnloadForm()

Private Const MODULE_NAME = "frmEMSSB31"
Private Const FORM_TITLE = "สืบค้นบันทึกงานซ่อมหรือส่วนบริการเอกชน (พ.4-09)"
Private Const SCREEN_ID = "EMSSE13"
Private mSCREEN_NO As String

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private Enum GRID_DATA
   COL_ORG = 0
   COL_F409_NO
   COL_F409_DATE
   COL_F101_NO
   COL_F101_DATE
   COL_PROCURE_METHOD
   COL_REF_DOC_NO
   COL_REF_DOC_DATE
   COL_F109_NO
   COL_F109_DATE
   COL_F128_NO
   COL_F128_DATE
   COL_TOT_AMT
   
   'hide
   COL_ORG_ID
   COL_ORG_CODE
   COL_ORG_SUBCODE
   COL_ORG_NAME
   COL_F122_NO
   COL_F122_DATE
   COL_TENDER_NO
   COL_TENDER_DATE
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   SRH_CONDITION
   GRD_DATA
End Enum

Private Enum DOC_STAT
   ALL = 0
   DOC_OPEN
   DOC_APPROVE
   DOC_PRESENT
   DOC_CLOSE
   DOC_COUNT
End Enum

Private Sub cboDocStatus_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then Call ClearUI(GRD_DATA)

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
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
   
   If mCArray.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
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

Private Sub cmdClear_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearUI
   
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

Private Sub cmdDateFr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lastDate As String
   lastDate = mskDateFr.Text
   
   Call ClickCalendar(mskDateFr)
   Call SetHighLightMaskEdBox(mskDateFr)
   Call SetFocusControl(mskDateFr)
   
   If mCArray.ItemCount > 0 And _
      lastDate <> mskDateFr.Text Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateFr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lastDate As String
   lastDate = mskDateTo.Text
   
   Call ClickCalendar(mskDateTo)
   Call SetHighLightMaskEdBox(mskDateTo)
   Call SetFocusControl(mskDateTo)
   
   If mCArray.ItemCount > 0 And _
      lastDate <> mskDateTo.Text Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   RaiseEvent UnloadForm
   Call Unload(Me)
   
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

Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   
   Call OnCmdOrgClick(mskOrg(Index), txtOrgDesc(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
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
   
   If Not Validate Then GoTo BEFORE_EXIT
   If mCArray.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
   If Not GetData Then GoTo BEFORE_EXIT
   
   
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


Private Sub mskDateFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrgDesc(Index).Text = ""
   mskOrg(Index).tag = ""
   If mCArray.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrg_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim clsOrg As clsOrg
   
   If KeyAscii <> vbKeyReturn Then
      GoTo BEFORE_EXIT
   End If
   
   Set clsOrg = New clsOrg
   If Not GetOrg_Acc(clsOrg, mskOrg(Index)) Then
      GoTo BEFORE_EXIT
   End If
   
   mskOrg(Index).Text = clsOrg.ORG_FULLCODE
   txtOrgDesc(Index).Text = clsOrg.org_name
   mskOrg(Index).tag = clsOrg.org_id
   
BEFORE_EXIT:
   Set clsOrg = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrg_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF409_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If mCArray.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF20_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub usrPrint_BeforePrint()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim separateChar As String
   Dim searchCondition As String

   separateChar = ""
   searchCondition = ""
   
   If mskOrg(0).Text <> gConstOrgFormat Then
      searchCondition = searchCondition & separateChar & _
                        Label1(0).Caption & " " & mskOrg(0).Text
      separateChar = " "
      If mskOrg(1).Text <> gConstOrgFormat Then
         searchCondition = searchCondition & separateChar & _
                           Label1(1).Caption & " " & mskOrg(1).Text
      End If
      separateChar = ", "
   End If
   
   If txtF409.Text <> "" Then
      searchCondition = searchCondition & separateChar & _
                        lblF409.Caption & " : " & txtF409.Text
      separateChar = ", "
   End If
   
   If cboDocStatus.Text <> "" Then
      searchCondition = searchCondition & separateChar & _
                        lblDocStatus.Caption & " : " & cboDocStatus.Text
      separateChar = ", "
   End If
   
   If mskDateFr.Text <> gConstMskDate Then
      searchCondition = searchCondition & separateChar & _
                        lblF20DateFr.Caption & " " & mskDateFr.Text
      separateChar = " "
      If mskDateTo.Text <> gConstMskDate Then
         searchCondition = searchCondition & separateChar & _
                           lblF20DateTo.Caption & " " & mskDateTo.Text
      End If
   End If
   
   
   usrPrint.ReportCondition = searchCondition
   usrPrint.ConditionNotBold = True
   
   usrPrint.UseDefault = False
   usrPrint.HeaderFormat = "^11|^9|^6|^10|^6|^6|^8|^8|^9|^6|^9|^6|^8;" '96
   usrPrint.DataFormat = "<11|<9|^6|<10|<6|^6|<8|^8|<9|^6|<9|^6|>8;" '96
   usrPrint.AdjustFormat = "|0.9|||0.9||0.9||0.9||0.9||"
   usrPrint.FontSize = 10
   usrPrint.MarginLeft = 700
   usrPrint.MarginRight = 700
   usrPrint.GridData = grdData
   usrPrint.DGrd = mCGridEx
   usrPrint.GridArr = mCArray
   usrPrint.ReportName = FORM_TITLE
   usrPrint.SCREEN_NO = mSCREEN_NO
   usrPrint.PrintColumn = GRID_DATA.COL_COUNT - 8
   Call usrPrint.ReadyPrint
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "usrPrint_BeforePrint")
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

   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   'Call Refresh_Tab_Control(Me)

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
   If Not mLock.LockUI Then
      Exit Sub
   End If

   mSCREEN_NO = Format_ScreenNo(SCREEN_ID, gCurrAppPartType)
   Me.tag = mSCREEN_NO

   Call LoadControl
   Call initGrid
   mskOrg(0).Text = Format_Org(gUser.ORG_FULLCODE)
   txtOrgDesc(0).Text = gUser.org_name
   mskOrg(0).tag = gUser.org_id
   Call SetEnableUI
   
   Call SetFocusControl(txtF409)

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
   Set mCArray = Nothing
   Set mCGridEx = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

Private Sub initGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CgrdArray
   
   Call Grid_Init_Default(grdData, False, True, True)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หน่วยงาน", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.4-09", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.4-09", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-01", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-01", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จ้างโดยวิธี", 15, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-22/ประกวดราคา", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-22/ประกวดราคา", 20, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่สัญญา", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สัญญา", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28", 20, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-28", 15, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 25, jgexAlignRight)

   m_TotalWidth = 110

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 600)

   Call mCArray.init(GRID_DATA.COL_COUNT)
   Call mCGridEx.InitObject(grdData, mCArray, , False)
   
   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub

Private Sub SetEnableUI()
On Error GoTo ErrHandle

   usrPrint.Enabled = IIf(mCArray.ItemCount > 0, True, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableUI")
   Err.Raise gErrhandler.LastErrNo, "SetEnableUI", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim Index As Integer
   Dim i As Integer
   For i = 0 To mskOrg.count - 1
       Call SetTabIndex(mskOrg(i), Index)
       Call SetTabIndex(cmdOrg(i), Index)
       Call SetTabIndex(txtOrgDesc(i), Index)
   Next
   Call SetTabIndex(txtF409, Index)
   Call SetTabIndex(cboDocStatus, Index)
   Call SetTabIndex(mskDateFr, Index)
   Call SetTabIndex(cmdDateFr, Index)
   Call SetTabIndex(mskDateTo, Index)
   Call SetTabIndex(cmdDateTo, Index)

   Call SetTabIndex(cmdSearch, Index)
   Call SetTabIndex(cmdClear, Index)
   
   Call SetTabIndex(grdData, Index)
   
   Call SetTabIndex(usrPrint, Index, , True)
   Call SetTabIndex(cmdExit, Index)

   Call SetTextBoxProperty(txtF409, 20, eNormal, vbLeftJustify)

   mskDateFr.Text = gConstMskDate
   mskDateTo.Text = gConstMskDate

   cmdDateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdDateTo.Picture = LoadResPicture("CALENDAR", 0)

   Call cboDocStatus.AddItemData(gE12DocStatus.DOC_STS_ALL_NAME, , gE12DocStatus.DOC_STS_ALL_CODE)
   Call cboDocStatus.AddItemData(gE12DocStatus.DOC_STS_OPEN_NAME, , gE12DocStatus.DOC_STS_OPEN_CODE)
   Call cboDocStatus.AddItemData(gE12DocStatus.DOC_STS_APPROVE_NAME, , gE12DocStatus.DOC_STS_APPROVE_CODE)
   Call cboDocStatus.AddItemData(gE12DocStatus.DOC_STS_PRESENT_NAME, , gE12DocStatus.DOC_STS_PRESENT_CODE)
   Call cboDocStatus.AddItemData(gE12DocStatus.DOC_STS_CLOSE_NAME, , gE12DocStatus.DOC_STS_CLOSE_CODE)

   cboDocStatus.listindex = DOC_STAT.ALL
   
   usrPrint.SCREEN_NO = mSCREEN_NO
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadControl")
   Err.Raise gErrhandler.LastErrNo, "LoadControl", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex(frmUI As control, ByRef Index As Integer, Optional ByVal TabStop As Boolean = True, Optional ByVal forceSet As Boolean = False)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is Frame And _
      Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton And Not forceSet Then GoTo BEFORE_EXIT

   If Index < 0 Then GoTo BEFORE_EXIT

   frmUI.tabIndex = Index
   frmUI.TabStop = TabStop

   Index = Index + 1

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetTextBoxProperty(txtUI As SmartTextBox, _
                               ByVal maxLength As Integer, _
                               ByVal inputStyle As eInputStyle, _
                               ByVal alignMent As AlignmentConstants, _
                               Optional ByVal maxVal As String = gConstFormat_16Digit)
On Error GoTo ErrHandle

   txtUI.maxLength = maxLength
   txtUI.inputStyle = inputStyle
   txtUI.alignMent = alignMent

   If inputStyle = eNumberOnly Or inputStyle = eNumberHasComma Then
      If maxVal = gConstFormat_16Digit Then maxVal = gConstFormat_14
      txtUI.MaxValue = CLng(maxVal)
   ElseIf inputStyle = eCurrency Or inputStyle = eFloating Then
      txtUI.MaxValue = CDbl(maxVal)
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTextBoxProperty")
   Err.Raise gErrhandler.LastErrNo, "SetTextBoxProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusControl(frmUI As control)
On Error GoTo ErrHandle

   If Not TypeOf frmUI Is GridEX And _
      Not TypeOf frmUI Is SmartTab And _
      Not TypeOf frmUI Is CheckBox And _
      Not TypeOf frmUI Is MaskEdBox And _
      Not TypeOf frmUI Is ComboSelect And _
      Not TypeOf frmUI Is SmartTextBox And _
      Not TypeOf frmUI Is CommandButton And _
      Not TypeOf frmUI Is OptionButton Then GoTo BEFORE_EXIT
      
   If Not mLock Is Nothing Then mLock.UnlockUI
   If frmUI.Visible And frmUI.Enabled Then
      frmUI.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusControl")
   Err.Raise gErrhandler.LastErrNo, "SetFocusControl", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal clearType As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
   
   Select Case clearType
      Case TYPE_UI.ALL
         Call ClearUI(SRH_CONDITION)
         Call ClearUI(GRD_DATA)
      
      Case TYPE_UI.SRH_CONDITION
         txtF409.Text = ""
         mskOrg(0).Text = gConstOrgFormat
         mskOrg(1).Text = gConstOrgFormat
         mskOrg(0).tag = ""
         mskOrg(1).tag = ""
         txtOrgDesc(0).Text = ""
         txtOrgDesc(0).Text = ""
         cboDocStatus.listindex = 0
         mskDateFr.Text = gConstMskDate
         mskDateTo.Text = gConstMskDate
         Call SetFocusControl(mskOrg(0))
      Case TYPE_UI.GRD_DATA
         mCArray.Clear
         mCGridEx.Rebind
         
   End Select
   
   usrPrint.ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Function GetData() As Boolean
On Error GoTo ErrHandle

   Dim tmpData() As String
   
   Dim serviceName As String
   
   Dim sIn As Long
   Dim sOut As Long
   Dim retCode As Long
   Dim retMsg As String
   Dim i As Integer
   Dim j As Integer
   Dim rowCount As Integer
   Dim colCount As Integer
   
   Dim clsPipe As clsPipeData
   
   Dim pdata(GRID_DATA.COL_COUNT) As String

   serviceName = "E11_SrhF409"
   
   GetData = False
   mCArray.Clear

   sIn = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, sIn) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_ID", gUser.org_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "BUDGET_TYPE", gCurrBudgetType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "PART_TYPE", gCurrAppPartType) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, sIn, "ORG_CODE_FR", Unformat_Org(mskOrg(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "ORG_CODE_TO", Unformat_Org(mskOrg(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F409_NO", Trim$(txtF409.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F409_DATE_FR", DateDMY2YMD(mskDateFr.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "F409_DATE_TO", DateDMY2YMD(mskDateTo.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, sIn, "DOC_STATUS", cboDocStatus.ValueStr) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, serviceName, sIn, sOut) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, sOut, retCode, retMsg, True) Then GoTo BEFORE_EXIT
   
   rowCount = val(SASDGetValue(gSaSc, sOut, "RECORD_COUNT"))
   
   Set clsPipe = New clsPipeData
   If rowCount > 0 Then

      If Not clsPipe.init(gSaSc, ColumnPipe, rowCount, GRID_DATA.COL_COUNT, sOut) Then
         GoTo BEFORE_EXIT
      End If
            
      Call clsPipe.SetValue(GRID_DATA.COL_ORG_ID, "ORG_ID")
      Call clsPipe.SetValue(GRID_DATA.COL_ORG_CODE, "ORG_CODE")
      Call clsPipe.SetValue(GRID_DATA.COL_ORG_SUBCODE, "ORG_SUBCODE")
      Call clsPipe.SetValue(GRID_DATA.COL_ORG_NAME, "ORG_NAME")
      Call clsPipe.SetValue(GRID_DATA.COL_F409_NO, "F409_NO")
      Call clsPipe.SetValue(GRID_DATA.COL_F409_DATE, "F409_DATE")
      Call clsPipe.SetValue(GRID_DATA.COL_F101_NO, "F101_NO")
      Call clsPipe.SetValue(GRID_DATA.COL_F101_DATE, "F101_DATE")
      Call clsPipe.SetValue(GRID_DATA.COL_PROCURE_METHOD, "PROCURE_METHOD")
      Call clsPipe.SetValue(GRID_DATA.COL_F122_NO, "F122_NO")
      Call clsPipe.SetValue(GRID_DATA.COL_F122_DATE, "F122_DATE")
      Call clsPipe.SetValue(GRID_DATA.COL_TENDER_NO, "TENDER_NO")
      Call clsPipe.SetValue(GRID_DATA.COL_TENDER_DATE, "TENDER_DATE")
      Call clsPipe.SetValue(GRID_DATA.COL_F109_NO, "F109_NO")
      Call clsPipe.SetValue(GRID_DATA.COL_F109_DATE, "F109_DATE")
      Call clsPipe.SetValue(GRID_DATA.COL_F128_NO, "F128_NO")
      Call clsPipe.SetValue(GRID_DATA.COL_F128_DATE, "F128_DATE")
      Call clsPipe.SetValue(GRID_DATA.COL_TOT_AMT, "TOT_AMT")
      
      
      For i = 0 To rowCount - 1
         For j = 0 To GRID_DATA.COL_COUNT - 1
            Select Case j
               Case GRID_DATA.COL_F409_DATE, GRID_DATA.COL_F128_DATE _
                  , GRID_DATA.COL_F122_DATE, GRID_DATA.COL_F109_DATE _
                  , GRID_DATA.COL_F101_DATE, GRID_DATA.COL_TENDER_DATE
                  
                  pdata(j) = ThaiDate(clsPipe.GetValue(j))
                  
               Case GRID_DATA.COL_TOT_AMT
                  pdata(j) = Format_Money(clsPipe.GetValue(j))
               Case Else
                  pdata(j) = clsPipe.GetValue(j)
            End Select
         Next
         pdata(GRID_DATA.COL_ORG) = pdata(GRID_DATA.COL_ORG_CODE) & "-" _
                                    & pdata(GRID_DATA.COL_ORG_SUBCODE) & "  " _
                                    & pdata(GRID_DATA.COL_ORG_NAME)
         If pdata(GRID_DATA.COL_F122_NO) <> "" Then
            pdata(GRID_DATA.COL_REF_DOC_NO) = pdata(GRID_DATA.COL_F122_NO)
            pdata(GRID_DATA.COL_REF_DOC_DATE) = pdata(GRID_DATA.COL_F122_DATE)
         Else
            pdata(GRID_DATA.COL_REF_DOC_NO) = pdata(GRID_DATA.COL_TENDER_NO)
            pdata(GRID_DATA.COL_REF_DOC_DATE) = pdata(GRID_DATA.COL_TENDER_DATE)
         End If
         If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
      Next
   End If
       
   mCGridEx.Rebind
   Call SetEnableUI
      
   GetData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Function

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   Dim eERR As Enum_ErrorType
   Dim clsOrg As clsOrg
   
   Validate = False
   
    If Not AccValidate_Org_FromTo_Ex(mskOrg(0), txtOrgDesc(0), mskOrg(1), txtOrgDesc(1), "รหัสศูนย์ฯ (จาก)", "รหัสศูนย์ฯ(ถึง)", False, False, eERR) Then
        mLock.UnlockUI
        If eERR = ERR_TYPE_FROM Then
          If mskOrg(0).Visible And mskOrg(0).Enabled Then
             mskOrg(0).SetFocus
          End If
       Else
          If mskOrg(1).Visible And mskOrg(1).Enabled Then
             mskOrg(1).SetFocus
          End If
       End If
      GoTo BEFORE_EXIT
   End If
   
   If mskOrg(0).Text <> gConstOrgFormat Then
      If Len(mskOrg(0).tag) = 0 Then
         Set clsOrg = New clsOrg
         
         If Not GetOrg_Acc(clsOrg, mskOrg(0)) Then
            eERR = Enum_ErrorType.ERR_TYPE_FROM
            GoTo BEFORE_EXIT
         End If
         
         mskOrg(0).Text = clsOrg.ORG_FULLCODE
         txtOrgDesc(0).Text = clsOrg.org_name
         mskOrg(0).tag = clsOrg.org_id
      End If
   End If
   
   If mskOrg(1).Text <> gConstOrgFormat Then
      If Len(mskOrg(1).tag) = 0 Then
         Set clsOrg = New clsOrg
         
         If Not GetOrg_Acc(clsOrg, mskOrg(1)) Then
            eERR = Enum_ErrorType.ERR_TYPE_TO
            GoTo BEFORE_EXIT
         End If
         
         mskOrg(1).Text = clsOrg.ORG_FULLCODE
         txtOrgDesc(1).Text = clsOrg.org_name
         mskOrg(1).tag = clsOrg.org_id
      End If
   Else
      If mskOrg(0).Text <> gConstOrgFormat Then
         mskOrg(1).Text = mskOrg(0).Text
         txtOrgDesc(1).Text = txtOrgDesc(0).Text
         mskOrg(1).tag = mskOrg(0).tag
      End If
   End If
   
   
   If Not AccValidate_Lengh(txtF409.Text, lblF409.Caption, 1, txtF409.maxLength, False, True) Then
      Call SetFocusControl(txtF409)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDateFr.Text, lblF20DateFr.Caption) Then
      Call SetFocusControl(mskDateFr)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskDateTo.Text, lblF20DateTo.Caption) Then
      Call SetFocusControl(mskDateTo)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskDateFr.Text, mskDateTo.Text, lblF20DateFr.Caption, lblF20DateTo.Caption) Then
      Call SetFocusControl(mskDateFr)
      GoTo BEFORE_EXIT
   End If
   
   Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function
