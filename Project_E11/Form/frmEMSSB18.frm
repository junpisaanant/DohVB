VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSSB18 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin EMS.uEMSPrintSearch usrPrint 
      Height          =   495
      Left            =   60
      TabIndex        =   25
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
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraInput 
         BackColor       =   &H00FFFFFF&
         Caption         =   "เงื่อนไขการค้นหา"
         Height          =   1500
         Left            =   90
         TabIndex        =   13
         Top             =   150
         Width           =   11490
         Begin EMS.ComboSelect cboDocStatus 
            Height          =   315
            Left            =   1800
            TabIndex        =   26
            Top             =   1030
            Width           =   2200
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
         Begin EMS.SmartTextBox txtF101 
            Height          =   315
            Left            =   1800
            TabIndex        =   22
            Top             =   225
            Width           =   2500
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.CommandButton cmdF20DateTo 
            Height          =   315
            Left            =   8610
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   630
            Width           =   375
         End
         Begin VB.CommandButton cmdF20DateFr 
            Height          =   315
            Left            =   6390
            Style           =   1  'Graphical
            TabIndex        =   16
            Top             =   630
            Width           =   375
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
            Left            =   9630
            TabIndex        =   5
            Top             =   630
            Width           =   1395
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   375
            Left            =   9630
            TabIndex        =   4
            Top             =   230
            Width           =   1395
         End
         Begin VB.CommandButton cmdF101DateFr 
            Height          =   315
            Left            =   6390
            Style           =   1  'Graphical
            TabIndex        =   1
            Top             =   230
            Width           =   375
         End
         Begin VB.CommandButton cmdF101DateTo 
            Height          =   315
            Left            =   8610
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   230
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskF101DateFr 
            Height          =   315
            Left            =   5310
            TabIndex        =   0
            Top             =   225
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskF101DateTo 
            Height          =   315
            Left            =   7530
            TabIndex        =   2
            Top             =   230
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskF20DateFr 
            Height          =   315
            Left            =   5310
            TabIndex        =   18
            Top             =   630
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskF20DateTo 
            Height          =   315
            Left            =   7530
            TabIndex        =   19
            Top             =   630
            Width           =   1065
            _ExtentX        =   1879
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtF20 
            Height          =   315
            Left            =   1800
            TabIndex        =   23
            Top             =   630
            Width           =   2500
            _ExtentX        =   4419
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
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
         Begin VB.Label lblDocStatus 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะเอกสาร"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   720
            TabIndex        =   24
            Top             =   1030
            Width           =   990
         End
         Begin VB.Label lblF20DateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4730
            TabIndex        =   21
            Top             =   630
            Width           =   480
         End
         Begin VB.Label lblF20DateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7230
            TabIndex        =   20
            Top             =   630
            Width           =   180
         End
         Begin VB.Label lblF20 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "อ้างอิง พ.20 เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   495
            TabIndex        =   15
            Top             =   630
            Width           =   1200
         End
         Begin VB.Label lblF101 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "พ.1-01 เลขที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   855
            TabIndex        =   14
            Top             =   230
            Width           =   855
         End
         Begin VB.Label lblF101DateFr 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   4730
            TabIndex        =   12
            Top             =   225
            Width           =   480
         End
         Begin VB.Label lblF101DateTo 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   7230
            TabIndex        =   11
            Top             =   230
            Width           =   180
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   4725
         Left            =   90
         TabIndex        =   6
         Top             =   1700
         Width           =   11475
         _ExtentX        =   20241
         _ExtentY        =   8334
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
         FormatStyle(1)  =   "frmEMSSB18.frx":0000
         FormatStyle(2)  =   "frmEMSSB18.frx":015C
         FormatStyle(3)  =   "frmEMSSB18.frx":020C
         FormatStyle(4)  =   "frmEMSSB18.frx":02C0
         FormatStyle(5)  =   "frmEMSSB18.frx":0398
         FormatStyle(6)  =   "frmEMSSB18.frx":0450
         FormatStyle(7)  =   "frmEMSSB18.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmEMSSB18.frx":0550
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
Attribute VB_Name = "frmEMSSB18"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
 
Public Event UnloadForm()
 
Private Const MODULE_NAME = "frmEMSSB18"
Private Const FORM_TITLE = "สืบค้นข้อมูลใบจัดซื้อ/จ้าง (พ.1-01)"
Private Const SCREEN_ID = "EMSSB18"
Private mSCREEN_NO As String

Private f101_service As clsF101_DAO
Private f101_data As clsF101_DTO

Private mLock As clsLockUI
Private mCArray As CgrdArray
Private mCGridEx As CGridEX

Private statusName() As String
Private statusValue() As String

Private Enum GRID_DATA
   COL_F101_NO = 0
   COL_F101_DATE
   COL_F20_NO
   COL_TOT_AMOUNT
   COL_PROCURE_METHOD
   COL_STATUS
   COL_COUNT
End Enum

Private Enum TYPE_UI
   ALL = 0
   SRH_CONDITION
   GRD_DATA
End Enum

Private Enum DOC_STAT
   COL_ALL = 0
   COL_WAIT
   COL_F122
   COL_TENDER
   COL_RESERV_REQ
   COL_RESERV
   COL_F109
   COL_F1281
   COL_DEBIT_REQ
   COL_DEBIT
   COL_COUNT
End Enum

Private Sub cboDocStatus_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data.GET_CARRAY.ItemCount > 0 And _
      cboDocStatus.ValueStr <> DOC_STAT.COL_ALL Then Call ClearUI(GRD_DATA)
   
   cboDocStatus.listindex = DOC_STAT.COL_ALL
   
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
   
   If f101_data.GET_CARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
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

Private Sub cmdF101DateFr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lastDate As String
   lastDate = mskF101DateFr.Text
   
   Call ClickCalendar(mskF101DateFr)
   Call SetHighLightMaskEdBox(mskF101DateFr)
   Call SetFocusControl(mskF101DateFr)
   
   If f101_data.GET_CARRAY.ItemCount > 0 And _
      lastDate <> mskF101DateFr.Text Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF101DateFr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF101DateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lastDate As String
   lastDate = mskF101DateTo.Text
   
   Call ClickCalendar(mskF101DateTo)
   Call SetHighLightMaskEdBox(mskF101DateTo)
   Call SetFocusControl(mskF101DateTo)
   
   If f101_data.GET_CARRAY.ItemCount > 0 And _
      lastDate <> mskF101DateTo.Text Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF101DateTo_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF20DateFr_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lastDate As String
   lastDate = mskF20DateFr.Text
   
   Call ClickCalendar(mskF20DateFr)
   Call SetHighLightMaskEdBox(mskF20DateFr)
   Call SetFocusControl(mskF20DateFr)
   
   If f101_data.GET_CARRAY.ItemCount > 0 And _
      lastDate <> mskF20DateFr.Text Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF20DateFr_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdF20DateTo_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lastDate As String
   lastDate = mskF20DateTo.Text
   
   Call ClickCalendar(mskF20DateTo)
   Call SetHighLightMaskEdBox(mskF20DateTo)
   Call SetFocusControl(mskF20DateTo)
   
   If f101_data.GET_CARRAY.ItemCount > 0 And _
      lastDate <> mskF20DateTo.Text Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdF20DateTo_Click")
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not Validate Then GoTo BEFORE_EXIT
   If f101_data.GET_CARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
   Call GetUI
   
   If Not SrhF101 Then GoTo BEFORE_EXIT
   
   Call SetUI(GRD_DATA)
   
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

Private Sub mskF101DateFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data.GET_CARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskF101DateFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF101DateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data.GET_CARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskF101DateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF20DateFr_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data.GET_CARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskF20DateFr_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskF20DateTo_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data.GET_CARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskF20DateTo_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF101_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data.GET_CARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtF101_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF20_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If f101_data.GET_CARRAY.ItemCount > 0 Then Call ClearUI(GRD_DATA)
   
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
   
   If cboDocStatus.Text <> "" Then
      searchCondition = searchCondition & separateChar & _
                        lblDocStatus.Caption & " : " & cboDocStatus.Text
      separateChar = ", "
   End If

   If txtF101.Text <> "" Then
      searchCondition = searchCondition & separateChar & _
                        lblF101.Caption & " : " & txtF101.Text
      separateChar = ", "
   End If

   If mskF101DateFr.Text <> gConstMskDate Then
      searchCondition = searchCondition & separateChar & _
                        lblF101DateFr.Caption & " " & mskF101DateFr.Text
      If mskF101DateTo.Text <> gConstMskDate Then
         separateChar = " "
         searchCondition = searchCondition & separateChar & _
                           lblF101DateTo.Caption & " " & mskF101DateTo.Text
      End If
      separateChar = ", "
   End If

   If txtF20.Text <> "" Then
      searchCondition = searchCondition & separateChar & _
                        lblF20.Caption & " : " & txtF20.Text
      separateChar = ", "
   End If

   If mskF20DateFr.Text <> gConstMskDate Then
      searchCondition = searchCondition & separateChar & _
                        lblF20DateFr.Caption & " " & mskF20DateFr.Text
      If mskF20DateTo.Text <> gConstMskDate Then
         separateChar = " "
         searchCondition = searchCondition & separateChar & _
                           lblF20DateTo.Caption & " " & mskF20DateTo.Text
      End If
   End If
   
   usrPrint.ReportCondition = searchCondition
   usrPrint.ConditionNotBold = True
   
   usrPrint.UseDefault = False
   usrPrint.HeaderFormat = "^15|^7|^37|^12|^16|^13;" '100
   usrPrint.DataFormat = "<15|^7|<37|>12|<16|<13;" '100
   usrPrint.AdjustFormat = "0.9||0.9|||"
   usrPrint.FontSize = 10
   usrPrint.MarginLeft = 700
   usrPrint.MarginRight = 700
   usrPrint.GridData = grdData
   usrPrint.DGrd = mCGridEx
   usrPrint.GridArr = mCArray
   usrPrint.ReportName = FORM_TITLE
   usrPrint.SCREEN_NO = SCREEN_ID
   usrPrint.PrintColumn = GRID_DATA.COL_COUNT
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
   
   Set f101_service = New clsF101_DAO
   Set f101_data = New clsF101_DTO

   Call LoadControl
   Call initGrid
   Call SetEnableUI
   
   Call SetFocusControl(txtF101)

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
   
   Set f101_service = Nothing
   Set f101_data = Nothing
   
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

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พ.1-01 เลขที่", 17, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลงวันที่", 10, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อ้างอิง พ.20 เลขที่", 17, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วงเงินที่จะซื้อ", 16, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ซื้อโดยวิธี", 22, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "สถานะเอกสาร", 21, jgexAlignLeft)

   m_TotalWidth = 80

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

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

   usrPrint.Enabled = IIf(f101_data.GET_CARRAY.ItemCount > 0, True, False)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnableUI")
   Err.Raise gErrhandler.LastErrNo, "SetEnableUI", gErrhandler.LastErrMsg
End Sub

Private Sub LoadControl()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Call SetTabIndex(txtF101, Index)
   Call SetTabIndex(mskF101DateFr, Index)
   Call SetTabIndex(cmdF101DateFr, Index)
   Call SetTabIndex(mskF101DateTo, Index)
   Call SetTabIndex(cmdF101DateTo, Index)
   Call SetTabIndex(txtF20, Index)
   Call SetTabIndex(mskF20DateFr, Index)
   Call SetTabIndex(cmdF20DateFr, Index)
   Call SetTabIndex(mskF20DateTo, Index)
   Call SetTabIndex(cmdF20DateTo, Index)
   Call SetTabIndex(cboDocStatus, Index)

   Call SetTabIndex(cmdSearch, Index)
   Call SetTabIndex(cmdClear, Index)
   
   Call SetTabIndex(grdData, Index)
   
   Call SetTabIndex(usrPrint, Index, , True)
   Call SetTabIndex(cmdExit, Index)
   
   Call SetTextBoxProperty(txtF101, 20, eNormal, vbLeftJustify)
   Call SetTextBoxProperty(txtF20, 20, eNormal, vbLeftJustify)
   
   mskF101DateFr.Text = gConstMskDate
   mskF101DateTo.Text = gConstMskDate
   mskF20DateFr.Text = gConstMskDate
   mskF20DateTo.Text = gConstMskDate
   
   cmdF101DateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdF101DateTo.Picture = LoadResPicture("CALENDAR", 0)
   cmdF20DateFr.Picture = LoadResPicture("CALENDAR", 0)
   cmdF20DateTo.Picture = LoadResPicture("CALENDAR", 0)
   
   ReDim statusName(DOC_STAT.COL_COUNT) As String
   statusName(DOC_STAT.COL_ALL) = "ทั้งหมด"
   statusName(DOC_STAT.COL_WAIT) = "รอดำเนินการ"
   statusName(DOC_STAT.COL_F122) = "เปรียบเทียบราคา"
   statusName(DOC_STAT.COL_TENDER) = "ประกวดราคา"
   statusName(DOC_STAT.COL_RESERV_REQ) = "ขอกันงบประมาณ"
   statusName(DOC_STAT.COL_RESERV) = "กันงบประมาณแล้ว"
   statusName(DOC_STAT.COL_F109) = "ทำสัญญาซื้อขายแล้ว"
   statusName(DOC_STAT.COL_F1281) = "ตรวจรับแล้ว"
   statusName(DOC_STAT.COL_DEBIT_REQ) = "ขอหักงบประมาณ"
   statusName(DOC_STAT.COL_DEBIT) = "หักงบประมาณแล้ว"
   
   ReDim statusValue(DOC_STAT.COL_COUNT) As String
   statusValue(DOC_STAT.COL_ALL) = ""
   statusValue(DOC_STAT.COL_WAIT) = "A"
   statusValue(DOC_STAT.COL_F122) = "B"
   statusValue(DOC_STAT.COL_TENDER) = "C"
   statusValue(DOC_STAT.COL_RESERV_REQ) = "D"
   statusValue(DOC_STAT.COL_RESERV) = "E"
   statusValue(DOC_STAT.COL_F109) = "F"
   statusValue(DOC_STAT.COL_F1281) = "G"
   statusValue(DOC_STAT.COL_DEBIT_REQ) = "H"
   statusValue(DOC_STAT.COL_DEBIT) = "I"
   
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_ALL), , statusValue(DOC_STAT.COL_ALL))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_WAIT), , statusValue(DOC_STAT.COL_WAIT))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_F122), , statusValue(DOC_STAT.COL_F122))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_TENDER), , statusValue(DOC_STAT.COL_TENDER))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_RESERV_REQ), , statusValue(DOC_STAT.COL_RESERV_REQ))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_RESERV), , statusValue(DOC_STAT.COL_RESERV))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_F109), , statusValue(DOC_STAT.COL_F109))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_F1281), , statusValue(DOC_STAT.COL_F1281))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_DEBIT_REQ), , statusValue(DOC_STAT.COL_DEBIT_REQ))
   Call cboDocStatus.AddItemData(statusName(DOC_STAT.COL_DEBIT), , statusValue(DOC_STAT.COL_DEBIT))

   cboDocStatus.listindex = DOC_STAT.COL_ALL
   
   usrPrint.SCREEN_NO = mSCREEN_NO
   
   f101_data.SET_DOC_STATUS = cboDocStatus.ValueStr
   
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

Private Sub GetUI()
On Error GoTo ErrHandle
   
   f101_data.SET_F101_NO = txtF101.Text
   f101_data.SET_F101_DATE_FR = DateDMY2YMD(mskF101DateFr.Text)
   f101_data.SET_F101_DATE_TO = DateDMY2YMD(mskF101DateTo.Text)
   f101_data.SET_F20_NO = txtF20.Text
   f101_data.SET_F20_DATE_FR = DateDMY2YMD(mskF20DateFr.Text)
   f101_data.SET_F20_DATE_TO = DateDMY2YMD(mskF20DateTo.Text)
   f101_data.SET_DOC_STATUS = cboDocStatus.ValueStr

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetUI")
   Err.Raise gErrhandler.LastErrNo, "GetUI", gErrhandler.LastErrMsg
End Sub

Private Sub ClearUI(Optional ByVal clearType As TYPE_UI = TYPE_UI.ALL, Optional ByVal byRecursive As Boolean = False)
On Error GoTo ErrHandle
   
   Select Case clearType
      Case TYPE_UI.ALL
         Call ClearUI(SRH_CONDITION, True)
         Call ClearUI(GRD_DATA, True)
      
         Call SetUI
      
      Case TYPE_UI.SRH_CONDITION
         f101_data.SET_F101_NO = ""
         f101_data.SET_F101_DATE_FR = ""
         f101_data.SET_F101_DATE_TO = ""
         f101_data.SET_F20_NO = ""
         f101_data.SET_F20_DATE_FR = ""
         f101_data.SET_F20_DATE_TO = ""
         f101_data.SET_DOC_STATUS = statusValue(DOC_STAT.COL_ALL)
         
         If Not byRecursive Then
            Call SetUI(SRH_CONDITION)
         End If
         
      Case TYPE_UI.GRD_DATA
         f101_data.GET_CARRAY.Clear
         
         If Not byRecursive Then
            Call SetUI(GRD_DATA)
         End If
   End Select
   
   usrPrint.ClearField

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearUI")
   Err.Raise gErrhandler.LastErrNo, "ClearUI", gErrhandler.LastErrMsg
End Sub

Private Sub SetUI(Optional ByVal setType As TYPE_UI = TYPE_UI.ALL)
On Error GoTo ErrHandle
   
   Select Case setType
      Case TYPE_UI.ALL
         Call SetUI(SRH_CONDITION)
         Call SetUI(GRD_DATA)
      
      Case TYPE_UI.SRH_CONDITION
         txtF101.Text = f101_data.GET_F20_NO
         mskF101DateFr.Text = ThaiDate(f101_data.GET_F101_DATE_FR, , True)
         mskF101DateTo.Text = ThaiDate(f101_data.GET_F101_DATE_TO, , True)
         txtF20.Text = f101_data.GET_F20_NO
         mskF20DateFr.Text = ThaiDate(f101_data.GET_F20_DATE_FR, , True)
         mskF20DateTo.Text = ThaiDate(f101_data.GET_F20_DATE_TO, , True)
         
         Select Case f101_data.GET_DOC_STATUS
            Case statusValue(DOC_STAT.COL_ALL)
               cboDocStatus.listindex = DOC_STAT.COL_ALL
            
            Case statusValue(DOC_STAT.COL_WAIT)
               cboDocStatus.listindex = DOC_STAT.COL_WAIT

            Case statusValue(DOC_STAT.COL_F122)
               cboDocStatus.listindex = DOC_STAT.COL_F122
            
            Case statusValue(DOC_STAT.COL_TENDER)
               cboDocStatus.listindex = DOC_STAT.COL_TENDER
               
            Case statusValue(DOC_STAT.COL_RESERV_REQ)
               cboDocStatus.listindex = DOC_STAT.COL_RESERV_REQ
               
            Case statusValue(DOC_STAT.COL_RESERV)
               cboDocStatus.listindex = DOC_STAT.COL_RESERV
               
            Case statusValue(DOC_STAT.COL_F109)
               cboDocStatus.listindex = DOC_STAT.COL_F109
               
            Case statusValue(DOC_STAT.COL_F1281)
               cboDocStatus.listindex = DOC_STAT.COL_F1281
               
            Case statusValue(DOC_STAT.COL_DEBIT_REQ)
               cboDocStatus.listindex = DOC_STAT.COL_DEBIT_REQ
               
            Case statusValue(DOC_STAT.COL_DEBIT)
               cboDocStatus.listindex = DOC_STAT.COL_DEBIT
         End Select
         
      Case TYPE_UI.GRD_DATA
         Dim i As Integer
         Dim pdata(GRID_DATA.COL_COUNT) As String
         Dim tmpData() As String
         
         mCArray.Clear
         
         For i = 1 To f101_data.GET_CARRAY.ItemCount
            If Not f101_data.GetRowDataDetail(tmpData, i) Then GoTo BEFORE_EXIT
            pdata(GRID_DATA.COL_F101_NO) = tmpData(SRH_F101.COL_F101_NO)
            pdata(GRID_DATA.COL_F101_DATE) = ThaiDate(tmpData(SRH_F101.COL_F101_DATE))
            pdata(GRID_DATA.COL_F20_NO) = tmpData(SRH_F101.COL_F20_NO)
            pdata(GRID_DATA.COL_TOT_AMOUNT) = Format_Number(tmpData(SRH_F101.COL_TOT_AMOUNT))
            pdata(GRID_DATA.COL_PROCURE_METHOD) = tmpData(SRH_F101.COL_PROCURE_METHOD)
            pdata(GRID_DATA.COL_STATUS) = tmpData(SRH_F101.COL_STATUS)
            If Not mCArray.Add(pdata) Then GoTo BEFORE_EXIT
         Next
         
         mCGridEx.Rebind
         Call SetEnableUI
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   Err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Function SrhF101() As Boolean
On Error GoTo ErrHandle
   
   SrhF101 = False
   
   If Not f101_service.SrhF101(f101_data) Then GoTo BEFORE_EXIT
   
   SrhF101 = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SrhF101")
   Err.Raise gErrhandler.LastErrNo, "SrhF101", gErrhandler.LastErrMsg
End Function

Private Function Validate() As Boolean
On Error GoTo ErrHandle
   
   Validate = False
   
   If Not AccValidate_Lengh(txtF101.Text, lblF101.Caption, 1, txtF101.maxLength, False, True) Then
      Call SetFocusControl(txtF101)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date(mskF101DateFr.Text, lblF101DateFr.Caption) Then
      Call SetFocusControl(mskF101DateFr)
      GoTo BEFORE_EXIT
   End If
   
   If mskF101DateFr <> gConstMskDate And mskF101DateTo = gConstMskDate Then
      mskF101DateTo = mskF101DateFr
   End If
   
   If Not AccValidate_Date(mskF101DateTo.Text, lblF101DateTo.Caption) Then
      Call SetFocusControl(mskF101DateTo)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskF101DateFr.Text, mskF101DateTo.Text, lblF101DateFr.Caption, lblF101DateTo.Caption) Then
      Call SetFocusControl(mskF101DateFr)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Lengh(txtF20.Text, lblF20.Caption, 1, txtF20.maxLength, False, True) Then
      Call SetFocusControl(txtF20)
      GoTo BEFORE_EXIT
   End If

   If Not AccValidate_Date(mskF20DateFr.Text, lblF20DateFr.Caption) Then
      Call SetFocusControl(mskF20DateFr)
      GoTo BEFORE_EXIT
   End If
   
   If mskF20DateFr <> gConstMskDate And mskF20DateTo = gConstMskDate Then
      mskF20DateTo = mskF20DateFr
   End If
   
   If Not AccValidate_Date(mskF20DateTo.Text, lblF20DateTo.Caption) Then
      Call SetFocusControl(mskF20DateTo)
      GoTo BEFORE_EXIT
   End If
   
   If Not AccValidate_Date_FromTo(mskF20DateFr.Text, mskF20DateTo.Text, lblF20DateFr.Caption, lblF20DateTo.Caption) Then
      Call SetFocusControl(mskF20DateFr)
      GoTo BEFORE_EXIT
   End If

   Validate = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate")
   Err.Raise gErrhandler.LastErrNo, "Validate", gErrhandler.LastErrMsg
End Function
