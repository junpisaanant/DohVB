VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS388 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7065
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   12075
   LinkTopic       =   "Form1"
   ScaleHeight     =   7065
   ScaleWidth      =   12075
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   60
      TabIndex        =   23
      Top             =   6480
      Width           =   1335
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   555
      Left            =   1440
      TabIndex        =   42
      Top             =   6390
      Width           =   6045
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   24
         Top             =   210
         Width           =   1095
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   5400
         TabIndex        =   26
         Top             =   150
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   25
         Top             =   180
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   16777215
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10260
      TabIndex        =   27
      Top             =   6480
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการสืบค้น"
      Height          =   2025
      Left            =   60
      TabIndex        =   29
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   10140
         TabIndex        =   21
         Top             =   630
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   10140
         TabIndex        =   20
         Top             =   270
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1785
         Left            =   90
         TabIndex        =   30
         Top             =   180
         Width           =   10125
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   5
            Left            =   7200
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   1290
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   4
            Left            =   9120
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   1290
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   3
            Left            =   7200
            Style           =   1  'Graphical
            TabIndex        =   12
            Top             =   900
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   2
            Left            =   9120
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   900
            Width           =   300
         End
         Begin EMS.SmartTextBox txtF126No 
            Height          =   315
            Left            =   1890
            TabIndex        =   5
            Top             =   510
            Width           =   2685
            _ExtentX        =   4736
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin VB.ComboBox cboStatus 
            Height          =   315
            ItemData        =   "frmEMSS388.frx":0000
            Left            =   1875
            List            =   "frmEMSS388.frx":000D
            Style           =   2  'Dropdown List
            TabIndex        =   10
            Top             =   900
            Width           =   1935
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   0
            Left            =   2580
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   120
            Width           =   300
         End
         Begin VB.CommandButton cmdOrg 
            Caption         =   "..."
            Height          =   315
            Index           =   1
            Left            =   6660
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   120
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   1
            Left            =   9120
            Style           =   1  'Graphical
            TabIndex        =   9
            Top             =   510
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   315
            Index           =   0
            Left            =   7200
            Style           =   1  'Graphical
            TabIndex        =   7
            Top             =   510
            Width           =   300
         End
         Begin EMS.SmartTextBox txtOrgName 
            Height          =   315
            Index           =   1
            Left            =   6990
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   120
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Index           =   0
            Left            =   2910
            TabIndex        =   2
            TabStop         =   0   'False
            Top             =   120
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Left            =   5955
            TabIndex        =   6
            Top             =   510
            Width           =   1215
            _ExtentX        =   2143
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
            Left            =   7860
            TabIndex        =   8
            Top             =   510
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   0
            Left            =   1890
            TabIndex        =   0
            Top             =   120
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskOrgCode 
            Height          =   315
            Index           =   1
            Left            =   5955
            TabIndex        =   3
            Top             =   120
            Width           =   675
            _ExtentX        =   1191
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   6
            Mask            =   "###-##"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   2
            Left            =   5955
            TabIndex        =   11
            Top             =   900
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   3
            Left            =   7860
            TabIndex        =   13
            Top             =   900
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtF601No 
            Height          =   315
            Left            =   1890
            TabIndex        =   15
            Top             =   1290
            Width           =   2685
            _ExtentX        =   4736
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
            Index           =   4
            Left            =   5955
            TabIndex        =   16
            Top             =   1290
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   315
            Index           =   5
            Left            =   7860
            TabIndex        =   18
            Top             =   1290
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ พ.6-01 จาก"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   7
            Left            =   4740
            TabIndex        =   41
            Top             =   1290
            Width           =   1140
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   6
            Left            =   7605
            TabIndex        =   40
            Top             =   1290
            Width           =   180
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ พ.6-01"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   5
            Left            =   975
            TabIndex        =   39
            Top             =   1290
            Width           =   870
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่รับ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   5415
            TabIndex        =   38
            Top             =   900
            Width           =   510
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   3
            Left            =   7605
            TabIndex        =   37
            Top             =   900
            Width           =   180
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่ใบโอนย้าย (พ.1-26)"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   120
            TabIndex        =   36
            Top             =   510
            Width           =   1725
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "สถานะ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   1320
            TabIndex        =   35
            Top             =   900
            Width           =   465
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   585
            TabIndex        =   34
            Top             =   150
            Width           =   1260
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   5610
            TabIndex        =   33
            Top             =   150
            Width           =   255
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   195
            Index           =   1
            Left            =   7605
            TabIndex        =   32
            Top             =   510
            Width           =   180
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่จัดทำ"
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   0
            Left            =   5235
            TabIndex        =   31
            Top             =   510
            Width           =   690
         End
      End
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4155
      Left            =   60
      TabIndex        =   22
      Top             =   2100
      Width           =   11535
      _ExtentX        =   20346
      _ExtentY        =   7329
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   9
      Column(1)       =   "frmEMSS388.frx":0030
      Column(2)       =   "frmEMSS388.frx":0158
      Column(3)       =   "frmEMSS388.frx":0260
      Column(4)       =   "frmEMSS388.frx":0394
      Column(5)       =   "frmEMSS388.frx":04D0
      Column(6)       =   "frmEMSS388.frx":05F4
      Column(7)       =   "frmEMSS388.frx":073C
      Column(8)       =   "frmEMSS388.frx":0864
      Column(9)       =   "frmEMSS388.frx":0988
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS388.frx":0A7C
      FormatStyle(2)  =   "frmEMSS388.frx":0B5C
      FormatStyle(3)  =   "frmEMSS388.frx":0CB8
      FormatStyle(4)  =   "frmEMSS388.frx":0D68
      FormatStyle(5)  =   "frmEMSS388.frx":0E1C
      FormatStyle(6)  =   "frmEMSS388.frx":0EF4
      ImageCount      =   0
      PrinterProperties=   "frmEMSS388.frx":0FAC
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
End
Attribute VB_Name = "frmEMSS388"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Private mCArray As CGrdArray
Private mCGridEx As CGridEX

Private mOrgFrom As String
Private mOrgTo As String
Private mTypeFrom As String
Private mTypeTo As String
Private mDateFrom As String
Private mDateTo As String
Private mMskID As String
Private mDocNO As String
Private mDocSTATUS As String
Private mOrgId(1) As String
Private mOrgCode(1) As String
Private mOrgSubCode(1) As String
Private mOrgName(1) As String
Private mScreenNo As String
Private Const SCREEN_ID = "EMSS388"
Private Const MODULE_NAME = "frmEMSS388"
Private Const TITLE_NAME = "สืบค้น Component เพื่อซ่อม"
Private Const STATUS_REPAIR_DESC = "ซ่อมแล้ว"
Private Const STATUS_NOT_REPAIR_DESC = "ยังไม่ซ่อม"
Private Const STATUS_ALL_DESC = "ทั้งหมด"
Private Const STATUS_REPAIR = "R"
Private Const STATUS_NOT_REPAIR = "W"
Private Const STATUS_ALL = "A"
Private Enum COL
   SEQ = 0
   TO_ORG_NAME
   FROM_ORG_NAME
   F126_NO
   doc_date
   REC_DATE
   MAKE_NAME
   PART_CODE
   quantity
   F601_NO
   F601_DOC_DATE
   F601_MAKE_NAME
   F601_PART_CODE
   F601_QUANTITY
   F601_CLOSE_DATE
   F601_PRICE
   '
   F601_UNIT_SHORT_NAME
   F601_PART_NAME
   F601_MAKE_CODE
   UNIT_SHORT_NAME
   make_code
   PART_NAME
   TRANS_ORDER_N
   PART_ID
   UNIT_CODE
   TO_ORG_CODE
   TO_ORG_SUBCODE
   FROM_ORG_CODE
   FROM_ORG_SUBCODE
   trans_id
   F601_UNIT_CODE
   count
End Enum

Private mLock As clsLockUI

Private Sub cboStatus_Change()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboStatus_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If chkToFile.value = Checked Then
      cmdToFile.Enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".csv"
   Else
      cmdToFile.Enabled = False
      txtToFile.Text = ""
      txtToFile.Locked = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "chkToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdClear_Click()
On Error GoTo ErrHandle

   Dim ctrl As control
   
   For Each ctrl In Me
      If TypeOf ctrl Is SmartTextBox Then
         ctrl.Text = ""
      ElseIf TypeOf ctrl Is ComboBox Then
         ctrl.listindex = 0
      ElseIf TypeOf ctrl Is MaskEdBox Then
         ctrl.Text = ClearMskEd(ctrl)
      End If
      
   Next ctrl

   Call ClearGrid
   Me.Enabled = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClear_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearGrid()
On Error GoTo ErrHandle

   If mCArray Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCGridEx Is Nothing Then
      GoTo BEFORE_EXIT
   End If
   If mCArray.ItemCount = 0 Then
      GoTo BEFORE_EXIT
   End If

   mCArray.Clear
   mCGridEx.Rebind
   cmdPrint.Enabled = False
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearGrid")
   err.Raise gErrhandler.LastErrNo, "ClearGrid", gErrhandler.LastErrMsg
End Sub
Private Sub cmdOrg_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim Frm As frmEMSS815
   Set Frm = New frmEMSS815
   
   Frm.gAMPHUR_LEVEL = "N" 'ไม่แสดงหมวด
   Frm.gSCREEN_ID = "frmEMSS815"
   Frm.gTITLE_NAME = "ค้นหาหน่วยงาน"
   Frm.gService_Type = gUser.Org_Level
   Frm.show vbModal
   If Not Frm.SelectCancel Then
      mOrgId(Index) = Frm.gOrg_ID
      mOrgCode(Index) = Frm.gOrg_Code
      mOrgSubCode(Index) = Frm.gORG_SUBCODE
      mskOrgCode(Index).Text = mOrgCode(Index) & "-" & mOrgSubCode(Index)
      mOrgName(Index) = Frm.gOrg_Name
      txtOrgName(Index).Text = mOrgName(Index)
   End If
   Unload Frm
      
   Me.Enabled = True
   If mskOrgCode(Index).Enabled Then
      mskOrgCode(Index).SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim mErrCode As Long
   Dim cls As clsPrintGrid
   Set cls = New clsPrintGrid
   Load frmPreview

   Set cls.VSPrinter = frmPreview.mSVSP
   Set cls.InitGrid = mCGridEx
   cls.set_SCREEN_ID = SCREEN_ID
   cls.set_TITLE_NAME = TITLE_NAME
   cls.SET_ORIENTATION = orLandscape
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not cls.Previews(mErrCode) Then GoTo BEFORE_EXIT
   
   Call Openform_Child(frmPreview)
  
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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

   If Not ValidateData Then
      GoTo BEFORE_EXIT
   End If

   If mskOrgCode(0).Text <> gConstOrgAddressFormat And Len(txtOrgName(0).Text) = 0 Then
      If Not GetOrg(0) Then
         Me.Enabled = True
         If mskOrgCode(0).Enabled Then
            mskOrgCode(0).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If

   If mskOrgCode(1).Text <> gConstOrgAddressFormat And Len(txtOrgName(1).Text) = 0 Then
      If Not GetOrg(1) Then
         Me.Enabled = True
         If mskOrgCode(1).Enabled Then
            mskOrgCode(1).SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
   End If
   
  
   If Not LoadData Then
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub cmdExit_Click()
   Unload Me
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate(Index))
   Me.Enabled = True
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

Private Sub SETUI()
On Error GoTo ErrHandle

   cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(2).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(3).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(4).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(5).Picture = LoadResPicture("CALENDAR", 0)
   
   mskOrgCode(0).Mask = gConstOrgAddressMask
   mskOrgCode(1).Mask = gConstOrgAddressMask
   cboStatus.Clear

   cboStatus.AddItem STATUS_ALL_DESC
   cboStatus.AddItem STATUS_REPAIR_DESC
   cboStatus.AddItem STATUS_NOT_REPAIR_DESC
   cboStatus.listindex = 0
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetUI")
   err.Raise gErrhandler.LastErrNo, "SetUI", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx = New CGridEX
   Set mCArray = New CGrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯที่รับ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์ฯที่ส่ง", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ใบโอนย้าย ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่เอกสาร", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่รับ", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุรอซ่อม", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.6-01", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.6-01", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ยี่ห้อพัสดุ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขพัสดุ", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนที่ซ่อม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ปิดงาน", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าซ่อม", 3, jgexAlignRight)

   m_TotalWidth = 24

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray.init(COL.count)
   Call mCGridEx.InitObject(grdData, mCArray, , False)

   grdData.Columns(1).Width = 615
   grdData.Columns(2).Width = 1300
   grdData.Columns(3).Width = 1300
   grdData.Columns(4).Width = 1425
   grdData.Columns(5).Width = 1575
   grdData.Columns(6).Width = 1575
   grdData.Columns(7).Width = 1965
   grdData.Columns(8).Width = 1905
   grdData.Columns(9).Width = 1035
   grdData.Columns(10).Width = 1905
   grdData.Columns(11).Width = 1575
   grdData.Columns(12).Width = 1905
   grdData.Columns(13).Width = 1545
   grdData.Columns(14).Width = 1095
   grdData.Columns(15).Width = 1575
   grdData.Columns(16).Width = 1425

   mCGridEx.AutoSortColumn = False
   mCGridEx.NotColumnResize = False
   grdData.ColumnAutoResize = False
   grdData.AllowEdit = False

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   Call SelectFileDialog(cmdDialog, txtToFile)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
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

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   mScreenNo = SCREENNO(MODULE_NAME) & "-" & gCurrBudgetEquipType
   Call InitForm_Style(Me)
   Call InitGrid
   Call SETUI
   Call ClearGrid
   mOrgId(0) = gUser.ORG_ID
   mOrgCode(0) = gUser.Org_Code
   mOrgSubCode(0) = gUser.Org_SubCode
   mOrgName(0) = gUser.ORG_NAME
   mskOrgCode(0).Text = mOrgCode(0) & "-" & mOrgSubCode(0)
   txtOrgName(0).Text = mOrgName(0)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set frmEMSS381 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim status As String
   Dim i As Long
   Dim j As Long
   Dim lngSumRec As Double
   Dim lngSin As Long
   Dim lngSout As Long
   Dim cls As clsPipeData
   Dim lngRowCount As Long
   Dim sOldPartId As String
   Dim sOldOrderN As String
   Dim sOldTransId As String
   Dim count As Long
   LoadData = False
   
   
   Select Case cboStatus.Text
      Case STATUS_REPAIR_DESC: status = STATUS_REPAIR
      Case STATUS_NOT_REPAIR_DESC: status = STATUS_NOT_REPAIR
      Case STATUS_ALL_DESC: status = STATUS_ALL
      Case Else: status = ""
   End Select
   
   mCArray.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then GoTo BEFORE_EXIT
     
   If Not SASDAddVar(gSASc, lngSin, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F_ORG_CODE", Replace(Format_Org(mskOrgCode(0).Text, False), "_", "")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "T_ORG_CODE", Replace(Format_Org(mskOrgCode(1).Text, False), "_", "")) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F126_NO", Trim$(txtF126No.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F_DOC_DATE", DateDMY2YMD(mskDate(0).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "T_DOC_DATE", DateDMY2YMD(mskDate(1).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F_REC_DATE", DateDMY2YMD(mskDate(2).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "T_REC_DATE", DateDMY2YMD(mskDate(3).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F601_NO", Trim$(txtF601No.Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "F_F601_DATE", DateDMY2YMD(mskDate(4).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "T_F601_DATE", DateDMY2YMD(mskDate(5).Text)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, lngSin, "STATUS", status) Then GoTo BEFORE_EXIT


   If Not CallService(gSASc, "E4_SrhCompRepair", lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_Get(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   Set cls = New clsPipeData
   
   lngRowCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   
   Call cls.init(gSASc, ColumnPipe, lngRowCount, COL.count, lngSout)
   Call cls.SetValue(COL.TO_ORG_CODE, "TO_ORG_CODE")
   Call cls.SetValue(COL.TO_ORG_SUBCODE, "TO_ORG_SUBCODE")
   Call cls.SetValue(COL.TO_ORG_NAME, "TO_ORG_NAME")
   Call cls.SetValue(COL.FROM_ORG_CODE, "FROM_ORG_CODE")
   Call cls.SetValue(COL.FROM_ORG_SUBCODE, "FROM_ORG_SUBCODE")
   Call cls.SetValue(COL.FROM_ORG_NAME, "FROM_ORG_NAME")
   Call cls.SetValue(COL.F126_NO, "F126_NO")
   Call cls.SetValue(COL.doc_date, "DOC_DATE")
   Call cls.SetValue(COL.REC_DATE, "REC_DATE")
   Call cls.SetValue(COL.trans_id, "TRANS_ID")
   Call cls.SetValue(COL.TRANS_ORDER_N, "TRANS_ORDER_N")
   Call cls.SetValue(COL.PART_ID, "PART_ID")
   Call cls.SetValue(COL.PART_CODE, "PART_CODE")
   Call cls.SetValue(COL.PART_NAME, "PART_NAME")
   Call cls.SetValue(COL.make_code, "MAKE_CODE")
   Call cls.SetValue(COL.MAKE_NAME, "MAKE_NAME")
   Call cls.SetValue(COL.UNIT_CODE, "UNIT_CODE")
   Call cls.SetValue(COL.UNIT_SHORT_NAME, "UNIT_SHORT_NAME")
   Call cls.SetValue(COL.quantity, "QUANTITY")
   Call cls.SetValue(COL.F601_NO, "F601_NO")
   Call cls.SetValue(COL.F601_DOC_DATE, "F601_DOC_DATE")
   Call cls.SetValue(COL.F601_PART_CODE, "F601_PART_CODE")
   Call cls.SetValue(COL.F601_PART_NAME, "F601_PART_NAME")
   Call cls.SetValue(COL.F601_MAKE_CODE, "F601_MAKE_CODE")
   Call cls.SetValue(COL.F601_MAKE_NAME, "F601_MAKE_NAME")
   Call cls.SetValue(COL.F601_UNIT_CODE, "F601_UNIT_CODE")
   Call cls.SetValue(COL.F601_UNIT_SHORT_NAME, "F601_UNIT_SHORT_NAME")
   Call cls.SetValue(COL.F601_QUANTITY, "F601_QUANTITY")
   Call cls.SetValue(COL.F601_CLOSE_DATE, "F601_CLOSE_DATE")
   Call cls.SetValue(COL.F601_PRICE, "F601_PRICE")

   count = 1
   For i = 0 To lngRowCount - 1
      ReDim pData(COL.count) As String
      pData(COL.SEQ) = count
      pData(COL.TO_ORG_CODE) = cls.GetValue(COL.TO_ORG_CODE)
      pData(COL.TO_ORG_SUBCODE) = cls.GetValue(COL.TO_ORG_SUBCODE)
      pData(COL.TO_ORG_NAME) = Format_Org(pData(COL.TO_ORG_CODE) & pData(COL.TO_ORG_SUBCODE))
      pData(COL.FROM_ORG_CODE) = cls.GetValue(COL.FROM_ORG_CODE)
      pData(COL.FROM_ORG_SUBCODE) = cls.GetValue(COL.FROM_ORG_SUBCODE)
      pData(COL.FROM_ORG_NAME) = Format_Org(pData(COL.FROM_ORG_CODE) & pData(COL.FROM_ORG_SUBCODE))
      pData(COL.F126_NO) = cls.GetValue(COL.F126_NO)
      pData(COL.doc_date) = ThaiDate(cls.GetValue(COL.doc_date))
      pData(COL.REC_DATE) = ThaiDate(cls.GetValue(COL.REC_DATE))
      pData(COL.trans_id) = cls.GetValue(COL.trans_id)
      pData(COL.TRANS_ORDER_N) = cls.GetValue(COL.TRANS_ORDER_N)
      pData(COL.PART_ID) = cls.GetValue(COL.PART_ID)
      pData(COL.PART_CODE) = cls.GetValue(COL.PART_CODE)
      pData(COL.PART_NAME) = cls.GetValue(COL.PART_NAME)
      pData(COL.make_code) = cls.GetValue(COL.make_code)
      pData(COL.MAKE_NAME) = cls.GetValue(COL.MAKE_NAME)
      pData(COL.UNIT_CODE) = cls.GetValue(COL.UNIT_CODE)
      pData(COL.UNIT_SHORT_NAME) = cls.GetValue(COL.UNIT_SHORT_NAME)
      pData(COL.quantity) = cls.GetValue(COL.quantity)
      pData(COL.F601_NO) = cls.GetValue(COL.F601_NO)
      pData(COL.F601_DOC_DATE) = ThaiDate(cls.GetValue(COL.F601_DOC_DATE))
      pData(COL.F601_PART_CODE) = cls.GetValue(COL.F601_PART_CODE)
      pData(COL.F601_PART_NAME) = cls.GetValue(COL.F601_PART_NAME)
      pData(COL.F601_MAKE_CODE) = cls.GetValue(COL.F601_MAKE_CODE)
      pData(COL.F601_MAKE_NAME) = cls.GetValue(COL.F601_MAKE_NAME)
      pData(COL.F601_UNIT_CODE) = cls.GetValue(COL.F601_UNIT_CODE)
      pData(COL.F601_UNIT_SHORT_NAME) = cls.GetValue(COL.F601_UNIT_SHORT_NAME)
      pData(COL.F601_QUANTITY) = cls.GetValue(COL.F601_QUANTITY)
      pData(COL.F601_CLOSE_DATE) = ThaiDate(cls.GetValue(COL.F601_CLOSE_DATE))
      pData(COL.F601_PRICE) = Format_Number(cls.GetValue(COL.F601_PRICE))
      
      If sOldPartId = pData(COL.PART_ID) And sOldOrderN = pData(COL.TRANS_ORDER_N) And sOldTransId = pData(COL.trans_id) Then
         sOldOrderN = pData(COL.TRANS_ORDER_N)
         sOldPartId = pData(COL.PART_ID)
         sOldTransId = pData(COL.trans_id)
         For j = 0 To COL.F601_NO - 1
            pData(j) = " "
         Next j
      Else
         sOldOrderN = pData(COL.TRANS_ORDER_N)
         sOldPartId = pData(COL.PART_ID)
         sOldTransId = pData(COL.trans_id)
         count = count + 1
      End If
      
      
      mCArray.Add pData
   Next i
   
   mCGridEx.Rebind
   cmdPrint.Enabled = True
   LoadData = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function


Private Sub mskDate_Change(Index As Integer)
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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim IsFromSetFocus As Boolean
   ValidateData = False
   Dim i As Long
      
      
   If Not Global_Validate_OrgCode_FromTo(mskOrgCode(0), mskOrgCode(1), txtOrgName(0), txtOrgName(1), False, IsFromSetFocus) Then
      mLock.UnlockUI
      If IsFromSetFocus Then
         If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus
      Else
         If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   For i = 0 To mskDate.count - 1
      If Not Validate_Date(mskDate(i).Text, False, , lblDate(i).Caption, , False) Then
         mLock.UnlockUI
         If mskDate(i).Enabled Then mskDate(i).SetFocus
         GoTo BEFORE_EXIT
      End If
   Next i
   
   If Not ValidateDateFromTo(mskDate(0).Text, mskDate(1).Text, lblDate(0).Caption, lblDate(1).Caption, False) Then
      mLock.UnlockUI
      If mskDate(0).Enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not ValidateDateFromTo(mskDate(2).Text, mskDate(3).Text, lblDate(2).Caption, lblDate(3).Caption, False) Then
      mLock.UnlockUI
      If mskDate(2).Enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not ValidateDateFromTo(mskDate(4).Text, mskDate(5).Text, lblDate(4).Caption, lblDate(5).Caption, False) Then
      mLock.UnlockUI
      If mskDate(4).Enabled Then mskDate(4).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Function

Private Sub mskMachineID_Change()
On Error GoTo ErrHandle


   Call ClearGrid
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change(Index As Integer)
   On Error GoTo ErrHandle
   txtOrgName(Index).Text = ""
   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_GotFocus(Index As Integer)
   On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskOrgCode(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyPress(Index As Integer, KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ValidateOrgCode(Index) Then
      GoTo BEFORE_EXIT
   End If
   If Not GetOrg(Index) Then
      Me.Enabled = True
      If mskOrgCode(Index).Enabled Then
         mskOrgCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   Me.Enabled = True
   If mskOrgCode(Index).Enabled Then
      Call SetHighLightMaskEdBox(mskOrgCode(Index))
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function GetOrg(Index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   Dim strData As String
   Dim mServiceName As String
   Dim strOrgCode As String
   Dim strOrgSubCode As String
   Dim strTemp As String

   GetOrg = False

   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
   strTemp = ReplaceMask(mskOrgCode(Index).Text)
   strOrgCode = Left$(strTemp, 3)
   If Len(strTemp) = 5 Then
      strOrgSubCode = Right$(strTemp, 2)
   Else
      strOrgSubCode = "00"
      mskOrgCode(Index).Text = strOrgCode & "-" & strOrgSubCode
   End If
   
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", strOrgCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", strOrgSubCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
   
   mServiceName = "E1_GetOrg"
   If Not CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Get(gSASc, rcode, , , , "หน่วยงาน") Then
      GoTo BEFORE_EXIT
   End If
   strData = SASDGetValue(gSASc, rcode, "ORG_NAME")
   txtOrgName(Index).Text = strData
   GetOrg = True
BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg")
   err.Raise gErrhandler.LastErrNo, "GetOrg", gErrhandler.LastErrMsg
End Function


Private Function ValidateOrgCode(Index As Integer) As Boolean
On Error GoTo ErrHandle

   Dim strOrg As String
   Dim strCaption As String
   
   ValidateOrgCode = False
      
   If Index = 0 Then
      strCaption = "จากหน่วยงาน"
   Else
      strCaption = "ถึงหน่วยงาน"
   End If
   
   If Index <> 0 And mskOrgCode(Index).Text = gConstOrgAddressFormat Then
      ValidateOrgCode = True
      GoTo BEFORE_EXIT
   End If
   
   If mskOrgCode(Index).Text = gConstOrgAddressFormat Then
      MsgBox GetMsg(Missing_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode(Index).Enabled Then
         mskOrgCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   strOrg = ReplaceMask(mskOrgCode(Index).Text)
   If Len(strOrg) <> 3 And Len(strOrg) <> 5 Then
      MsgBox GetMsg(Invalid_Data, strCaption), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If mskOrgCode(Index).Enabled Then
         mskOrgCode(Index).SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateOrgCode = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateOrgCode")
   err.Raise gErrhandler.LastErrNo, "ValidateOrgCode", gErrhandler.LastErrMsg
End Function


Private Sub txtF126No_Click()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF126No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtF601No_Click()
On Error GoTo ErrHandle

   Call ClearGrid
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF601No_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
