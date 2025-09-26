VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS315 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6960
   ClientLeft      =   1665
   ClientTop       =   2220
   ClientWidth     =   11715
   LinkTopic       =   "Form1"
   ScaleHeight     =   6960
   ScaleWidth      =   11715
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6855
      Left            =   0
      TabIndex        =   33
      Top             =   0
      Width           =   11655
      Begin VB.Frame fraToFile 
         Appearance      =   0  'Flat
         BackColor       =   &H00FFFFFF&
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   3780
         TabIndex        =   27
         Top             =   6300
         Width           =   6525
         Begin MSComDlg.CommonDialog cmdDialog 
            Left            =   2550
            Top             =   90
            _ExtentX        =   847
            _ExtentY        =   847
            _Version        =   393216
         End
         Begin EMS.SmartTextBox txtToFile 
            Height          =   315
            Left            =   1140
            TabIndex        =   29
            Top             =   150
            Width           =   4815
            _ExtentX        =   8493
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
         Begin VB.CheckBox chkToFile 
            BackColor       =   &H00FFFFFF&
            Caption         =   "นำลง File "
            Height          =   285
            Left            =   150
            TabIndex        =   28
            Top             =   150
            Width           =   975
         End
         Begin VB.CommandButton cmdToFile 
            Caption         =   "..."
            Enabled         =   0   'False
            Height          =   345
            Left            =   6000
            TabIndex        =   30
            TabStop         =   0   'False
            Top             =   120
            Width           =   375
         End
      End
      Begin VB.Frame fraEng2 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   795
         Left            =   120
         TabIndex        =   44
         Top             =   5970
         Width           =   7455
         Begin VB.CommandButton cmdPrint 
            Caption         =   "พิมพ์"
            Height          =   300
            Left            =   2520
            TabIndex        =   24
            Top             =   480
            Width           =   1100
         End
         Begin VB.CommandButton cmdSalaryChange 
            Caption         =   "ปรับเงินเดือน"
            Height          =   300
            Left            =   1140
            TabIndex        =   23
            Top             =   480
            Width           =   1335
         End
         Begin VB.CommandButton cmdAdd 
            Caption         =   "เพิ่ม"
            Height          =   300
            Left            =   0
            TabIndex        =   19
            Top             =   0
            Width           =   1100
         End
         Begin VB.CommandButton cmdEdit 
            Caption         =   "แก้ไข"
            Height          =   300
            Left            =   1140
            TabIndex        =   20
            Top             =   0
            Width           =   1100
         End
         Begin VB.CommandButton cmdDelete 
            Caption         =   "ลบ"
            Height          =   300
            Left            =   2280
            TabIndex        =   21
            Top             =   0
            Width           =   1100
         End
         Begin VB.CommandButton cmdSave 
            Caption         =   "บันทึก"
            Height          =   300
            Left            =   5220
            TabIndex        =   25
            Top             =   0
            Width           =   1100
         End
         Begin VB.CommandButton cmdCancel 
            Caption         =   "ยกเลิก"
            Height          =   300
            Left            =   6360
            TabIndex        =   26
            Top             =   0
            Width           =   1100
         End
         Begin VB.CommandButton cmdSearch 
            Caption         =   "ค้นหา"
            Height          =   300
            Left            =   0
            TabIndex        =   22
            Top             =   480
            Width           =   1100
         End
      End
      Begin GridEX20.GridEX grdData 
         Height          =   3495
         Left            =   120
         TabIndex        =   10
         Top             =   360
         Width           =   7455
         _ExtentX        =   13150
         _ExtentY        =   6165
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         MethodHoldFields=   -1  'True
         AllowColumnDrag =   0   'False
         AllowEdit       =   0   'False
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   9
         Column(1)       =   "frmEMSS315.frx":0000
         Column(2)       =   "frmEMSS315.frx":0124
         Column(3)       =   "frmEMSS315.frx":0234
         Column(4)       =   "frmEMSS315.frx":032C
         Column(5)       =   "frmEMSS315.frx":0428
         Column(6)       =   "frmEMSS315.frx":052C
         Column(7)       =   "frmEMSS315.frx":062C
         Column(8)       =   "frmEMSS315.frx":0730
         Column(9)       =   "frmEMSS315.frx":0834
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS315.frx":0940
         FormatStyle(2)  =   "frmEMSS315.frx":0A9C
         FormatStyle(3)  =   "frmEMSS315.frx":0B4C
         FormatStyle(4)  =   "frmEMSS315.frx":0C00
         FormatStyle(5)  =   "frmEMSS315.frx":0CD8
         FormatStyle(6)  =   "frmEMSS315.frx":0D90
         ImageCount      =   0
         PrinterProperties=   "frmEMSS315.frx":0E70
      End
      Begin VB.Frame fraEng1 
         BackColor       =   &H00FFFFFF&
         Height          =   2055
         Left            =   120
         TabIndex        =   32
         Top             =   3840
         Width           =   7455
         Begin VB.CommandButton cmdDateStart 
            Height          =   300
            Left            =   6780
            Style           =   1  'Graphical
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   600
            Width           =   300
         End
         Begin VB.CheckBox chkStatus 
            BackColor       =   &H00FFFFFF&
            Caption         =   "ใช้"
            Height          =   255
            Left            =   4320
            TabIndex        =   17
            Top             =   960
            Value           =   1  'Checked
            Width           =   615
         End
         Begin EMS.SmartTextBox txtPersonalName 
            Height          =   315
            Left            =   2160
            TabIndex        =   13
            Top             =   600
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   100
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
         Begin EMS.SmartTextBox txtRemark 
            Height          =   585
            Left            =   2160
            TabIndex        =   18
            Top             =   1320
            Width           =   5055
            _ExtentX        =   8916
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   250
            MultiLine       =   -1  'True
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox txtPersonalSname 
            Height          =   315
            Left            =   2160
            TabIndex        =   16
            Top             =   960
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   100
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
         Begin MSMask.MaskEdBox mskPersonalID 
            Height          =   300
            Left            =   2160
            TabIndex        =   11
            Top             =   240
            Width           =   1635
            _ExtentX        =   2884
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            Enabled         =   0   'False
            MaxLength       =   17
            Mask            =   "#-####-#####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtSalaryStart 
            Height          =   315
            Left            =   5640
            TabIndex        =   12
            Top             =   240
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   17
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
         Begin MSMask.MaskEdBox mskDateStart 
            Height          =   300
            Left            =   5640
            TabIndex        =   14
            Top             =   600
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDateStart 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่เริ่มงาน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4320
            TabIndex        =   43
            Top             =   600
            Width           =   1335
         End
         Begin VB.Label lblSalaryStart 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เงินเดือนเริ่มงาน"
            ForeColor       =   &H00FF0000&
            Height          =   255
            Left            =   4320
            TabIndex        =   38
            Top             =   240
            Width           =   1215
         End
         Begin VB.Label lblPersonalID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่บัตรประจำตัวประชาชน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   0
            TabIndex        =   42
            Top             =   240
            Width           =   2055
         End
         Begin VB.Label lblPersonalFirstName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "นามสกุล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1440
            TabIndex        =   41
            Top             =   960
            Width           =   615
         End
         Begin VB.Label lblPersonalName 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ชื่อ"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   1800
            TabIndex        =   40
            Top             =   600
            Width           =   255
         End
         Begin VB.Label lblNote 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเหตุ"
            Height          =   375
            Left            =   1320
            TabIndex        =   39
            Top             =   1320
            Width           =   735
         End
      End
      Begin VB.Frame fraSalary 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ข้อมูลเงินเดือน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   6165
         Left            =   7680
         TabIndex        =   34
         Top             =   120
         Width           =   3855
         Begin VB.CommandButton cmdCancel2 
            Caption         =   "ยกเลิก"
            Height          =   300
            Left            =   2010
            TabIndex        =   9
            Top             =   5820
            Width           =   1100
         End
         Begin VB.CommandButton cmdSave2 
            Caption         =   "บันทึก"
            Height          =   300
            Left            =   870
            TabIndex        =   8
            Top             =   5820
            Width           =   1100
         End
         Begin VB.CommandButton cmdDelete2 
            Caption         =   "ลบ"
            Height          =   300
            Left            =   2640
            TabIndex        =   7
            Top             =   5460
            Width           =   1100
         End
         Begin VB.CommandButton cmdEdit2 
            Caption         =   "แก้ไข"
            Height          =   300
            Left            =   1290
            TabIndex        =   6
            Top             =   5460
            Width           =   1100
         End
         Begin VB.CommandButton cmdAdd2 
            Caption         =   "เพิ่ม"
            Height          =   300
            Left            =   150
            TabIndex        =   5
            Top             =   5460
            Width           =   1100
         End
         Begin VB.Frame Frame2 
            BackColor       =   &H00FFFFFF&
            Height          =   1275
            Left            =   120
            TabIndex        =   1
            Top             =   4140
            Width           =   3615
            Begin MSMask.MaskEdBox mskDate 
               Height          =   300
               Left            =   1560
               TabIndex        =   3
               Top             =   720
               Width           =   1095
               _ExtentX        =   1931
               _ExtentY        =   529
               _Version        =   393216
               Appearance      =   0
               MaxLength       =   10
               Mask            =   "##/##/####"
               PromptChar      =   "_"
            End
            Begin VB.CommandButton cmdDate 
               Height          =   300
               Left            =   2700
               Style           =   1  'Graphical
               TabIndex        =   4
               TabStop         =   0   'False
               Top             =   720
               Width           =   300
            End
            Begin EMS.SmartTextBox txtSalaryRate 
               Height          =   315
               Left            =   1560
               TabIndex        =   2
               Top             =   360
               Width           =   1695
               _ExtentX        =   2990
               _ExtentY        =   556
               Alignment       =   1
               BorderStyle     =   0
               BorderColor     =   0
               DisableBackColor=   14936298
               DisableForeColor=   0
               InputStyle      =   3
               MaxValue        =   0
               MaxLength       =   17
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
            Begin VB.Label lblSalaryRate 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "อัตราเงินเดือน"
               ForeColor       =   &H00FF0000&
               Height          =   375
               Left            =   240
               TabIndex        =   36
               Top             =   360
               Width           =   1335
            End
            Begin VB.Label lblDate 
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ปรับเงินเดือน"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Left            =   240
               TabIndex        =   35
               Top             =   720
               Width           =   1335
            End
         End
         Begin GridEX20.GridEX grdData2 
            Height          =   3915
            Left            =   120
            TabIndex        =   0
            Top             =   240
            Width           =   3615
            _ExtentX        =   6376
            _ExtentY        =   6906
            Version         =   "2.0"
            BoundColumnIndex=   ""
            ReplaceColumnIndex=   ""
            EmptyRows       =   -1  'True
            MethodHoldFields=   -1  'True
            AllowColumnDrag =   0   'False
            AllowEdit       =   0   'False
            GroupByBoxVisible=   0   'False
            DataMode        =   99
            ColumnHeaderHeight=   285
            IntProp1        =   0
            IntProp2        =   0
            IntProp7        =   0
            ColumnsCount    =   6
            Column(1)       =   "frmEMSS315.frx":1048
            Column(2)       =   "frmEMSS315.frx":1168
            Column(3)       =   "frmEMSS315.frx":1268
            Column(4)       =   "frmEMSS315.frx":1368
            Column(5)       =   "frmEMSS315.frx":146C
            Column(6)       =   "frmEMSS315.frx":1570
            FormatStylesCount=   6
            FormatStyle(1)  =   "frmEMSS315.frx":167C
            FormatStyle(2)  =   "frmEMSS315.frx":17D8
            FormatStyle(3)  =   "frmEMSS315.frx":1888
            FormatStyle(4)  =   "frmEMSS315.frx":193C
            FormatStyle(5)  =   "frmEMSS315.frx":1A14
            FormatStyle(6)  =   "frmEMSS315.frx":1ACC
            ImageCount      =   0
            PrinterProperties=   "frmEMSS315.frx":1BAC
         End
      End
      Begin VB.CommandButton cmdExit 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ออก"
         Height          =   300
         Left            =   10440
         TabIndex        =   31
         Top             =   6420
         Width           =   1100
      End
      Begin VB.Shape Shape1 
         Height          =   6855
         Left            =   0
         Top             =   0
         Width           =   11655
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ข้อมูลรายชื่อช่างในศูนย์เครื่องจักรกล"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   195
         Left            =   120
         TabIndex        =   37
         Top             =   120
         Width           =   2790
      End
   End
End
Attribute VB_Name = "frmEMSS315"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const CONST_COL_COUNT = 13
Private Const CONST_NO = 0
Private Const CONST_CARD_ID = 1
Private Const CONST_FIRSTNAME = 2
Private Const CONST_LASTNAME = 3
Private Const CONST_STATUS = 4
Private Const CONST_REMARK = 5
Private Const CONST_CREATE_USER = 6
Private Const CONST_CREATE_DATE = 7
Private Const CONST_UPDATE_USER = 8
Private Const CONST_UPDATE_DATE = 9
Private Const CONST_ENGINEER_ID = 10
Private Const CONST_STATUS_ID = 11

Private Const CONST_COL_COUNT_S = 13
Private Const CONST_DATE_S = 0
Private Const CONST_SALARY = 1
Private Const CONST_CREATE_USER_S = 2
Private Const CONST_CREATE_DATE_S = 3
Private Const CONST_UPDATE_USER_S = 4
Private Const CONST_UPDATE_DATE_S = 5

Private mCArray1 As CgrdArray
Private mCGridEx1 As CGridEX
Private mCArray2 As CgrdArray
Private mCGridEx2 As CGridEX

Private mMode As Enum_ScrMode
Private mMode2 As Enum_ScrMode
Private mEngineerCount As Long
Private mSalaryCount As Long

Private mScreenNo As String
Private Const MODULE_NAME = "frmEMSS315"
Private mLock As New clsLockUI
Private Const TITLE_NAME = "บันทึกรายชื่อช่าง/เงินเดือน"
Dim mavarData() As Variant
Dim mRowCount As Long
Private mOfficerID As String

'###############################################
'##                                          Form Event                                                  ##
'###############################################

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

   If Not mLock.LockUI Then
      Exit Sub
   End If

   mScreenNo = SCREENNO(MODULE_NAME) & "-P"
   Me.tag = mScreenNo
   cmdAdd.tag = "E-ADD"
   cmdEdit.tag = "E-EDIT"
   cmdDelete.tag = "E-DELETE"
   cmdAdd2.tag = "S-ADD"
   cmdEdit2.tag = "S-EDIT"
   cmdDelete2.tag = "S-DELETE"
   cmdSearch.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdSalaryChange.tag = "EMSS3152-P"

   Call InitForm_Style(Me)
   Call InitGrid1
   Call InitGrid2
   cmdDateStart.Picture = LoadResPicture("CALENDAR", 0)
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
   mskPersonalID.Mask = gConstCardIDMask
   mskPersonalID.Text = gConstCardIDFormat
   
   If Not ListEngineer Then
      GoTo BEFORE_EXIT
   End If
   
   If mEngineerCount > 0 Then
      mMode = Ready
   End If
   
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call FillData1
   
   If mSalaryCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   
   Call SetMode2
   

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
   Set frmEMSS315 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   
   Dim Frm As frmEMSS_305
   Dim blnSelect As Boolean
   Dim strServiceOption As String
   
   Set Frm = New frmEMSS_305
   Frm.SetServiceOption = "2"
   Frm.show vbModal
   blnSelect = Frm.gSelect
   
   If blnSelect Then
      mMode = Add
      Call SetMode(Me, mMode)
      Call SetLocalMode
      
      mskPersonalID.Text = Frm.CardID
      txtPersonalName.Text = Frm.FirstName
      txtPersonalSname.Text = Frm.LastName
      mOfficerID = Frm.OfficerID
   End If
   
   Unload Frm

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   If mEngineerCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call FillData1
   
   Me.enabled = True
   If grdData.enabled Then
      grdData.SetFocus
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   mMode = Edit
   Call SetMode(Me, mMode)
   Call SetLocalMode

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

   If cmdCancel.Visible Or cmdCancel2.Visible Then
      GoTo BEFORE_EXIT
   End If
   Unload Me
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSalaryChange_Click()
On Error GoTo ErrHandle

   If MsgBox("ต้องการบันทึกเงินเดือน" & vbCrLf & "แบบหลายคนใช่หรือไม่", vbYesNo + vbQuestion, MSG_TITLE_QUESTION) = vbYes Then
      Call Openform_Child(frmEMSS3152, , True)
      frmEMSS3152.mskDate.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSalaryChange_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim strID As String

   If Not ValidateEngineer Then
      GoTo BEFORE_EXIT
   End If

   If mMode = Add Then
      If Not InsertEngineer Then
         GoTo BEFORE_EXIT
      End If
      strID = mskPersonalID.Text
   ElseIf mMode = Edit Then
      If Not UpdateEngineer Then
         GoTo BEFORE_EXIT
      End If
      strID = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_ENGINEER_ID)
   End If

   If Not ListEngineer Then
      GoTo BEFORE_EXIT
   End If

   Call SetFocusGrid1(mMode, strID)

   If mEngineerCount > 0 Then
      mMode = Ready
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   Call FillData1
   
   Me.enabled = True
   If grdData.enabled Then
      grdData.SetFocus
   End If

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

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Dim lngRow As Long
   
   If MsgBox(GetMsg(Delete_Data_Confirm, "รายชื่อช่าง"), vbQuestion + vbYesNo + vbDefaultButton2, , MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   lngRow = grdData.RowIndex(grdData.row)
   
   If Not DeleteEngineer Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListEngineer Then
      GoTo BEFORE_EXIT
   End If
   
   If mEngineerCount > 0 Then
      mMode = Ready
      grdData.row = lngRow
   Else
      mMode = Initial
   End If
   Call SetMode(Me, mMode)
   Call SetLocalMode
   
   Call FillData1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If cmdDelete.enabled And cmdDelete.Visible Then
      cmdDelete.SetFocus
   End If
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim lngRow As Long

   If MsgBox(GetMsg(Delete_Data_Confirm, "เงินเดือน"), vbQuestion + vbYesNo + vbDefaultButton2, , MSG_TITLE_QUESTION) = vbNo Then
      GoTo BEFORE_EXIT
   End If
   
   lngRow = grdData2.RowIndex(grdData2.row)

   If Not DeleteSalary Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ListSalary Then
      GoTo BEFORE_EXIT
   End If
   
   If mSalaryCount > 0 Then
      mMode2 = Ready
      grdData2.row = lngRow
   Else
      mMode2 = Initial
   End If
   Call SetMode2

   FillData2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   
   If cmdDelete2.enabled And cmdDelete2.Visible Then
      cmdDelete2.SetFocus
   End If
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete2_Click")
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
   
   Dim Frm As frmEMSS315p
   Set Frm = New frmEMSS315p
   Frm.FlagToFile = IIf(chkToFile.value, "True", "False")
   Frm.PathName = Trim$(txtToFile.Text)
   Frm.show vbModal
   
   Unload Frm
   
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
   
   Dim Frm As frmEMSS_305
   Dim blnSelect As Boolean
   Dim strID As String
   Dim strName As String
   Dim strSName As String
   Dim strServiceOption As String
   
   Set Frm = New frmEMSS_305
   Frm.SetServiceOption = "1"
   Frm.show vbModal
   blnSelect = Frm.gSelect
   strID = Frm.CardID
   strName = Frm.FirstName
   strSName = Frm.LastName
   Unload Frm
   
   If blnSelect Then
      Call SetFocusGrid1(Add, strID)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAdd2_Click()
On Error GoTo ErrHandle

   mMode2 = Add
   Call SetMode2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit2_Click()
On Error GoTo ErrHandle

   mMode2 = Edit
   Call SetMode2
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave2_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Dim strDate As String

   If Not ValidateSalary Then
      GoTo BEFORE_EXIT
   End If
   
   If mMode2 = Add Then
      If Not InsertSalary Then
         GoTo BEFORE_EXIT
      End If
      'strDate = mskDate.Text
   ElseIf mMode2 = Edit Then
      If Not UpdateSalary Then
         GoTo BEFORE_EXIT
      End If
      'strDate = mCArray2.data(grdData2.RowIndex(grdData2.Row), CONST_DATE_S)
   End If
   
    strDate = mskDate.Text
   
   If Not ListSalary Then
      GoTo BEFORE_EXIT
   End If
   
   Call SetFocusGrid2(mMode2, strDate)
   
   If mSalaryCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetMode2
   Call FillData2
   
   Me.enabled = True
   If grdData2.enabled Then
      grdData2.SetFocus
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCancel2_Click()
On Error GoTo ErrHandle

   If mSalaryCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetMode2
   Call FillData2
   
   Me.enabled = True
   If grdData2.enabled Then
      grdData2.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel2_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call SelectFile
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdToFile_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDate)
   With mskDate
      If .enabled And .Visible Then
         .SetFocus
      End If
   End With

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDateStart_Click()
On Error GoTo ErrHandle

   Call ClickCalendar(mskDateStart)
   With mskDateStart
      If .enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDateStart_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                     Common Event                                               ##
'###############################################

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = CHK_TRUE Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & mScreenNo & ".csv"
   Else
      cmdToFile.enabled = False
      txtToFile.Locked = True
      txtToFile.Text = ""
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

Private Sub mskDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDateStart_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightMaskEdBox(mskDateStart)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDateStart_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskPersonalID_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskPersonalID)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskPersonalID_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPersonalName_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtPersonalName)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPersonalName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtPersonalSname_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtPersonalSname)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtPersonalSname_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtRemark)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSalaryRate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSalaryRate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSalaryRate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSalaryRate_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtSalaryRate.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSalaryRate_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSalaryStart_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtSalaryStart)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSalaryStart_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtSalaryStart_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle

   KeyAscii = FloatKey(KeyAscii, txtSalaryStart.Text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtSalaryStart_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData1

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData2_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call FillData2

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "grdData2_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Function DeleteEngineer() As Boolean
On Error GoTo ErrHandle
   
   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strID As String

   DeleteEngineer = False
   
   strServiceName = "E3_DelEngineer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_ENGINEER_ID)
   If Not SASDAddVar(gSASc, lngSin, "ENGINEER_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   DeleteEngineer = True
   
BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteEngineer")
   err.Raise gErrhandler.LastErrNo, "DeleteEngineer", gErrhandler.LastErrMsg
End Function

Private Function DeleteSalary() As Boolean
On Error GoTo ErrHandle

   Dim strServiceName As String
   Dim strRetMsg As String
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strID As String
   Dim strDate As String

   DeleteSalary = False
   
   strServiceName = "E3_DelSalary"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_ENGINEER_ID)
   If Not SASDAddVar(gSASc, lngSin, "ENGINEER_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   strDate = mCArray2.Data(grdData2.RowIndex(grdData2.row), CONST_DATE_S)
   If Not SASDAddVar(gSASc, lngSin, "START_DATE", DateDMY2YMD(strDate)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Delete(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

'   If Not SASDFree(gSASc, lngSin) Then
'      GoTo BEFORE_EXIT
'   End If
   
   DeleteSalary = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteSalary")
   err.Raise gErrhandler.LastErrNo, "DeleteSalary", gErrhandler.LastErrMsg
End Function

Private Sub SelectFile()
On Error GoTo ErrHandle

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.FILTER = "CSV (*.csv)|*.csv"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   If Trim$(cmdDialog.FileName) <> "" Then
      txtToFile.Text = cmdDialog.FileName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

Private Function InsertEngineer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String

   InsertEngineer = False
   
   strServiceName = "E3_InsEngineer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   
   If Not SASDAddVar(gSASc, lngSin, "OFFICER_ID", mOfficerID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "START_DATE", DateDMY2YMD(Trim$(mskDateStart.Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SALARY", Trim$(txtSalaryStart.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkStatus = 1 Then
      strStatus = "Y"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

'   If Not SASDFree(gSASc, lngSin) Then
'      GoTo BEFORE_EXIT
'   End If

   InsertEngineer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertEngineer")
   err.Raise gErrhandler.LastErrNo, "InsertEngineer", gErrhandler.LastErrMsg
End Function

Private Function UpdateEngineer() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strID As String

   UpdateEngineer = False
   
   strServiceName = "E3_UpdEngineer"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_ENGINEER_ID)

   If Not SASDAddVar(gSASc, lngSin, "ENGINEER_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "REMARK", Trim$(txtRemark.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If chkStatus = 1 Then
      strStatus = "Y"
   Else
      strStatus = "N"
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "STATUS", strStatus) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   UpdateEngineer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateEngineer")
   err.Raise gErrhandler.LastErrNo, "UpdateEngineer", gErrhandler.LastErrMsg
End Function

Private Function InsertSalary() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strID As String

   InsertSalary = False
   
   strServiceName = "E3_InsSalary"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   strID = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_ENGINEER_ID)
   If Not SASDAddVar(gSASc, lngSin, "ENGINEER_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "START_DATE", DateDMY2YMD(Trim$(mskDate.Text))) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SALARY", Format$(Trim$(txtSalaryRate.Text), "0.00")) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Insert(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

'   If Not SASDFree(gSASc, lngSin) Then
'      GoTo BEFORE_EXIT
'   End If
   
   InsertSalary = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "InsertSalary")
   err.Raise gErrhandler.LastErrNo, "InsertSalary", gErrhandler.LastErrMsg
End Function

Private Function UpdateSalary() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strStatus As String
   Dim strID As String
   Dim strDate As String

   UpdateSalary = False
   
   strServiceName = "E3_UpdSalary"
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   strID = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_ENGINEER_ID)
   If Not SASDAddVar(gSASc, lngSin, "ENGINEER_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   strDate = mCArray2.Data(grdData2.RowIndex(grdData2.row), CONST_DATE_S)
   If Not SASDAddVar(gSASc, lngSin, "OLD_START_DATE", DateDMY2YMD(strDate)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "NEW_START_DATE", DateDMY2YMD(mskDate.Text)) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSASc, lngSin, "SALARY", Format$(Trim$(txtSalaryRate.Text), "0.00")) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDShow_Return_Update(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDFree(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   UpdateSalary = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "UpdateSalary")
   err.Raise gErrhandler.LastErrNo, "UpdateSalary", gErrhandler.LastErrMsg
End Function

Private Function ListEngineer() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim pData() As String
   Dim aStart() As Long
   Dim aString() As String
   Dim aEof() As Boolean

   ListEngineer = False
   
   strServiceName = "E3_LstEngineer"
   
   mCArray1.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSASc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mEngineerCount = val(gSASc.SASDGetValue(lngSout, "ROW_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   ReDim aStart(CONST_COL_COUNT - 1) As Long
   ReDim aString(CONST_COL_COUNT - 1) As String
   ReDim aEof(CONST_COL_COUNT - 1) As Boolean
   
   For i = 0 To CONST_COL_COUNT - 1
      aStart(i) = 1
   Next i
   
   aString(CONST_ENGINEER_ID) = SASDGetValue(gSASc, lngSout, "ENGINEER_ID")
   aString(CONST_CARD_ID) = SASDGetValue(gSASc, lngSout, "CARD_ID")
   aString(CONST_FIRSTNAME) = SASDGetValue(gSASc, lngSout, "FIRSTNAME")
   aString(CONST_LASTNAME) = SASDGetValue(gSASc, lngSout, "LASTNAME")
   aString(CONST_REMARK) = SASDGetValue(gSASc, lngSout, "REMARK")
   aString(CONST_STATUS) = SASDGetValue(gSASc, lngSout, "STATUS")
   aString(CONST_CREATE_USER) = SASDGetValue(gSASc, lngSout, "CREATE_USER")
   aString(CONST_CREATE_DATE) = SASDGetValue(gSASc, lngSout, "CREATE_DATETIME")
   aString(CONST_UPDATE_USER) = SASDGetValue(gSASc, lngSout, "UPDATE_USER")
   aString(CONST_UPDATE_DATE) = SASDGetValue(gSASc, lngSout, "UPDATE_DATETIME")
   
   For i = 0 To mEngineerCount - 1
   
      pData(CONST_NO) = CStr(i) + 1
      pData(CONST_CARD_ID) = FormatMask(GetParam(aString(CONST_CARD_ID), aStart(CONST_CARD_ID), aEof(CONST_CARD_ID)), gConstCardIDMask)
      pData(CONST_FIRSTNAME) = GetParam(aString(CONST_FIRSTNAME), aStart(CONST_FIRSTNAME), aEof(CONST_FIRSTNAME))
      pData(CONST_LASTNAME) = GetParam(aString(CONST_LASTNAME), aStart(CONST_LASTNAME), aEof(CONST_LASTNAME))
      pData(CONST_STATUS) = GetParam(aString(CONST_STATUS), aStart(CONST_STATUS), aEof(CONST_STATUS))
      pData(CONST_REMARK) = GetParam(aString(CONST_REMARK), aStart(CONST_REMARK), aEof(CONST_REMARK))

      pData(CONST_CREATE_USER) = GetParam(aString(CONST_CREATE_USER), aStart(CONST_CREATE_USER), aEof(CONST_CREATE_USER))
      pData(CONST_CREATE_DATE) = UserDateToThai(GetParam(aString(CONST_CREATE_DATE), aStart(CONST_CREATE_DATE), aEof(CONST_CREATE_DATE)))
      pData(CONST_UPDATE_USER) = GetParam(aString(CONST_UPDATE_USER), aStart(CONST_UPDATE_USER), aEof(CONST_UPDATE_USER))
      pData(CONST_UPDATE_DATE) = UserDateToThai(GetParam(aString(CONST_UPDATE_DATE), aStart(CONST_UPDATE_DATE), aEof(CONST_UPDATE_DATE)))
      
      pData(CONST_ENGINEER_ID) = GetParam(aString(CONST_ENGINEER_ID), aStart(CONST_ENGINEER_ID), aEof(CONST_ENGINEER_ID))
      pData(CONST_STATUS_ID) = GetParam(aString(CONST_STATUS_ID), aStart(CONST_STATUS_ID), aEof(CONST_STATUS_ID))
      
      If pData(CONST_STATUS_ID) = "Y" Then
         pData(CONST_STATUS) = gOK
      ElseIf pData(CONST_STATUS_ID) = "N" Then
         pData(CONST_STATUS) = gCancel
      End If
      
      If Not mCArray1.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
'   If Not SASDFree(gSASc, lngSin) Then
'      GoTo BEFORE_EXIT
'   End If
   
   mCGridEx1.Rebind

   ListEngineer = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListEngineer")
   err.Raise gErrhandler.LastErrNo, "ListEngineer", gErrhandler.LastErrMsg
End Function

Public Function ListSalary() As Boolean
On Error GoTo ErrHandle

   Dim i As Long
   Dim lngRow As Long
   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strID As String
   Dim pData() As String
   
   ListSalary = False
   
   strServiceName = "E3_LstSalary"
   
   mCArray2.Clear
   
   lngSin = gSASc.SASDAlloc
   
   If Not SASDClear(gSASc, lngSin) Then
      GoTo BEFORE_EXIT
   End If
   
   strID = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_ENGINEER_ID)
   
   If Not SASDAddVar(gSASc, lngSin, "ENGINEER_ID", strID) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSASc, strServiceName, lngSin, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_List(gSASc, lngSout) Then
      GoTo BEFORE_EXIT
   End If
   
   mSalaryCount = val(gSASc.SASDGetValue(lngSout, "RECORD_COUNT"))
   ReDim pData(CONST_COL_COUNT - 1) As String
   
   For i = 1 To mSalaryCount
   
      lngRow = i - 1
   
      pData(CONST_DATE_S) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "START_DATE", lngRow))
      pData(CONST_SALARY) = Format$(SASDGetValue_Array(gSASc, lngSout, "SALARY", lngRow), "#,###0.00")
      pData(CONST_CREATE_USER_S) = SASDGetValue_Array(gSASc, lngSout, "CREATE_USER", lngRow)
      pData(CONST_CREATE_DATE_S) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "CREATE_DATETIME", lngRow))
      pData(CONST_UPDATE_USER_S) = SASDGetValue_Array(gSASc, lngSout, "UPDATE_USER", lngRow)
      pData(CONST_UPDATE_DATE_S) = UserDateToThai(SASDGetValue_Array(gSASc, lngSout, "UPDATE_DATETIME", lngRow))
      
      If Not mCArray2.Add(pData) Then
         GoTo BEFORE_EXIT
      End If
      
   Next i
   
'   If Not SASDFree(gSASc, lngSin) Then
'      GoTo BEFORE_EXIT
'   End If
   
   mCGridEx2.Rebind
   
   ListSalary = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ListSalary")
   err.Raise gErrhandler.LastErrNo, "ListSalary", gErrhandler.LastErrMsg
End Function

Private Sub InitGrid1()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx1 = New CGridEX
   Set mCArray1 = New CgrdArray

   Call Grid_Init_Default(grdData, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่บัตรประชาชน", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ชื่อ", 4, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "นามสกุล", 5, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ใช้/ยกเลิก", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเหตุ", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 5, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 3, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 5, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ENGINEER_ID", 0, jgexAlignCenter, jgexNoButton, , False)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "Y/N", 0, jgexAlignCenter, jgexNoButton, , False)
   
   m_TotalWidth = 20

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)
   Call mCArray1.init(CONST_COL_COUNT)
   Call mCGridEx1.InitObject(grdData, mCArray1, , False)

   mCGridEx1.ColumnFormat(CONST_NO + 1) = cfNumber
   'mCGridEx1.ColumnFormat(CONST_SALARY + 1) = cfNumber
   
   mCGridEx1.AutoSortColumn = False
   mCGridEx1.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid1")
   err.Raise gErrhandler.LastErrNo, "InitGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub InitGrid2()
On Error GoTo ErrHandle

   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Set mCGridEx2 = New CGridEX
   Set mCArray2 = New CgrdArray

   Call Grid_Init_Default(grdData2, False, True, False)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่", 2, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เงินเดือน", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้สร้าง", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่สร้าง", 3, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ผู้แก้ไข", 2, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่แก้ไข", 3, jgexAlignCenter)
   
   m_TotalWidth = 6

   Call CrateGrid(grdData2, m_GXColumns, m_TotalWidth)
   Call mCArray2.init(CONST_COL_COUNT_S)
   Call mCGridEx2.InitObject(grdData2, mCArray2, , False)
   
   'mCGridEx2.ColumnFormat(CONST_SALARY + 1) = cfNumber
   
   mCGridEx2.AutoSortColumn = False
   mCGridEx2.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid2")
   err.Raise gErrhandler.LastErrNo, "InitGrid2", gErrhandler.LastErrMsg
End Sub

Private Sub SetMode2()
On Error GoTo ErrHandle

   Select Case mMode2
      Case Initial
         grdData2.enabled = True
      
         cmdAdd2.enabled = cBoolTag(cmdAdd2.tag)
         cmdAdd2.Visible = True
         cmdEdit2.enabled = False
         cmdEdit2.Visible = False
         cmdDelete2.enabled = False
         cmdDelete2.Visible = False
         cmdSave.enabled = False
         cmdSave2.Visible = False
         cmdCancel2.enabled = False
         cmdCancel2.Visible = False
         
         txtSalaryRate.Text = ""
         mskDate.Text = "__/__/____"
         
         cmdExit.enabled = True
         cmdExit.Visible = True
         
         cmdDate.enabled = False
         txtSalaryRate.Locked = True
         mskDate.enabled = False
      
         Call RecentUse(0)
         
      Case Ready
         grdData2.enabled = True
      
         cmdAdd2.enabled = cBoolTag(cmdAdd2.tag)
         cmdAdd2.Visible = True
         cmdEdit2.enabled = cBoolTag(cmdEdit2.tag)
         cmdEdit2.Visible = True
         cmdDelete2.enabled = cBoolTag(cmdDelete2.tag)
         cmdDelete2.Visible = True
         cmdSave2.enabled = False
         cmdSave2.Visible = False
         cmdCancel2.enabled = False
         cmdCancel2.Visible = False
         
         cmdExit.enabled = True
         cmdExit.Visible = True
         
         cmdDate.enabled = False
         txtSalaryRate.Locked = True
         mskDate.enabled = False

         Call RecentUse(0)
         
      Case Add
         grdData2.enabled = False
      
         cmdAdd2.enabled = False
         cmdAdd2.Visible = True
         cmdEdit2.enabled = False
         cmdEdit2.Visible = False
         cmdDelete2.enabled = False
         cmdDelete2.Visible = False
         cmdSave2.enabled = True
         cmdSave2.Visible = True
         cmdCancel2.enabled = True
         cmdCancel2.Visible = True
       
         cmdExit.enabled = False
         cmdExit.Visible = False
         
         cmdDate.enabled = True
         txtSalaryRate.Locked = False
         mskDate.enabled = True
         
         txtSalaryRate.Text = ""
         mskDate.Text = "__/__/____"
         
         If txtSalaryRate.enabled And txtSalaryRate.Visible Then
            txtSalaryRate.SetFocus
         End If
         
         Call RecentUse(2)
         
      Case Edit
         grdData2.enabled = False
      
         cmdAdd2.enabled = False
         cmdAdd2.Visible = False
         cmdEdit2.enabled = True
         cmdEdit2.Visible = False
         cmdDelete2.enabled = False
         cmdDelete2.Visible = False
         cmdSave2.enabled = True
         cmdSave2.Visible = True
         cmdCancel2.enabled = True
         cmdCancel2.Visible = True
       
         cmdExit.enabled = False
         cmdExit.Visible = False
         
         cmdDate.enabled = True
         txtSalaryRate.Locked = False
         mskDate.enabled = True
         
         If txtSalaryRate.enabled And txtSalaryRate.Visible Then
            txtSalaryRate.SetFocus
         End If
         
         Call RecentUse(2)
         
   End Select
   
   txtSalaryRate.TabStop = Not txtSalaryRate.Locked
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetMode2")
   err.Raise gErrhandler.LastErrNo, "SetMode2", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode()
On Error GoTo ErrHandle

   If mMode = Add Then
      mskPersonalID.Text = gConstCardIDFormat
      txtSalaryStart.Text = ""
      mskDateStart.Text = gConstMskDate
      txtPersonalName.Text = ""
      txtPersonalSname.Text = ""
      txtRemark.Text = ""
      chkStatus.value = 1
      
      cmdSalaryChange.enabled = False
      mskPersonalID.enabled = False
      txtPersonalName.enabled = False
      txtPersonalSname.enabled = False
      txtRemark.enabled = True
      chkStatus.enabled = True
      
      txtSalaryStart.Visible = True
      mskDateStart.Visible = True
      lblDateStart.Visible = True
      lblSalaryStart.Visible = True
      cmdDateStart.Visible = True
      cmdSalaryChange.Visible = False
      
      fraToFile.Visible = False
      chkToFile.Visible = False
      txtToFile.Visible = False
      cmdToFile.Visible = False
      
      chkToFile.value = 0
      txtToFile.Text = ""
      
      Me.enabled = True
      If mskPersonalID.enabled Then
         mskPersonalID.SetFocus
      End If
   
      Call RecentUse(1)
   
   ElseIf mMode = Edit Then
      cmdSalaryChange.enabled = False
      mskPersonalID.enabled = False
      txtPersonalName.enabled = False
      txtPersonalSname.enabled = False
      txtRemark.enabled = True
      chkStatus.enabled = True
      
      txtSalaryStart.Visible = False
      mskDateStart.Visible = False
      lblDateStart.Visible = False
      lblSalaryStart.Visible = False
      cmdDateStart.Visible = False
      cmdSalaryChange.Visible = False
      
      fraToFile.Visible = False
      chkToFile.Visible = False
      txtToFile.Visible = False
      cmdToFile.Visible = False
      
      Me.enabled = True
      If mskPersonalID.enabled Then
         mskPersonalID.SetFocus
      End If
      
      Call RecentUse(1)
      
   ElseIf mMode = Initial Then
      mskPersonalID.Text = gConstCardIDFormat
      txtSalaryStart.Text = ""
      mskDateStart.Text = gConstMskDate
      txtPersonalName.Text = ""
      txtPersonalSname.Text = ""
      txtRemark.Text = ""
      chkStatus.value = 0
   
      cmdSalaryChange.enabled = False
      mskPersonalID.enabled = False
      txtPersonalName.enabled = False
      txtPersonalSname.enabled = False
      txtRemark.enabled = False
      chkStatus.enabled = False
      
      txtSalaryStart.Visible = False
      mskDateStart.Visible = False
      lblDateStart.Visible = False
      lblSalaryStart.Visible = False
      cmdDateStart.Visible = False
      cmdSalaryChange.Visible = False
      
      fraToFile.Visible = False
      chkToFile.Visible = False
      txtToFile.Visible = False
      cmdToFile.Visible = False
      
      chkToFile.value = 0
      txtToFile.Text = ""

      Call RecentUse(0)
   
   ElseIf mMode = Ready Then
      cmdSalaryChange.enabled = cBoolTag(cmdSalaryChange.tag)
      mskPersonalID.enabled = False
      txtPersonalName.enabled = False
      txtPersonalSname.enabled = False
      txtRemark.enabled = False
      chkStatus.enabled = False
      
      txtSalaryStart.Visible = False
      mskDateStart.Visible = False
      lblDateStart.Visible = False
      lblSalaryStart.Visible = False
      cmdDateStart.Visible = False
      cmdSalaryChange.Visible = True
      
      fraToFile.Visible = True
      chkToFile.Visible = True
      txtToFile.Visible = True
      cmdToFile.Visible = True
      
      Call RecentUse(0)
   
   End If
   
   txtPersonalName.TabStop = Not txtPersonalName.Locked
   txtPersonalSname.TabStop = Not txtPersonalSname.Locked
   txtRemark.TabStop = Not txtPersonalSname.Locked
   
   If cmdCancel2.Visible Then
      cmdExit.Visible = False
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateEngineer() As Boolean
On Error GoTo ErrHandle

   ValidateEngineer = False
   
   If mskPersonalID.Text = gConstCardIDFormat Then
      MsgBox GetMsg(Missing_Data, "เลขที่บัตรประจำตัวประชาชน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskPersonalID.enabled Then
         mskPersonalID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   If InStr(mskPersonalID.Text, "_") > 0 Then
      MsgBox GetMsg(Invalid_Data, "เลขที่บัตรประจำตัวประชาชน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If mskPersonalID.enabled Then
         mskPersonalID.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPersonalName.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "ชื่อ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtPersonalName.enabled Then
         txtPersonalName.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtPersonalSname.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "นามสกุล"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtPersonalSname.enabled Then
         txtPersonalSname.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If mMode = Add Then
      
      If Len(txtSalaryStart.Text) = 0 Then
         MsgBox GetMsg(Missing_Data, "เงินเดือนเริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtSalaryStart.enabled Then
            txtSalaryStart.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If val(txtSalaryStart.Text) <= 0 Then
         MsgBox GetMsg(Invalid_Data, "เงินเดือนเริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtSalaryStart.enabled Then
            txtSalaryStart.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      If Len(Format$(txtSalaryStart.Text, "0.00")) > 17 Then
         MsgBox GetMsg(Invalid_Data, "เงินเดือนเริ่มงาน"), vbExclamation, MSG_TITLE_EXCLAMATION
         Me.enabled = True
         If txtSalaryStart.enabled Then
            txtSalaryStart.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
      If Not Validate_Date_MaskEd(mskDateStart, "วันที่เริ่มงาน", True) Then
         Me.enabled = True
         If mskDateStart.enabled Then
            mskDateStart.SetFocus
         End If
         GoTo BEFORE_EXIT
      End If
      
   End If
   
   ValidateEngineer = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateEngineer")
   err.Raise gErrhandler.LastErrNo, "ValidateEngineer", gErrhandler.LastErrMsg
End Function

Private Function ValidateSalary() As Boolean
On Error GoTo ErrHandle
   
   Dim strSalary As String
   
   If Len(Trim$(txtSalaryRate.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "อัตราเงินเดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtSalaryRate.enabled Then
         txtSalaryRate.SetFocus
      End If
       GoTo BEFORE_EXIT
   End If
   If val(txtSalaryRate.Text) <= 0 Then
      MsgBox GetMsg(Invalid_Data, "อัตราเงินเดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtSalaryRate.enabled Then
         txtSalaryRate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Len(Format$(txtSalaryRate.Text, "0.00")) > 17 Then
      MsgBox GetMsg(Invalid_Data, "อัตราเงินเดือน"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.enabled = True
      If txtSalaryRate.enabled Then
         txtSalaryRate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date_MaskEd(mskDate, "วันที่เริ่มงาน", True) Then
      Me.enabled = True
      If mskDate.enabled Then
         mskDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateSalary = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateSalary")
   err.Raise gErrhandler.LastErrNo, "ValidateSalary", gErrhandler.LastErrMsg
End Function

Private Sub SetFocusGrid1(pLastMode As Enum_ScrMode, pID As String)
On Error GoTo ErrHandle

   Dim lngResult As Long

   If pLastMode = Add Then
      lngResult = mCArray1.FindItem(CONST_CARD_ID, pID)
   ElseIf pLastMode = Edit Then
      lngResult = mCArray1.FindItem(CONST_ENGINEER_ID, pID) 'not work if edit id
   End If
   
   If lngResult > 0 Then
      grdData.row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid1")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid1", gErrhandler.LastErrMsg
End Sub

Private Sub SetFocusGrid2(pLastMode As Enum_ScrMode, pDate As String)
On Error GoTo ErrHandle

   Dim lngResult As Long
   
   lngResult = mCArray2.FindItem(CONST_DATE_S, pDate)
   If lngResult > 0 Then
      grdData2.row = lngResult
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetFocusGrid2")
   err.Raise gErrhandler.LastErrNo, "SetFocusGrid2", gErrhandler.LastErrMsg
End Sub

Private Sub FillData1()
On Error GoTo ErrHandle

   If grdData.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   mskPersonalID.Text = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_CARD_ID)
   txtPersonalName.Text = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_FIRSTNAME)
   txtPersonalSname.Text = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_LASTNAME)
   txtRemark.Text = mCArray1.Data(grdData.RowIndex(grdData.row), CONST_REMARK)
   If mCArray1.Data(grdData.RowIndex(grdData.row), CONST_STATUS) = "Y" Then
      chkStatus.value = 1
   Else
      chkStatus.value = 0
   End If
   
   If Not ListSalary Then
     GoTo BEFORE_EXIT
   End If
   If mSalaryCount > 0 Then
      mMode2 = Ready
   Else
      mMode2 = Initial
   End If
   Call SetMode2
   
   Call FillData2

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData1")
   err.Raise gErrhandler.LastErrNo, "FillData1", gErrhandler.LastErrMsg
End Sub

Private Sub FillData2()
On Error GoTo ErrHandle

   If grdData2.row <= 0 Then
      GoTo BEFORE_EXIT
   End If

   mskDate.Text = mCArray2.Data(grdData2.RowIndex(grdData2.row), CONST_DATE_S)
   txtSalaryRate.Text = Format$(mCArray2.Data(grdData2.RowIndex(grdData2.row), CONST_SALARY), "0.00")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "FillData2")
   err.Raise gErrhandler.LastErrNo, "FillData2", gErrhandler.LastErrMsg
End Sub

Private Sub RecentUse(plong As Long)
On Error GoTo ErrHandle
   
   Dim blnfraEng1_Enabled As Boolean
   Dim blnfraEng2_Enabled As Boolean
   Dim blnfraSalary_Enabled  As Boolean
   Dim blnFrm_Enabled As Boolean
   
   blnFrm_Enabled = Me.enabled
   Me.enabled = True
   fraEng1.enabled = True
   fraEng2.enabled = True
   fraSalary.enabled = True
   
   If plong = 0 Then 'Normal
      blnfraEng1_Enabled = True
      blnfraEng2_Enabled = True
      blnfraSalary_Enabled = True
      
      cmdDateStart.enabled = (True And blnfraEng1_Enabled)
   
      cmdAdd.enabled = blnfraEng2_Enabled And cBoolTag(cmdAdd.tag)
      cmdEdit.enabled = blnfraEng2_Enabled And cBoolTag(cmdEdit.tag)
      cmdDelete.enabled = blnfraEng2_Enabled And cBoolTag(cmdDelete.tag)
      cmdSave.enabled = False
      cmdCancel.enabled = False
      cmdSearch.enabled = blnfraEng2_Enabled And cBoolTag(cmdSearch.tag)
      cmdPrint.enabled = blnfraEng2_Enabled And cBoolTag(cmdPrint.tag)
      cmdSalaryChange.enabled = blnfraEng2_Enabled And cBoolTag(cmdSalaryChange.tag)
      
      cmdDate.enabled = False
      cmdAdd2.enabled = blnfraSalary_Enabled And cBoolTag(cmdAdd2.tag)
      cmdEdit2.enabled = blnfraSalary_Enabled And cBoolTag(cmdEdit2.tag)
      cmdDelete2.enabled = blnfraSalary_Enabled And cBoolTag(cmdDelete2.tag)
      cmdSave2.enabled = False
      cmdCancel2.enabled = False
      
   ElseIf plong = 1 Then 'Use Engineer
      blnfraEng1_Enabled = True
      blnfraEng2_Enabled = True
      blnfraSalary_Enabled = False
      
      cmdDate.enabled = cmdDate.enabled And blnfraSalary_Enabled
      cmdAdd2.enabled = cmdAdd2.enabled And blnfraSalary_Enabled And cBoolTag(cmdAdd.tag)
      cmdEdit2.enabled = cmdEdit2.enabled And blnfraSalary_Enabled And cBoolTag(cmdEdit2.tag)
      cmdDelete2.enabled = cmdDelete2.enabled And blnfraSalary_Enabled And cBoolTag(cmdDelete2.tag)
      cmdSave2.enabled = cmdSave2.enabled And blnfraSalary_Enabled
      cmdCancel2.enabled = cmdCancel2.enabled And blnfraSalary_Enabled
      
   ElseIf plong = 2 Then 'Use Salary
      blnfraEng1_Enabled = False
      blnfraEng2_Enabled = False
      blnfraSalary_Enabled = True
      
      
      cmdDateStart.enabled = (cmdDateStart.enabled And blnfraEng1_Enabled)
   
      cmdAdd.enabled = cmdAdd.enabled And blnfraEng2_Enabled And cBoolTag(cmdAdd.tag)
      cmdEdit.enabled = cmdEdit.enabled And blnfraEng2_Enabled And cBoolTag(cmdEdit.tag)
      cmdDelete.enabled = cmdDelete.enabled And blnfraEng2_Enabled And cBoolTag(cmdDelete.tag)
      cmdSave.enabled = cmdSave.enabled And blnfraEng2_Enabled
      cmdCancel.enabled = cmdCancel.enabled And blnfraEng2_Enabled
      cmdSearch.enabled = cmdSearch.enabled And blnfraEng2_Enabled And cBoolTag(cmdSearch.tag)
      cmdPrint.enabled = cmdPrint.enabled And blnfraEng2_Enabled And cBoolTag(cmdPrint.tag)
      cmdSalaryChange.enabled = cmdSalaryChange.enabled And blnfraEng2_Enabled And cBoolTag(cmdSalaryChange.tag)
      
   End If
   
   If plong = 0 Then 'Normal
      grdData.enabled = True
      fraEng1.enabled = blnfraEng1_Enabled
      fraEng2.enabled = blnfraEng2_Enabled
      fraSalary.enabled = blnfraSalary_Enabled
   ElseIf plong = 1 Then 'Use Engineer
      fraEng1.enabled = blnfraEng1_Enabled
      fraEng2.enabled = blnfraEng2_Enabled
      fraSalary.enabled = blnfraSalary_Enabled
   ElseIf plong = 2 Then 'Use Salary
      grdData.enabled = False
      fraEng1.enabled = blnfraEng1_Enabled
      fraEng2.enabled = blnfraEng2_Enabled
      fraSalary.enabled = blnfraSalary_Enabled
   End If
   
   fraToFile.enabled = cmdPrint.enabled
   chkToFile.enabled = cmdPrint.enabled
   txtToFile.enabled = cmdPrint.enabled
   cmdToFile.enabled = cmdPrint.enabled
   
   Me.enabled = blnFrm_Enabled
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "RecentUse")
   err.Raise gErrhandler.LastErrNo, "RecentUse", gErrhandler.LastErrMsg
End Sub

