VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEMSS643 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7485
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7485
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1880
      Left            =   60
      TabIndex        =   6
      Top             =   40
      Width           =   11610
      Begin VB.PictureBox Picture2 
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   18
         Top             =   0
         Width           =   0
      End
      Begin VB.PictureBox Picture1 
         Height          =   0
         Left            =   0
         ScaleHeight     =   0
         ScaleWidth      =   0
         TabIndex        =   17
         Top             =   0
         Width           =   0
      End
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   365
         Left            =   10180
         TabIndex        =   16
         Top             =   720
         Width           =   1200
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   365
         Left            =   10180
         TabIndex        =   15
         Top             =   310
         Width           =   1200
      End
      Begin VB.CommandButton cmdOrgID 
         Caption         =   "..."
         Height          =   315
         Index           =   0
         Left            =   2715
         Style           =   1  'Graphical
         TabIndex        =   14
         Top             =   360
         Width           =   365
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   0
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   1440
         Width           =   365
      End
      Begin VB.CommandButton cmdOrgID 
         Caption         =   "..."
         Height          =   315
         Index           =   1
         Left            =   7065
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   360
         Width           =   365
      End
      Begin VB.CommandButton cmdOrgID 
         Caption         =   "..."
         Height          =   315
         Index           =   3
         Left            =   7065
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   1080
         Width           =   365
      End
      Begin VB.CommandButton cmdOrgID 
         Caption         =   "..."
         Height          =   315
         Index           =   2
         Left            =   2715
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   1080
         Width           =   365
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   1
         Left            =   4890
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   1440
         Width           =   365
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   2
         Left            =   3120
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   720
         Width           =   365
      End
      Begin VB.CommandButton cmdDate 
         Height          =   315
         Index           =   3
         Left            =   4890
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   720
         Width           =   365
      End
      Begin EMS.SmartTextBox txtF128_NO 
         Height          =   315
         Left            =   6390
         TabIndex        =   19
         Top             =   1440
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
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
         Index           =   0
         Left            =   3090
         TabIndex        =   20
         TabStop         =   0   'False
         Top             =   360
         Width           =   2655
         _ExtentX        =   4683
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   0
         Left            =   2040
         TabIndex        =   21
         Top             =   1440
         Width           =   1065
         _ExtentX        =   1879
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
         Left            =   2040
         TabIndex        =   22
         Top             =   360
         Width           =   660
         _ExtentX        =   1164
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
         Left            =   6390
         TabIndex        =   23
         Top             =   360
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   1
         Left            =   7440
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   360
         Width           =   2655
         _ExtentX        =   4683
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
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   2
         Left            =   3090
         TabIndex        =   25
         TabStop         =   0   'False
         Top             =   1080
         Width           =   2655
         _ExtentX        =   4683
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
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   2
         Left            =   2040
         TabIndex        =   26
         Top             =   1080
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskOrgCode 
         Height          =   315
         Index           =   3
         Left            =   6390
         TabIndex        =   27
         Top             =   1080
         Width           =   660
         _ExtentX        =   1164
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   6
         Mask            =   "###-##"
         PromptChar      =   "_"
      End
      Begin EMS.SmartTextBox txtOrgName 
         Height          =   315
         Index           =   3
         Left            =   7440
         TabIndex        =   28
         TabStop         =   0   'False
         Top             =   1080
         Width           =   2655
         _ExtentX        =   4683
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
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   1
         Left            =   3795
         TabIndex        =   29
         Top             =   1440
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   315
         Index           =   2
         Left            =   2040
         TabIndex        =   30
         Top             =   720
         Width           =   1065
         _ExtentX        =   1879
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
         Left            =   3795
         TabIndex        =   31
         Top             =   720
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   556
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblReqOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล (ผู้เบิก)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   195
         TabIndex        =   40
         Top             =   420
         Width           =   1785
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.1-28/1"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   4
         Left            =   1005
         TabIndex        =   39
         Top             =   1500
         Width           =   975
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6105
         TabIndex        =   38
         Top             =   420
         Width           =   180
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   6105
         TabIndex        =   37
         Top             =   1140
         Width           =   180
      End
      Begin VB.Label lblBuyOrg 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFF0E1&
         BackStyle       =   0  'Transparent
         Caption         =   "ศูนย์เครื่องจักรกล (ผู้ซื้อ)"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   285
         TabIndex        =   36
         Top             =   1140
         Width           =   1695
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่ พ.1-28"
         Height          =   195
         Left            =   5415
         TabIndex        =   35
         Top             =   1500
         Width           =   870
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   1
         Left            =   3540
         TabIndex        =   34
         Top             =   1500
         Width           =   180
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ พ.1-04/EA2"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   0
         Left            =   780
         TabIndex        =   33
         Top             =   780
         Width           =   1200
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   3540
         TabIndex        =   32
         Top             =   780
         Width           =   180
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   385
      Left            =   10455
      TabIndex        =   5
      Top             =   6660
      Width           =   1200
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   385
      Left            =   60
      TabIndex        =   0
      Top             =   6660
      Width           =   1200
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   555
      Left            =   1350
      TabIndex        =   1
      Top             =   6510
      Width           =   7005
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H80000005&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   2
         Top             =   158
         Width           =   1035
      End
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   315
         Left            =   6510
         TabIndex        =   4
         TabStop         =   0   'False
         Top             =   158
         Width           =   375
      End
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1200
         TabIndex        =   3
         Top             =   158
         Width           =   5265
         _ExtentX        =   9287
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   12632256
         DisableForeColor=   0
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
   End
   Begin MSComDlg.CommonDialog cmdDialog 
      Left            =   8430
      Top             =   6600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      Filter          =   "*.txt"
   End
   Begin GridEX20.GridEX grdData 
      Height          =   4545
      Left            =   60
      TabIndex        =   41
      Top             =   1940
      Width           =   11595
      _ExtentX        =   20452
      _ExtentY        =   8017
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
      FormatStyle(1)  =   "frmEMSS643.frx":0000
      FormatStyle(2)  =   "frmEMSS643.frx":015C
      FormatStyle(3)  =   "frmEMSS643.frx":020C
      FormatStyle(4)  =   "frmEMSS643.frx":02C0
      FormatStyle(5)  =   "frmEMSS643.frx":0398
      FormatStyle(6)  =   "frmEMSS643.frx":0450
      FormatStyle(7)  =   "frmEMSS643.frx":0530
      ImageCount      =   0
      PrinterProperties=   "frmEMSS643.frx":0550
   End
   Begin VB.Image ImgBorderRight 
      Height          =   8250
      Left            =   11880
      Top             =   360
      Width           =   75
   End
End
Attribute VB_Name = "frmEMSS643"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
 
Private mLock As clsLockUI
Private mGridEX As CGridEX
Private MArray As CgrdArray
Private mClsReport As ClsReport

Private Const FilterPic = "CSV(*.csv)|*.csv|Text (*.txt)|*.txt"
Private mErrCode As Long

Private Const MODULE_NAME = "frmEMSS643"
Private Const TITLE_NAME = "สืบค้นใบเบิก-จ่ายอะไหล่ (พ.1-04), ใบเบิกของ (พ.20)"
Private Const SCREEN_ID = "EMSS643"

Private Const CONST_COL_COUNT = 14
Private Const CONS_ORG_NAME = 0
Private Const CONS_F104_NO = 1
Private Const CONS_F104_DATE = 2
Private Const CONS_F20_NO = 3
Private Const CONS_F20_DATE = 4
Private Const CONS_EA2_NO = 5
Private Const CONS_EA2_DATE = 6
Private Const CONS_BUY_ORG_NAME = 7
Private Const CONS_F122_NO = 8
Private Const CONS_F122_DATE = 9
Private Const CONS_F128_1_NO = 10
Private Const CONS_F128_1_DATE = 11
Private Const CONS_AMOUNT = 12
Private Const CONS_ORG_CODE = 13

Private Const CD_F104_DATE_FROM = 2
Private Const CD_F104_DATE_TO = 3
Private Const CD_F128_DATE_FROM = 0
Private Const CD_F128_DATE_TO = 1

Private BUDGET_EQUIP_TYPE As String
Private Org_Code(4) As String

Private Const FROM_ORG_REQUEST = 0
Private Const TO_ORG_REQUEST = 1
Private Const FROM_ORG_BUY = 2
Private Const TO_ORG_BUY = 3

Public Property Get getOrgCode(Index As Integer) As String
   getOrgCode = Org_Code(Index)
End Property

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   If chkToFile.value = checked Then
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
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Call ClearField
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
Private Sub ClearField()
On Error GoTo ErrHandle
   Dim obj As control
            
   For Each obj In Me
      If TypeOf obj Is SmartTextBox Then
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox And obj.Name <> mskDate(0).Name Then
         obj.Text = gConstOrgFormat
      End If
      If TypeOf obj Is MaskEdBox And obj.Name = mskDate(0).Name Then
         obj.Text = gConstMskDate
      End If
   Next
   
   MArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   mLock.UnlockUI
   mskOrgCode(0).SetFocus

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub


Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call ClickCalendar(mskDate(Index))
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   Set mGridEX = Nothing
   Set MArray = Nothing
   Set frmEMSS643 = Nothing

   Unload Me
  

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


Private Sub cmdOrgID_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   Dim frm As frmEMSS640
   Dim sData As String

   Set frm = New frmEMSS640
   frm.gService_Type = "D"
   Load frm
   frm.Show vbModal
   
   If Not frm.SelectCancel Then
      Org_Code(Index) = frm.gORG_ID
      sData = frm.gORG_CODE & frm.gORG_SUBCODE
      mskOrgCode(Index).Text = Format_OrgAddress(sData)
      txtOrgName(Index).Text = frm.gORG_NAME
   End If
   mLock.UnlockUI
   mskOrgCode(Index).SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOrgID_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle

   Dim Errcode As Long

   Load frmPreview
      
   Set mClsReport = New clsRptEMSS643

   Set mClsReport.VSPrinter = frmPreview.mSVSP
   Set mClsReport.CGridArray = MArray
   If chkToFile.value Then
      If Not ValidateFileName(Trim$(txtToFile.Text)) Then
         GoTo BEFORE_EXIT
      End If
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.filename = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If

   If Not mClsReport.Previews(mErrCode) Then GoTo BEFORE_EXIT
   Call Openform_Child(frmPreview, frmMain.hwnd, True)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   
   Screen.MousePointer = vbHourglass
   
   If Not ValidateData Then
      MArray.Clear
      mGridEX.Rebind
      GoTo BEFORE_EXIT
   End If

   If Not LoadData Then
      MArray.Clear
      mGridEX.Rebind
      cmdPrint.Enabled = False
      chkToFile.value = False
      Frame3.Enabled = False
   Else
      cmdToFile.Enabled = False
      cmdPrint.Enabled = True
      Frame3.Enabled = True
      mLock.UnlockUI
      grdData.SetFocus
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


Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
'   Call SelectFile
'   DoEvents
'   frmMain.cStatusBar1.FormNo = SCREEN_ID
'   frmMain.lblScreenName.Caption = TITLE_NAME
   
   If Not SelectFileDialog(cmdDialog, txtToFile) Then
      GoTo BEFORE_EXIT
   End If
   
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

Private Sub Form_Load()
Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.lockUI Then
      Exit Sub
   End If

  Call InitForm_Style(Me, True, True, True)
   
   Me.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
   Set mGridEX = New CGridEX
   Set MArray = New CgrdArray
   
   Call initGrid
   Call SetTabIndex
   
   cmdPrint.Enabled = False
   cmdToFile.Enabled = False
   txtToFile.Locked = True
   chkToFile.value = False
   Frame3.Enabled = False
   
   cmdDate(CD_F104_DATE_FROM).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_F104_DATE_TO).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_F128_DATE_FROM).Picture = LoadResPicture("CALENDAR", 0)
   cmdDate(CD_F128_DATE_TO).Picture = LoadResPicture("CALENDAR", 0)
   
   
   BUDGET_EQUIP_TYPE = gCurrBudgetEquipType
   
   mskOrgCode(0).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName(0).Text = gUser.Org_Name
   mskOrgCode(2).Text = Format_OrgAddress(gUser.ORG_FULLCODE)
   txtOrgName(2).Text = gUser.Org_Name
   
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
   If Not mLock.lockUI Then
      Exit Sub
   End If


   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = TITLE_NAME
   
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



Private Sub initGrid()
On Error GoTo ErrHandle
   
   Dim m_ColCount As Long
   Dim m_GXColumns() As GXColumn
   Dim m_TotalWidth As Long

   Call Grid_Init_Default(grdData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล (ผู้เบิก)", 10, jgexAlignLeft)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-04", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-04", 5, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.20", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.20", 5, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ EA2", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ EA2", 5, jgexAlignCenter)
 
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ศูนย์เครื่องจักรกล (ผู้ซื้อ)", 10, jgexAlignLeft)
  
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-22", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-22", 5, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เลขที่ พ.1-28/1", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "วันที่ พ.1-28/1", 5, jgexAlignCenter)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "จำนวนเงิน", 6, jgexAlignRight)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "org_code", 0, jgexAlignLeft, , , False)
      
   m_TotalWidth = 44

   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth)

   Call MArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(grdData, MArray, , True)


   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub


Private Function LoadDataOrg(ByRef txt As control, ByRef txtName As control, ByRef txtMsgDetail As String, ByVal Index As Integer) As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim RowCount As Long
   Dim sData As String
   Dim sDataOrg As String
   Dim aData(1) As String
   LoadDataOrg = False

   sDataOrg = Format_OrgAddress(txt.Text, False)
   aData(0) = Mid(sDataOrg, 1, 3)
   aData(1) = Mid(sDataOrg, 4, 2)
   
   pSASD = gSASc.SASDAlloc

   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", gOrgIntType.Internal) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", aData(0)) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", aData(1)) Then GoTo BEFORE_EXIT
   'If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSASc, "E1_GetOrg", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
    If Not SASDShow_Return_Get(gSASc, rcode, , , , txtMsgDetail) Then GoTo BEFORE_EXIT
   
   
   Org_Code(Index) = gSASc.SASDGetValue(rcode, "ORG_CODE") & gSASc.SASDGetValue(rcode, "ORG_SUBCODE")
   txtName.Text = gSASc.SASDGetValue(rcode, "ORG_NAME")

   LoadDataOrg = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataOrg")
   Err.Raise gErrhandler.LastErrNo, "LoadDataOrg", gErrhandler.LastErrMsg
End Function

'Private Sub mskDateFrom_Change()
'On Error GoTo ErrHandle
'
'   mArray.Clear
'   mGridEX.Rebind
'   cmdPrint.Enabled = False
'   chkToFile.value = False
'   Frame3.Enabled = False
'
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "mskDateFrom_Change")
'   MsgBox gErrhandler.LastErrMsg
'   If Not gErrhandler.WriteErrorStackTrace() Then
'      MsgBox gErrhandler.ErrorStack
'   End If
'End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   MArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   Exit Sub
BEFORE_EXIT:
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_Change(Index As Integer)
On Error GoTo ErrHandle

   txtOrgName(Index).Text = ""
   MArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   Org_Code(Index) = ""
   
   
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
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskOrgCode_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If mskOrgCode(Index) = gConstOrgFormat Then
         GoTo BEFORE_EXIT
      End If
      If Not Validate_Org(mskOrgCode(Index), , "ศูย์เครื่องจักรกล") Then mLock.UnlockUI: mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
      If Not LoadDataOrg(mskOrgCode(Index), txtOrgName(Index), "รหัสศูนย์เครื่องจักรกล", Index) Then mLock.UnlockUI: mskOrgCode(Index).SetFocus: GoTo BEFORE_EXIT
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskOrgCode_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SplitOrg_Code(ByVal pData As String, ByRef sOrgCode As String, ByRef sOrgSubCode As String)
On Error GoTo ErrHandle
Dim i As Integer

sOrgCode = Mid$(pData, 1, 3)
sOrgSubCode = Mid$(pData, 5, 2)

sOrgCode = Replace(sOrgCode, "_", "0")
sOrgSubCode = Replace(sOrgSubCode, "_", "0")

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SplitOrg_Code")
   Err.Raise gErrhandler.LastErrNo, "SplitOrg_Code", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle
   
   Dim Index As Integer
   
   Index = 0
   mskOrgCode(0).tabIndex = Index
   Index = Index + 1
   cmdOrgID(0).tabIndex = Index
   Index = Index + 1
   mskOrgCode(1).tabIndex = Index
   Index = Index + 1
   cmdOrgID(1).tabIndex = Index
   Index = Index + 1
   mskDate(2).tabIndex = Index
   Index = Index + 1
   cmdDate(2).tabIndex = Index
   Index = Index + 1
   mskDate(3).tabIndex = Index
   Index = Index + 1
   cmdDate(3).tabIndex = Index
   Index = Index + 1
   mskOrgCode(2).tabIndex = Index
   Index = Index + 1
   cmdOrgID(2).tabIndex = Index
   Index = Index + 1
   mskOrgCode(3).tabIndex = Index
   Index = Index + 1
   cmdOrgID(3).tabIndex = Index
   Index = Index + 1
   mskDate(0).tabIndex = Index
   Index = Index + 1
   cmdDate(0).tabIndex = Index
   Index = Index + 1
   mskDate(1).tabIndex = Index
   Index = Index + 1
   cmdDate(1).tabIndex = Index
   Index = Index + 1
   txtF128_NO.tabIndex = Index
   Index = Index + 1
   cmdSearch.tabIndex = Index
   Index = Index + 1
   cmdClear.tabIndex = Index
   Index = Index + 1
   grdData.tabIndex = Index
   Index = Index + 1
   cmdPrint.tabIndex = Index
   Index = Index + 1
   chkToFile.tabIndex = Index
   Index = Index + 1
   cmdToFile.tabIndex = Index
   Index = Index + 1
   cmdExit.tabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Function GetOrg_ID(mskAd As MaskEdBox, ByVal pCaption As String, txtDesc As SmartTextBox) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String
Dim pData(10) As String
Dim mServiceName As String
Dim sOrg_code As String, sOrgSubCode As String
GetOrg_ID = False

Call SplitOrg_Code(mskAd.Text, sOrg_code, sOrgSubCode)
pSASD = gSASc.SASDAlloc
If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_INT_TYPE", "I") Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_CODE", sOrg_code) Then GoTo BEFORE_EXIT
If Not SASDAddVar(gSASc, pSASD, "ORG_SUBCODE", sOrgSubCode) Then GoTo BEFORE_EXIT


mServiceName = "E1_GetOrg"
If Not modUtil.CallService(gSASc, mServiceName, pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

sData = gSASc.SASDGetValue(rcode, "RET_CODE")
If val(sData) = RET_DATA_NOT_FOUND Then
   txtDesc.Text = ""
   Call GetResMsg(0, GetMsg(No_Data_Found, pCaption), , vbExclamation, MSG_TITLE_EXCLAMATION)
   GoTo BEFORE_EXIT
ElseIf val(sData) >= RET_INVALID_NOT_NULL Then
   sData = gSASc.SASDGetValue(rcode, "RET_MSG")
   Call GetResMsg(ERR_CODE_LOAD_FAIL, , sData, vbCritical, MSG_TITLE_CRITICAL)
   GoTo BEFORE_EXIT
End If

pData(0) = SASDGetValue(gSASc, rcode, "ORG_ID")
pData(1) = SASDGetValue(gSASc, rcode, "ORG_NAME")
pData(2) = SASDGetValue(gSASc, rcode, "ORG_CENTER")
pData(3) = SASDGetValue(gSASc, rcode, "ORG_TASK")
pData(4) = SASDGetValue(gSASc, rcode, "ORG_LEVEL")
pData(5) = SASDGetValue(gSASc, rcode, "PRV_ID")
'แก้ไขเกี่ยวกับ ADDRESS แต่ไม่ต้องการให้ index เลื่อน
'pData(6) = SASDGetValue(gSaSc, rcode, "ADDR1")
'pData(7) = SASDGetValue(gSaSc, rcode, "ADDR2")
pData(6) = ""
pData(7) = ""
pData(8) = SASDGetValue(gSASc, rcode, "ORG_PORTION")
pData(9) = SASDGetValue(gSASc, rcode, "STATUS")
pData(10) = SASDGetValue(gSASc, rcode, "ORG_ID_PARENT")

mskAd.Text = sOrg_code & "-" & sOrgSubCode
mskAd.tag = Trim$(pData(0))
txtDesc.Text = pData(1)

GetOrg_ID = True

BEFORE_EXIT:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSASc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "GetOrg_ID")
   Err.Raise gErrhandler.LastErrNo, "GetOrg_ID", gErrhandler.LastErrMsg
End Function


Private Function ValidateData() As Boolean
Dim sOrgCode As String, sOrgSubCode As String
On Error GoTo ErrHandle

   ValidateData = False

'   If (Trim$(txtOrgName(FROM_ORG_REQUEST).Text) = "" And Trim$(txtOrgName(FROM_ORG_BUY).Text) = "" And _
'       Trim$(txtF128_NO.Text) = "" And Trim$(mskDate(CD_F104_DATE_FROM).Text) = gConstMskDate And Trim$(mskDate(CD_F128_DATE_FROM).Text) = gConstMskDate) Then
'      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      mskOrgCode(FROM_ORG_REQUEST).SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
'   If Trim$(mskOrgCode(TO_ORG_REQUEST).Text) <> gConstOrgFormat Then
'      If Trim$(mskOrgCode(FROM_ORG_REQUEST).Text) = gConstOrgFormat Then
'         Call GetResMsg(0, GetMsg(Missing_Data, "ศูนย์เครื่องจักรกล (ผู้เบิก) "), , vbExclamation, MSG_TITLE_EXCLAMATION)
'         mLock.UnlockUI
'         mskOrgCode(FROM_ORG_REQUEST).SetFocus
'         GoTo BEFORE_EXIT
'      End If
'   End If
   
   If Trim$(txtOrgName(FROM_ORG_REQUEST).Text) <> "" Then
      If Right$(mskOrgCode(FROM_ORG_REQUEST).Text, 2) = "__" Then mskOrgCode(FROM_ORG_REQUEST).Text = Mid$(mskOrgCode(FROM_ORG_REQUEST).Text, 1, 3) & "-00"
      If Not Validate_Org(mskOrgCode(FROM_ORG_REQUEST), , lblReqOrg.Caption & " ") Then mLock.UnlockUI: mskOrgCode(FROM_ORG_REQUEST).SetFocus: GoTo BEFORE_EXIT
      Org_Code(FROM_ORG_REQUEST) = Replace(mskOrgCode(FROM_ORG_REQUEST).Text, "-", "")
   End If
   If Trim$(txtOrgName(TO_ORG_REQUEST).Text) <> "" Then
      If Right$(mskOrgCode(TO_ORG_REQUEST).Text, 2) = "__" Then mskOrgCode(TO_ORG_REQUEST).Text = Mid$(mskOrgCode(TO_ORG_REQUEST).Text, 1, 3) & "-00"
      If Not Validate_Org(mskOrgCode(TO_ORG_REQUEST), , lblReqOrg.Caption & " ") Then mLock.UnlockUI: mskOrgCode(TO_ORG_REQUEST).SetFocus: GoTo BEFORE_EXIT
      Org_Code(TO_ORG_REQUEST) = Replace(mskOrgCode(TO_ORG_REQUEST).Text, "-", "")
   End If
   
   If txtOrgName(0).Text = "" Then
      If mskOrgCode(0).Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(mskOrgCode(0).Text, sOrgCode, sOrgSubCode)
         mskOrgCode(0).Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCode(0), True, lblReqOrg.Caption & " จาก") Then
            mLock.UnlockUI
            If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCode(0), lblReqOrg.Caption & " จาก", txtOrgName(0)) Then
               mLock.UnlockUI
               If mskOrgCode(0).Enabled Then mskOrgCode(0).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If

   If txtOrgName(1).Text = "" Then
      If mskOrgCode(1).Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(mskOrgCode(1).Text, sOrgCode, sOrgSubCode)
         mskOrgCode(1).Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCode(1), True, lblReqOrg.Caption & " ถึง") Then
            mLock.UnlockUI
            If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCode(1), lblReqOrg.Caption & " ถึง", txtOrgName(1)) Then
               mLock.UnlockUI
               If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      ElseIf mskOrgCode(0).Text <> gConstOrgAddressFormat Then
         mskOrgCode(1).Text = mskOrgCode(0).Text
         If Not GetOrg_ID(mskOrgCode(1), lblReqOrg.Caption & " ถึง", txtOrgName(1)) Then
            mLock.UnlockUI
            If mskOrgCode(1).Enabled Then mskOrgCode(1).SetFocus
            GoTo BEFORE_EXIT
         End If
      End If
   End If

   If Not modUtil.CheckOrgFromTo(mskOrgCode(0).Text, mskOrgCode(1).Text, lblReqOrg.Caption, lblReqOrg.Caption & " (ถึง) ") Then
      mLock.UnlockUI
      mskOrgCode(FROM_ORG_REQUEST).SetFocus
      GoTo BEFORE_EXIT
   End If

      
   
'   If Trim$(txtOrgName(FROM_ORG_BUY).Text) <> "" Then
'      If Right$(mskOrgCode(FROM_ORG_BUY).Text, 2) = "__" Then mskOrgCode(FROM_ORG_BUY).Text = Mid$(mskOrgCode(FROM_ORG_BUY).Text, 1, 3) & "-00"
'      If Not Validate_Org(mskOrgCode(FROM_ORG_BUY), , "รหัสศูนย์เครื่องจักรกล  (ผู้ซื้อ) ") Then mLock.UnlockUI: mskOrgCode(FROM_ORG_BUY).SetFocus: GoTo BEFORE_EXIT
'      Org_Code(FROM_ORG_BUY) = Replace(mskOrgCode(FROM_ORG_BUY).Text, "-", "")
'   End If
'   If Trim$(txtOrgName(TO_ORG_BUY).Text) <> "" Then
'      If Right$(mskOrgCode(TO_ORG_BUY).Text, 2) = "__" Then mskOrgCode(TO_ORG_BUY).Text = Mid$(mskOrgCode(TO_ORG_BUY).Text, 1, 3) & "-00"
'      If Not Validate_Org(mskOrgCode(TO_ORG_BUY), , "รหัสศูนย์เครื่องจักรกล  (ผู้ซื้อ) ") Then mLock.UnlockUI: mskOrgCode(TO_ORG_BUY).SetFocus: GoTo BEFORE_EXIT
'      Org_Code(TO_ORG_BUY) = Replace(mskOrgCode(TO_ORG_BUY).Text, "-", "")
'   End If

   If txtOrgName(2).Text = "" Then
      If mskOrgCode(2).Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(mskOrgCode(2).Text, sOrgCode, sOrgSubCode)
         mskOrgCode(2).Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCode(2), True, lblBuyOrg.Caption & " จาก") Then
            mLock.UnlockUI
            If mskOrgCode(2).Enabled Then mskOrgCode(2).SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCode(2), lblBuyOrg.Caption & " จาก", txtOrgName(2)) Then
               mLock.UnlockUI
               If mskOrgCode(2).Enabled Then mskOrgCode(2).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      End If
   End If
   
   If txtOrgName(3).Text = "" Then
      If mskOrgCode(3).Text <> gConstOrgAddressFormat Then
         Call SplitOrg_Code(mskOrgCode(3).Text, sOrgCode, sOrgSubCode)
         mskOrgCode(3).Text = sOrgCode & "-" & sOrgSubCode
         If Not Validate_MskOrgAddress(mskOrgCode(3), True, lblBuyOrg.Caption & " ถึง") Then
            mLock.UnlockUI
            If mskOrgCode(3).Enabled Then mskOrgCode(3).SetFocus
            GoTo BEFORE_EXIT
         Else
            If Not GetOrg_ID(mskOrgCode(3), lblBuyOrg.Caption & " ถึง", txtOrgName(3)) Then
               mLock.UnlockUI
               If mskOrgCode(3).Enabled Then mskOrgCode(3).SetFocus
               GoTo BEFORE_EXIT
            End If
         End If
      ElseIf mskOrgCode(2).Text <> gConstOrgAddressFormat Then
         mskOrgCode(3).Text = mskOrgCode(2).Text
         If Not GetOrg_ID(mskOrgCode(3), lblBuyOrg.Caption & " ถึง", txtOrgName(3)) Then
               mLock.UnlockUI
               If mskOrgCode(3).Enabled Then mskOrgCode(3).SetFocus
               GoTo BEFORE_EXIT
            End If
      End If
   End If
   
   If Not modUtil.CheckOrgFromTo(mskOrgCode(2).Text, mskOrgCode(3).Text, lblBuyOrg.Caption, lblBuyOrg.Caption & " (ถึง) ") Then
      mLock.UnlockUI
      mskOrgCode(FROM_ORG_BUY).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   
   If Not Validate_Date(mskDate(CD_F104_DATE_FROM).Text, , , "วันที่ พ.1-04/EA2", , False) Then
      mLock.UnlockUI
      mskDate(CD_F104_DATE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CD_F104_DATE_TO).Text, , , "วันที่ พ.1-04/EA2 (ถึง)", , False) Then
      mLock.UnlockUI
      mskDate(CD_F104_DATE_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
  
   If Not CheckDateFromTo(mskDate(CD_F104_DATE_FROM).Text, mskDate(CD_F104_DATE_TO).Text, "วันที่ พ.1-04/EA2", "ถึง") Then
      mLock.UnlockUI
      mskDate(CD_F104_DATE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   

   
   If Not Validate_Date(mskDate(CD_F128_DATE_FROM).Text, , , "วันที่ พ.128/1", , False) Then
      mLock.UnlockUI
      mskDate(CD_F128_DATE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   If Not Validate_Date(mskDate(CD_F128_DATE_TO).Text, , , "วันที่ พ.128/1 (ถึง)", , False) Then
      mLock.UnlockUI
      mskDate(CD_F128_DATE_TO).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not CheckDateFromTo(mskDate(CD_F128_DATE_FROM).Text, mskDate(CD_F128_DATE_TO).Text, "วันที่พ.128/1", "ถึง") Then
      mLock.UnlockUI
      mskDate(CD_F128_DATE_FROM).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If (Trim$(txtOrgName(FROM_ORG_REQUEST).Text) = "" And Trim$(txtOrgName(FROM_ORG_BUY).Text) = "" And _
      Trim$(txtF128_NO.Text) = "" And Trim$(mskDate(CD_F104_DATE_FROM).Text) = gConstMskDate And Trim$(mskDate(CD_F128_DATE_FROM).Text) = gConstMskDate) Then
      Call GetResMsg(0, GetMsg(Require_Condition), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      mskOrgCode(FROM_ORG_REQUEST).SetFocus
      GoTo BEFORE_EXIT
   End If

   If chkToFile.value Then
      If Trim$(txtToFile.Text) <> "" Then
         If Not Check_PathFile(Trim$(txtToFile.Text)) Then GoTo BEFORE_EXIT
      End If
   End If
   
   ValidateData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   
   Dim pSASD As Long
   Dim rcode As Long
   Dim sData As String
   
   Dim sF128_NO As String
   Dim sF128_NO_LIKE As String
   
   
   Dim pData() As String
   Dim i As Long, RowCnt As Long
   Dim lRows As Long, lCols As Long
   Dim blnFlagOverLimitRows As Boolean, bEOF As Boolean
            
   pSASD = gSASc.SASDAlloc
   If Not SASDClear(gSASc, pSASD) Then GoTo BEFORE_EXIT

   sF128_NO = Trim$(txtF128_NO.Text)
   
   If Not SASDAddVar(gSASc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   
   If Trim$(txtOrgName(FROM_ORG_REQUEST).Text) <> "" And Trim$(txtOrgName(TO_ORG_REQUEST).Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_REQ_ORG_CODE", Replace(mskOrgCode(FROM_ORG_REQUEST).Text, "-", "")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_REQ_ORG_CODE", Replace(mskOrgCode(TO_ORG_REQUEST).Text, "-", "")) Then GoTo BEFORE_EXIT
   End If
   If Trim$(txtOrgName(FROM_ORG_REQUEST).Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_REQ_ORG_CODE", Replace(mskOrgCode(FROM_ORG_REQUEST).Text, "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtOrgName(FROM_ORG_BUY).Text) <> "" And Trim$(txtOrgName(TO_ORG_BUY).Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_BUY_ORG_CODE", Replace(mskOrgCode(FROM_ORG_BUY).Text, "-", "")) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_BUY_ORG_CODE", Replace(mskOrgCode(TO_ORG_BUY).Text, "-", "")) Then GoTo BEFORE_EXIT
   End If
   If Trim$(txtOrgName(FROM_ORG_BUY).Text) <> "" Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_BUY_ORG_CODE", Replace(mskOrgCode(FROM_ORG_BUY).Text, "-", "")) Then GoTo BEFORE_EXIT
   End If
   
   If Len(Trim$(txtF128_NO.Text)) > 0 Then
      If Not SASDAddVar(gSASc, pSASD, "F128_NO", sF128_NO) Then GoTo BEFORE_EXIT
   End If
         
   
   If Not SASDAddVar(gSASc, pSASD, "F128_NO_LIKE", sF128_NO_LIKE) Then GoTo BEFORE_EXIT

   If mskDate(CD_F104_DATE_FROM).Text <> gConstMskDate And mskDate(CD_F104_DATE_TO).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DOC_DATE", DateDMY2YMD(Trim$(mskDate(CD_F104_DATE_FROM).Text))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_DOC_DATE", DateDMY2YMD(Trim$(mskDate(CD_F104_DATE_TO).Text))) Then GoTo BEFORE_EXIT
   ElseIf mskDate(CD_F104_DATE_FROM).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_DOC_DATE", DateDMY2YMD(Trim$(mskDate(CD_F104_DATE_FROM).Text))) Then GoTo BEFORE_EXIT
   End If

   If mskDate(CD_F128_DATE_FROM).Text <> gConstMskDate And mskDate(CD_F128_DATE_TO).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_F1281_DATE", DateDMY2YMD(Trim$(mskDate(CD_F128_DATE_FROM).Text))) Then GoTo BEFORE_EXIT
      If Not SASDAddVar(gSASc, pSASD, "TO_F1281_DATE", DateDMY2YMD(Trim$(mskDate(CD_F128_DATE_TO).Text))) Then GoTo BEFORE_EXIT
   ElseIf mskDate(CD_F128_DATE_FROM).Text <> gConstMskDate Then
      If Not SASDAddVar(gSASc, pSASD, "FROM_F1281_DATE", DateDMY2YMD(Trim$(mskDate(CD_F128_DATE_FROM).Text))) Then GoTo BEFORE_EXIT
   End If
   

   If Not CallService(gSASc, "E6_SrhF104_F20", pSASD, rcode, CALL_SERVICE_TIMEOUT_RPT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   sData = gSASc.SASDGetValue(rcode, "RET_CODE")
   If val(sData) = RET_OVER_MAX_LIMIT_ROW Then
      blnFlagOverLimitRows = True
   ElseIf val(sData) = RET_INVALID_PRECONDITION Then
      MsgBox "ไม่สามารถแสดงข้อมูลได้ เนื่องจาก" & vbNewLine & "สืบค้นได้เฉพาะศูนย์เครื่องจักรกลภายใต้สายบังคับบัญชา" & vbNewLine & "และศูนย์เครื่องจักรกลตนเองเท่านั้น", vbExclamation, MSG_TITLE_EXCLAMATION
   ElseIf Not SASDShow_Return_Get(gSASc, rcode) Then
      GoTo BEFORE_EXIT
   End If

   MArray.Clear
   sData = gSASc.SASDGetValue(rcode, "ROW_COUNT")
   RowCnt = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For lRows = 0 To RowCnt - 1
      lCols = 1
      sData = SASDGetValue_Array(gSASc, rcode, "RECORD", lRows)

      pData(CONS_ORG_CODE) = GetParam(sData, lCols, bEOF)

      pData(CONS_ORG_NAME) = GetParam(sData, lCols, bEOF)
      
      pData(CONS_F104_NO) = GetParam(sData, lCols, bEOF)
      pData(CONS_F104_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONS_F20_NO) = GetParam(sData, lCols, bEOF)
      pData(CONS_F20_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONS_EA2_NO) = GetParam(sData, lCols, bEOF)
      pData(CONS_EA2_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONS_BUY_ORG_NAME) = GetParam(sData, lCols, bEOF)
      
      pData(CONS_F122_NO) = GetParam(sData, lCols, bEOF)
      pData(CONS_F122_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONS_F128_1_NO) = GetParam(sData, lCols, bEOF)
      pData(CONS_F128_1_DATE) = ThaiDate(GetParam(sData, lCols, bEOF))
      
      pData(CONS_AMOUNT) = Format_Number(GetParam(sData, lCols, bEOF))
      
      
      MArray.Add pData
      If bEOF Then Exit For
   Next lRows

   mGridEX.Rebind
'
   LoadData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Sub txtF128_NO_Change()
On Error GoTo ErrHandle

   MArray.Clear
   mGridEX.Rebind
   cmdPrint.Enabled = False
   chkToFile.value = False
   Frame3.Enabled = False
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtF128_NO_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.filename = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "csv"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = FilterPic
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.filename
   
   If PathName = "" Then
      txtToFile.Text = ""
      txtToFile.Locked = True
      chkToFile.value = Unchecked
      cmdToFile.Enabled = False
      GoTo BEFORE_EXIT
   Else
      txtToFile.Text = PathName
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SelectFile")
   Err.Raise gErrhandler.LastErrNo, "SelectFile", gErrhandler.LastErrMsg
End Sub

