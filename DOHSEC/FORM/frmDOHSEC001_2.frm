VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{0357D97A-FA53-484E-8B28-3B1BDAD37129}#5.2#0"; "SMTISC5.ocx"
Begin VB.Form frmDOHSEC001_2 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Version"
   ClientHeight    =   8175
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11865
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   ScaleHeight     =   8175
   ScaleWidth      =   11865
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExit 
      Appearance      =   0  'Flat
      Caption         =   "ออก"
      Height          =   360
      Left            =   10200
      MaskColor       =   &H80000012&
      TabIndex        =   15
      Top             =   7560
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin DOHSEC.ucrLookupApp usrApp 
      Height          =   375
      Left            =   405
      TabIndex        =   0
      Top             =   180
      Width           =   5865
      _ExtentX        =   10345
      _ExtentY        =   661
      clr_bk          =   16777215
      caption         =   "ชื่อระบบงาน :"
   End
   Begin SmartUI.SUIFrame SUIFrame2 
      Height          =   2010
      Left            =   405
      TabIndex        =   16
      TabStop         =   0   'False
      Top             =   555
      Width           =   5490
      _ExtentX        =   9684
      _ExtentY        =   3545
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   " ประกาศ "
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.CommandButton cmdEditMsg 
         Appearance      =   0  'Flat
         Caption         =   "แก้ไขข้อความ"
         Height          =   360
         Left            =   4245
         MaskColor       =   &H80000012&
         TabIndex        =   28
         Top             =   1200
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   300
         Index           =   1
         Left            =   3585
         TabIndex        =   27
         Top             =   1560
         Width           =   300
      End
      Begin VB.CommandButton cmdDate 
         Caption         =   "..."
         Height          =   300
         Index           =   0
         Left            =   3585
         TabIndex        =   26
         Top             =   1200
         Width           =   300
      End
      Begin MSMask.MaskEdBox txtStartDate 
         Height          =   300
         Left            =   2370
         TabIndex        =   1
         Top             =   1200
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.CommandButton cmdConfMsg 
         Appearance      =   0  'Flat
         Caption         =   "บันทึก"
         Height          =   360
         Left            =   4245
         MaskColor       =   &H80000012&
         TabIndex        =   3
         Top             =   1560
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin MSMask.MaskEdBox txtEndDate 
         Height          =   300
         Left            =   2370
         TabIndex        =   2
         Top             =   1560
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin RichTextLib.RichTextBox rtfField 
         Height          =   855
         Left            =   960
         TabIndex        =   30
         Top             =   240
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   1508
         _Version        =   393217
         Enabled         =   -1  'True
         ReadOnly        =   -1  'True
         ScrollBars      =   2
         TextRTF         =   $"frmDOHSEC001_2.frx":0000
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "TH SarabunPSK"
            Size            =   18
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันสิ้นสุดการแสดงข้อความ : "
         ForeColor       =   &H00000000&
         Height          =   345
         Index           =   3
         Left            =   210
         TabIndex        =   23
         Top             =   1545
         Width           =   2145
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่เริ่มแสดงข้อความ : "
         ForeColor       =   &H00FF0000&
         Height          =   345
         Index           =   2
         Left            =   570
         TabIndex        =   22
         Top             =   1200
         Width           =   1785
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ข้อความ ประกาศ : "
         ForeColor       =   &H00FF0000&
         Height          =   435
         Index           =   0
         Left            =   -120
         TabIndex        =   17
         Top             =   240
         Width           =   1065
      End
   End
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   4650
      Left            =   405
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   2760
      Width           =   11145
      _ExtentX        =   19659
      _ExtentY        =   8202
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   " Version เก่าที่อนุญาต "
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.TextBox txtAllowMsg 
         BackColor       =   &H00FEF8EB&
         Height          =   975
         Left            =   1920
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         Top             =   3000
         Width           =   7695
      End
      Begin GridEX20.GridEX GridEX1 
         Height          =   1995
         Left            =   240
         TabIndex        =   7
         Top             =   360
         Width           =   10545
         _ExtentX        =   18600
         _ExtentY        =   3519
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         TabKeyBehavior  =   1
         HideSelection   =   2
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         ContScroll      =   -1  'True
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         ColumnsCount    =   2
         Column(1)       =   "frmDOHSEC001_2.frx":0083
         Column(2)       =   "frmDOHSEC001_2.frx":014B
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmDOHSEC001_2.frx":01EF
         FormatStyle(2)  =   "frmDOHSEC001_2.frx":02AB
         FormatStyle(3)  =   "frmDOHSEC001_2.frx":0407
         FormatStyle(4)  =   "frmDOHSEC001_2.frx":04B7
         FormatStyle(5)  =   "frmDOHSEC001_2.frx":056B
         FormatStyle(6)  =   "frmDOHSEC001_2.frx":0643
         ImageCount      =   0
         PrinterProperties=   "frmDOHSEC001_2.frx":06FB
      End
      Begin SmartUI.SUITextCtrl txtAllowVersion 
         Height          =   345
         Left            =   405
         TabIndex        =   8
         Top             =   2535
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1500"
         caption         =   "Version : "
         captioncolor    =   16711680
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   -1  'True
         appearance      =   0
      End
      Begin VB.Frame fraMode 
         BorderStyle     =   0  'None
         ClipControls    =   0   'False
         Height          =   375
         Left            =   240
         TabIndex        =   19
         Top             =   4080
         Width           =   4380
         Begin VB.CommandButton cmdSvc 
            Appearance      =   0  'Flat
            Caption         =   "ลบ"
            Height          =   360
            Index           =   2
            Left            =   2535
            MaskColor       =   &H80000012&
            TabIndex        =   12
            Top             =   0
            WhatsThisHelpID =   2
            Width           =   1170
         End
         Begin VB.CommandButton cmdSvc 
            Appearance      =   0  'Flat
            Caption         =   "แก้ไข"
            Height          =   360
            Index           =   1
            Left            =   1275
            MaskColor       =   &H80000012&
            TabIndex        =   11
            Top             =   0
            WhatsThisHelpID =   2
            Width           =   1170
         End
         Begin VB.CommandButton cmdSvc 
            Appearance      =   0  'Flat
            Caption         =   "เพิ่ม"
            Height          =   360
            Index           =   0
            Left            =   0
            MaskColor       =   &H80000012&
            TabIndex        =   10
            Top             =   0
            WhatsThisHelpID =   2
            Width           =   1170
         End
      End
      Begin VB.Frame fraRetCmd 
         BorderStyle     =   0  'None
         ClipControls    =   0   'False
         Height          =   375
         Left            =   240
         TabIndex        =   21
         Top             =   4080
         Width           =   5145
         Begin VB.CommandButton cmdActSvc 
            Appearance      =   0  'Flat
            Caption         =   "ยกเลิก"
            Height          =   360
            Index           =   1
            Left            =   1260
            MaskColor       =   &H80000012&
            Style           =   1  'Graphical
            TabIndex        =   14
            Top             =   0
            WhatsThisHelpID =   2
            Width           =   1170
         End
         Begin VB.CommandButton cmdActSvc 
            Appearance      =   0  'Flat
            Caption         =   "ตกลง"
            Height          =   360
            Index           =   0
            Left            =   0
            MaskColor       =   &H80000012&
            Style           =   1  'Graphical
            TabIndex        =   13
            Top             =   0
            WhatsThisHelpID =   2
            Width           =   1170
         End
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ข้อความแจ้งเตือน : "
         Height          =   345
         Index           =   1
         Left            =   360
         TabIndex        =   20
         Top             =   3000
         Width           =   1545
      End
   End
   Begin SmartUI.SUIFrame SUIFrame3 
      Height          =   2010
      Left            =   6060
      TabIndex        =   24
      TabStop         =   0   'False
      Top             =   555
      Width           =   5490
      _ExtentX        =   9684
      _ExtentY        =   3545
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   " Version ปัจจุบัน "
      BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      captioncolor    =   0
      bordercolor1    =   4210752
      bordercolor2    =   8421504
      bordercolor3    =   14737632
      backcolor       =   16777215
      backstyle       =   1
      Begin VB.TextBox txtMsg2 
         Height          =   855
         Left            =   960
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   4
         Top             =   240
         Width           =   4455
      End
      Begin VB.CommandButton cmdConfCurVer 
         Appearance      =   0  'Flat
         Caption         =   "บันทึก"
         Height          =   360
         Left            =   4200
         MaskColor       =   &H80000012&
         TabIndex        =   6
         Top             =   1200
         WhatsThisHelpID =   2
         Width           =   1170
      End
      Begin SmartUI.SUITextCtrl txtVersion 
         Height          =   345
         Left            =   120
         TabIndex        =   5
         Top             =   1200
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   609
         enabled         =   "True"
         maxlength       =   "0"
         inputstyle      =   "1"
         passwordchar    =   ""
         BeginProperty captionfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         captionwidth    =   "1500"
         caption         =   "Version ปัจจุบัน : "
         captioncolor    =   16711680
         backcolor       =   -2147483633
         BeginProperty textfont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         text            =   ""
         textcolor       =   0
         textbackcolor   =   -2147483643
         textdisablefgcolor=   0
         textdisablebkcolor=   -2147483633
         textlockedcolor =   -2147483643
         textalignment   =   0
         bordercolor     =   -2147483642
         hinttext        =   ""
         tabonenter      =   -1  'True
         locked          =   0   'False
         appearance      =   0
      End
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "ข้อความ กรณีไม่ อนุญาต ใช้งาน : "
         ForeColor       =   &H00FF0000&
         Height          =   1035
         Index           =   6
         Left            =   0
         TabIndex        =   25
         Top             =   240
         Width           =   885
      End
   End
   Begin SMTISC5.SmarTISc SmarTISc1 
      Height          =   375
      Left            =   6870
      TabIndex        =   29
      Top             =   5250
      Width           =   465
      _ExtentX        =   820
      _ExtentY        =   661
   End
End
Attribute VB_Name = "frmDOHSEC001_2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmDOHSEC001_2"

Private Const OBJECT_CODE As String = "SECS002"
Private Const EM_GETSEL = &HB0
Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" _
    (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    
Private Const CN_APP_VERSION& = 0
Private Const CN_MSG& = 1
Private Const CN_COL_COUNT& = 2

Private mLock As clsLockUI
Public m_Parent As Form
Public MaxFileSize As String
Public AppID As String
Public AppCode As String
Public AppName As String
Public GridRow As Long
Private m_sMode As String 'ADD, UPDATE, DELETE
Private m_arr As CgrdArray
Private WithEvents m_grd As CGridEX
Attribute m_grd.VB_VarHelpID = -1
Private FileID As String
Private FileName As String
Private loadRtfComplete As Boolean

'#################  notice ##################
Public gNoticePath As String
Public gNoticeFileType As String


Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub cmdActSvc_Click(Index As Integer)
On Error GoTo ErrHandle
Dim i As Long
Dim r As Boolean, ErrMsg As String, ctrl As Control
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Select Case Index
      Case 0 'OK
         If m_sMode = "ADD" Then
            r = SEC_InsAppAllow(ErrMsg, ctrl)
         ElseIf m_sMode = "UPDATE" Then
            r = SEC_UpdAppAllow(ErrMsg, ctrl)
         ElseIf m_sMode = "DELETE" Then
            r = SEC_DelAppAllow(ErrMsg)
         Else
            ErrMsg = "Invalid program mode"
         End If
         If Not r Then
            ErrMsg = Replace(ErrMsg, "$0", " Version ")
            ShowMsg ErrMsg, vbInformation
            mLock.UnlockUI
            If Not ctrl Is Nothing Then
               ctrl.SetFocus
            End If
            GoTo BEFORE_EXIT
         End If
         
      Case 1 'Cancel
         i = GridEX1.RowIndex(GridEX1.Row)
         If i <= 0 Then
            txtAllowVersion.Text = ""
            txtAllowMsg.Text = ""
         Else
            txtAllowVersion.Text = m_arr(i, CN_APP_VERSION)
            txtAllowMsg.Text = m_arr(i, CN_MSG)
         End If
   End Select
   
   fraMode.Visible = True
   fraRetCmd.Visible = False
   txtAllowVersion.Locked = True
   txtAllowMsg.Locked = True
   txtAllowMsg.BackColor = 16709867
   m_sMode = ""
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdActSvc_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfCurVer_Click()
On Error GoTo ErrHandle
Dim ErrMsg As String
Dim ctrl As Control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If SEC_SaveVersionCurrent(ErrMsg, ctrl) Then
      ShowMsg "บันทึกข้อมูล Version ปัจจุบัน เรียบร้อยแล้ว", vbInformation
   Else
      ShowMsg ErrMsg, vbInformation
      If Not (ctrl Is Nothing) Then
         mLock.UnlockUI
         ctrl.SetFocus
      End If
   End If
   'Call frmDOHSEC001.SEC_LstApp(ErrMsg)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfCurVer_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdConfMsg_Click()
On Error GoTo ErrHandle
Dim ErrMsg As String
Dim ctrl As Control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If SEC_SaveAppMsg(ErrMsg, ctrl) Then
      ShowMsg "บันทึกข้อมูล ประกาศ เรียบร้อยแล้ว", vbInformation
   Else
      ShowMsg ErrMsg, vbInformation
      If Not (ctrl Is Nothing) Then
         mLock.UnlockUI
         ctrl.SetFocus
      End If
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdConfMsg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Select Case Index
      Case 0
         LK_SelectCalendar True, Me, txtStartDate
         
      Case 1
         LK_SelectCalendar True, Me, txtEndDate
   End Select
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

Private Sub cmdEditMsg_Click()
On Error GoTo ErrHandle

   Dim frm As frmDOHSEC008
   Set frm = New frmDOHSEC008
   frm.FileName = FileName
   frm.pMaxFileSize = MaxFileSize
   Load frm
   frm.Show vbModal
   If Not frm.IsCancel Then
      FileName = frm.FileName
      rtfField.FileName = FileName
   End If
   Unload frm
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditMsg_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   Dim frm As frmDOHSEC001
   Set frm = New frmDOHSEC001
   frm.tmpRow = GridRow
   OpenFormChild frm
   Unload Me
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub


Private Sub cmdSvc_Click(Index As Integer)
Dim Row As Long
   Select Case Index
      Case 0 'Add
         m_sMode = "ADD"
         fraMode.Visible = False
         fraRetCmd.Visible = True
         txtAllowVersion.Text = ""
         txtAllowVersion.Locked = False
         txtAllowMsg.Text = ""
         txtAllowMsg.Locked = False
         txtAllowMsg.BackColor = vbWhite
         txtAllowVersion.SetFocus
         
      Case 1 'Update
         Row = GridEX1.RowIndex(GridEX1.Row)
         If Row = 0 Then
            ShowMsg "โปรดเลือกรายการที่ต้องการแก้ไข", vbInformation
            Exit Sub
         End If
         fraMode.Visible = False
         fraRetCmd.Visible = True
         m_sMode = "UPDATE"
         txtAllowVersion.Locked = False
         txtAllowMsg.Locked = False
         txtAllowMsg.BackColor = vbWhite
         txtAllowVersion.SetFocus
         
      Case 2 'Delete
         Row = GridEX1.RowIndex(GridEX1.Row)
         If Row = 0 Then
            ShowMsg "โปรดเลือกรายการที่ต้องการลบ", vbInformation
            Exit Sub
         End If
         fraMode.Visible = False
         fraRetCmd.Visible = True
         m_sMode = "DELETE"
         cmdActSvc(0).SetFocus
   End Select
   
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
Dim ErrMsg As String
   loadRtfComplete = False
   Set mLock = New clsLockUI
   mLock.Init Me
   Theme_SetForm Me
   txtVersion.CaptionColor = &HFF0000
   txtAllowVersion.CaptionColor = &HFF0000
   Init_Control
   If Len(AppCode) > 0 Then
      If usrApp.AssignByAppCode(AppCode, ErrMsg) Then
         If Not SEC_GetAppMsg(ErrMsg) Then
            ShowMsg ErrMsg, vbInformation
         End If
         
         If Not SEC_GetVersionCurrent(ErrMsg) Then
            ShowMsg ErrMsg, vbInformation
         End If
         
         If Not SEC_LstAppAllow(ErrMsg) Then
            ShowMsg ErrMsg, vbInformation
         End If
      Else
         ShowMsg ErrMsg, vbInformation
      End If

   End If
   getRTF
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
    Err.Raise gErrhandler.LastErrNo, "Form_Load", gErrhandler.LastErrMsg
End Sub
Private Sub getRTF()
On Error GoTo ErrHandle
   
   Dim mSmtis As clsSmtis
   Dim ErrMsg As String
   
   gNoticePath = App.path & "\notice\"
   gNoticeFileType = ".rtf"
   
   Set mSmtis = New clsSmtis
   
   If FileID <> "" Then
      If mSmtis.Connect(SmarTISc1) Then
         If mSmtis.RecvFile(SmarTISc1, gNoticePath, APP_CODE & gNoticeFileType, FileID) Then
            FileName = gNoticePath & APP_CODE & gNoticeFileType
            rtfField.FileName = FileName

         Else
         End If
         Call mSmtis.DisConnect(SmarTISc1)
      End If
   Else
      FileName = ""
      rtfField.Text = ""
      If Not SASC_CallService("SEC_GetMsgFileId", ErrMsg, g_lTOTrans) Then Exit Sub
      FileID = val(g_SASC.GetValue("FILE_ID"))
   End If
   
   loadRtfComplete = True
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "getRTF")
   Err.Raise gErrhandler.LastErrNo, "getRTF", gErrhandler.LastErrMsg
End Sub
Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set m_arr = Nothing
   Set m_grd = Nothing
   frmMain.lblFormCaption = MAIN_SCREEN_CAPTION & "-" & m_Parent.Caption
   frmMain.lblStatusbar(2).Caption = "หน้าจอ : " & m_Parent.ObjCode
   m_Parent.ZOrder
   Set m_Parent = Nothing
   Set frmDOHSEC001_2 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub





Private Sub GridEX1_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle
Dim Row As Long
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row <= 0 Then
      txtAllowVersion.Text = ""
      txtAllowMsg.Text = ""
   Else
      txtAllowVersion.Text = m_arr(Row, CN_APP_VERSION)
      txtAllowMsg.Text = m_arr(Row, CN_MSG)
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridEX1_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub rtfField_Change()
On Error GoTo ErrHandle
   
   If Not loadRtfComplete Then GoTo BEFORE_EXIT
   If FileName <> "" Then
      rtfField.FileName = FileName
   Else
      rtfField.Text = ""
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "rtfField_Change")
   Err.Raise gErrhandler.LastErrNo, "rtfField_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtEndDate_GotFocus()
On Error GoTo ErrHandle
   txtEndDate.SelStart = 0
   txtEndDate.SelLength = 2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEndDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtEndDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtEndDate_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim l As Long
   If KeyCode <> 8 And KeyCode <> 37 Then
      l = SendMessageLong(txtEndDate.hWnd, EM_GETSEL, 0, 0&) \ &H10000
      If l = 0 Then
         txtEndDate.SelStart = 0
         txtEndDate.SelLength = 2
      ElseIf l = 3 Then
         txtEndDate.SelStart = 3
         txtEndDate.SelLength = 2
      ElseIf l = 6 Then
         txtEndDate.SelStart = 6
         txtEndDate.SelLength = 4
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEndDate_KeyUp")
   Err.Raise gErrhandler.LastErrNo, "txtEndDate_KeyUp", gErrhandler.LastErrMsg
End Sub

Private Sub txtStartDate_GotFocus()
On Error GoTo ErrHandle
   txtStartDate.SelStart = 0
   txtStartDate.SelLength = 2
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtStartDate_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtStartDate_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtStartDate_KeyUp(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
Dim l As Long
   
   If KeyCode <> 8 And KeyCode <> 37 Then
      l = SendMessageLong(txtStartDate.hWnd, EM_GETSEL, 0, 0&) \ &H10000
      If l = 0 Then
         txtStartDate.SelStart = 0
         txtStartDate.SelLength = 2
      ElseIf l = 3 Then
         txtStartDate.SelStart = 3
         txtStartDate.SelLength = 2
      ElseIf l = 6 Then
         txtStartDate.SelStart = 6
         txtStartDate.SelLength = 4
      End If
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtStartDate_KeyUp")
   Err.Raise gErrhandler.LastErrNo, "txtStartDate_KeyUp", gErrhandler.LastErrMsg
End Sub

Private Function SEC_SaveAppMsg(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim d1 As String, d2 As String, s As String
   
   Dim filesize As Long

   
   If Not Validate_Range(rtfField.Text, 1, 2000, "ข้อความประกาศ", ErrMsg) Then
      Set ctrl = rtfField
      Exit Function
   End If
      
   If Not Validate_Date(txtStartDate.Text, "วันที่เริ่มแสดงข้อความ", d1, ErrMsg) Then
      Set ctrl = txtStartDate
      Exit Function
   End If
   
   If Not Validate_Date(txtEndDate.Text, "วันสิ้นสุดการแสดงข้อความ", d2, ErrMsg, False) Then
      Set ctrl = txtEndDate
      Exit Function
   End If
   
   If d2 <> "" And d1 > d2 Then
      ErrMsg = "วันสิ้นสุดการแสดงข้อความต้องมีค่ามากกว่าวันที่เริ่มแสดงข้อความ"
      Set ctrl = txtStartDate
      Exit Function
   End If
   
   If FileID = "" Then Exit Function
   
   'filesize = File
      
   filesize = FileLen(FileName) ' bytes
   
   If MaxFileSize = "" Then
      ErrMsg = "ไม่สามารถสร้างไฟล์ได้เนื่องจากยังไม่มีการกำหนด NOTICE_MAX_FILE_SIZE"
      Set ctrl = rtfField
      Exit Function
   ElseIf CDbl(MaxFileSize) < filesize Then
      ErrMsg = "ไม่สามารถบันทึกไฟล์ได้เนื่องจากขนาดไฟล์ใหญ่กว่าที่กำหนดไว้ ( " & MaxFileSize & " bytes )"
      Set ctrl = cmdEditMsg
      Exit Function
   End If
   
   
   If FileID <> "" And FileName <> "" Then
      AddImage_ToSever FileName, FileID
   End If
   
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("MSG", rtfField.Text, ErrMsg) Then Exit Function
   If Not SASC_AddValue("START_DATE", d1, ErrMsg) Then Exit Function
   If Not SASC_AddValue("END_DATE", d2, ErrMsg) Then Exit Function
   If Not SASC_AddValue("FILE_ID", FileID, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_SaveAppMsg", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   SEC_SaveAppMsg = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_SaveAppMsg")
   Err.Raise gErrhandler.LastErrNo, "SEC_SaveAppMsg", gErrhandler.LastErrMsg
End Function


Private Function SEC_SaveVersionCurrent(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim d1 As String, d2 As String, s As String
   If Not Validate_Range(txtMsg2.Text, 1, SIZE_MSG, "ข้อความกรณีไม่อนุญาตใช้งาน", ErrMsg) Then
      Set ctrl = txtMsg2
      Exit Function
   End If
      
   If Not Validate_Range(txtVersion.Text, 1, SIZE_APP_VERSION, "Version ปัจจุบัน", ErrMsg) Then
      Set ctrl = txtVersion
      Exit Function
   End If
   
      
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_VERSION", txtVersion.Text, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_NOTALLOW_MSG", txtMsg2.Text, ErrMsg) Then Exit Function
      
   If Not SASC_CallService("SEC_SaveVersionCurrent", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   SEC_SaveVersionCurrent = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_SaveVersionCurrent")
   Err.Raise gErrhandler.LastErrNo, "SEC_SaveVersionCurrent", gErrhandler.LastErrMsg
End Function

Private Function SEC_GetAppMsg(ByVal ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   Dim dateEnd As String
   
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_GetAppMsg", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   If val(g_SASC.GetValue("RECORD_COUNT")) <> 0 Then
      'rtfField.Text = g_SASC.GetValue("MSG")
      FileID = g_SASC.GetValue("FILE_ID")
      txtStartDate.Text = DateFormat(g_SASC.GetValue("START_DATE"), dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA, False)
      dateEnd = g_SASC.GetValue("END_DATE")
      If dateEnd <> "" Then
         txtEndDate.Text = DateFormat(dateEnd, dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA, False)
      End If
   Else
      '.Text = ""
      txtStartDate.Text = "__/__/____"
      txtEndDate.Text = "__/__/____"
   End If
   SEC_GetAppMsg = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_GetAppMsg")
   Err.Raise gErrhandler.LastErrNo, "SEC_GetAppMsg", gErrhandler.LastErrMsg
End Function

Private Sub loadRTF()
On Error GoTo ErrHandle
'   '******** get smartis host and port *************
'   If Get_HostSmartis Then
'   End If
'
'   '******** get message file (if message file id exist and smartis host&port exist) *************
'   If sMsgFileId <> "" And gHostSmtisNotice <> "" And gPortSmtisNotice <> "" Then
'      Dim mSmtis As clsSmtis
'      Set mSmtis = New clsSmtis
'      If mSmtis.Connect(frmMain.SmarTISc1, gSmtisConnectType.Notice) Then
'         If mSmtis.RecvFile(frmMain.SmarTISc1, gNoticePath, APP_CODE & gNoticeFileType, sMsgFileId) Then
'            frmMain.lblDisplay_msg.FileName = gNoticePath & APP_CODE & gNoticeFileType
'         End If
'         Call mSmtis.DisConnect(frmMain.SmarTISc1)
'      End If
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "loadRTF")
   Err.Raise gErrhandler.LastErrNo, "loadRTF", gErrhandler.LastErrMsg
End Sub


Private Function SEC_GetVersionCurrent(ByVal ErrMsg As String) As Boolean
On Error GoTo ErrHandle
   'Call Service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_GetVersionCurrent", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   
   If val(g_SASC.GetValue("RECORD_COUNT")) <> 0 Then
      txtMsg2.Text = g_SASC.GetValue("APP_NOTALLOW_MSG")
      txtVersion.Text = g_SASC.GetValue("APP_VERSION")
     ' FileID = g_SASC.GetValue("FILE_ID")
   Else
      txtMsg2.Text = ""
      txtVersion.Text = ""
   End If
   SEC_GetVersionCurrent = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_GetVersionCurrent")
   Err.Raise gErrhandler.LastErrNo, "SEC_GetVersionCurrent", gErrhandler.LastErrMsg
End Function

Private Function SEC_LstAppAllow(ByRef ErrMsg As String, Optional ByVal Version As String = "") As Boolean
On Error GoTo ErrHandle
Dim i As Long, n As Long
Dim arr(0 To CN_COL_COUNT - 1) As String
   If Not Validate_Range(AppCode, 1, SIZE_APP_VERSION, "ระบบงาน :", ErrMsg) Then
      Exit Function
   End If
   
   
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_LstAppAllow", ErrMsg, g_lTOSearch) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   m_arr.Clear
   n = val(g_SASC.GetValue("RECORD_COUNT"))
   For i = 0 To n - 1
      arr(CN_APP_VERSION) = g_SASC.GetValue("APP_VERSION", i)
      arr(CN_MSG) = g_SASC.GetValue("MSG", i)

      m_arr.Add arr
   Next i
   m_grd.Rebind
   If Len(Version) > 0 Then
      For i = 1 To m_arr.ItemCount
         If m_arr(i, CN_APP_VERSION) = Version Then
            GridEX1.Row = i
            GridEX1.EnsureVisible i
            Exit For
         End If
      Next i
   End If
   SEC_LstAppAllow = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_LstAppAllow")
   Err.Raise gErrhandler.LastErrNo, "SEC_LstAppAllow", gErrhandler.LastErrMsg
End Function

Private Function SEC_InsAppAllow(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim app_version As String, MSG As String
   'Validate input
   If Not Validate_Range(AppCode, 1, SIZE_APP_VERSION, "ระบบงาน :", ErrMsg) Then
      Exit Function
   End If
   
   If Not Validate_Range(txtAllowVersion.Text, 1, SIZE_APP_VERSION, "version", ErrMsg) Then
      Set ctrl = txtAllowVersion
      Exit Function
   End If
   app_version = txtAllowVersion.Text
   
   If Not Validate_Range(txtAllowMsg.Text, 0, SIZE_MSG, "ข้อความแจ้งเตือน", ErrMsg) Then
      Set ctrl = txtAllowMsg
      Exit Function
   End If
   MSG = txtAllowMsg.Text
   'Call service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_VERSION", app_version, ErrMsg) Then Exit Function
   If Not SASC_AddValue("MSG", MSG, ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_InsAppAllow", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then
      Set ctrl = txtAllowVersion
      Exit Function
   End If
   'Refresh grid
   If Not SEC_LstAppAllow(ErrMsg, app_version) Then Exit Function
   SEC_InsAppAllow = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_InsAppAllow")
   Err.Raise gErrhandler.LastErrNo, "SEC_InsAppAllow", gErrhandler.LastErrMsg
End Function

Private Function SEC_UpdAppAllow(ByRef ErrMsg As String, ByRef ctrl As Control) As Boolean
On Error GoTo ErrHandle
Dim app_version As String, MSG As String
Dim Row As Long
   
   Row = GridEX1.RowIndex(GridEX1.Row)
   
   'Validate input
   If Not Validate_Range(AppCode, 1, SIZE_APP_VERSION, "ระบบงาน :", ErrMsg) Then
      Exit Function
   End If
   
   If Not Validate_Range(txtAllowVersion.Text, 1, SIZE_APP_VERSION, "version", ErrMsg) Then
      Set ctrl = txtAllowVersion
      Exit Function
   End If
   app_version = txtAllowVersion.Text
   
   If Not Validate_Range(txtAllowMsg.Text, 0, SIZE_MSG, "ข้อความแจ้งเตือน", ErrMsg) Then
      Set ctrl = txtAllowMsg
      Exit Function
   End If
   MSG = txtAllowMsg.Text
   'Call service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_VERSION", m_arr(Row, CN_APP_VERSION), ErrMsg) Then Exit Function
   If Not SASC_AddValue("NEW_VERSION", app_version, ErrMsg) Then Exit Function
   If Not SASC_AddValue("MSG", MSG, ErrMsg) Then Exit Function
   If Not SASC_CallService("SEC_UpdAppAllow", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   'Refresh grid
   If Not SEC_LstAppAllow(ErrMsg, app_version) Then Exit Function
   SEC_UpdAppAllow = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_UpdAppAllow")
   Err.Raise gErrhandler.LastErrNo, "SEC_UpdAppAllow", gErrhandler.LastErrMsg
End Function

Private Function SEC_DelAppAllow(ByRef ErrMsg As String) As Boolean
On Error GoTo ErrHandle
Dim Row As Long

   If Not Validate_Range(AppCode, 1, SIZE_APP_VERSION, "ระบบงาน", ErrMsg) Then
      Exit Function
   End If
   
   Row = GridEX1.RowIndex(GridEX1.Row)
   If Row <= 0 Then
      SEC_DelAppAllow = True
      Exit Function
   End If
   
   'Call service
   If Not SASC_AddValue("USER_ID", g_UserInfo.UserID, ErrMsg) Then Exit Function
   If Not SASC_AddValue("USER_NAME", g_UserInfo.UserName, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_CODE", AppCode, ErrMsg) Then Exit Function
   If Not SASC_AddValue("APP_VERSION", m_arr(Row, CN_APP_VERSION), ErrMsg) Then Exit Function
   
   If Not SASC_CallService("SEC_DelAppAllow", ErrMsg, g_lTOTrans) Then Exit Function
   If Not SASC_RetOK(ErrMsg) Then Exit Function
   'Refresh grid
   If Not SEC_LstAppAllow(ErrMsg) Then Exit Function
   SEC_DelAppAllow = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SEC_DelAppAllow")
   Err.Raise gErrhandler.LastErrNo, "SEC_DelAppAllow", gErrhandler.LastErrMsg
End Function


Private Sub usrApp_CodeChange()
On Error GoTo ErrHandle
Dim ErrMsg As String
Dim ctrl As Control

   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Len(usrApp.APP_CODE) = 0 Then
      AppID = ""
      AppCode = ""
      AppName = ""
      'txtMsg.Enabled = False
      'txtMsg.Text = ""
      txtStartDate.Enabled = False
      txtStartDate.Text = "__/__/____"
      txtEndDate.Enabled = False
      txtEndDate.Text = "__/__/____"
      cmdConfMsg.Enabled = False
      
      txtMsg2.Enabled = False
      txtMsg2.Text = ""
      txtVersion.Enabled = False
      txtVersion.Text = ""
      cmdConfCurVer.Enabled = False
      
      m_arr.Clear
      m_grd.Rebind
      txtAllowMsg.Enabled = False
      txtAllowMsg.Text = ""
      txtAllowVersion.Enabled = False
      txtAllowVersion.Text = ""
      cmdSvc(0).Enabled = False
      cmdSvc(1).Enabled = False
      cmdSvc(2).Enabled = False
   Else
      
      AppID = usrApp.APP_ID
      AppCode = usrApp.APP_CODE
      AppName = usrApp.APP_NAME
      If Not SEC_GetAppMsg(ErrMsg) Then
         ShowMsg ErrMsg, vbInformation
      End If
      
      If Not SEC_GetVersionCurrent(ErrMsg) Then
         ShowMsg ErrMsg, vbInformation
      End If
      Call getRTF
      If Not SEC_LstAppAllow(ErrMsg) Then
         ShowMsg ErrMsg, vbInformation
      End If
      
      'txtMsg.Enabled = True
      txtStartDate.Enabled = True
      txtEndDate.Enabled = True
      cmdConfMsg.Enabled = True
      
      txtMsg2.Enabled = True
      txtVersion.Enabled = True
      cmdConfCurVer.Enabled = True
      
      txtAllowMsg.Enabled = True
      txtAllowVersion.Enabled = True
      cmdSvc(0).Enabled = True
      cmdSvc(1).Enabled = True
      cmdSvc(2).Enabled = True
   End If

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "usrApp_CodeChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Init_Control()
On Error GoTo ErrHandle
Dim col As JSColumn

   GridEX1.AllowAddNew = False
   GridEX1.AllowDelete = False
   GridEX1.AllowEdit = False
   GridEX1.Columns.Clear
   Set col = GridEX1.Columns.Add("Version", jgexText, jgexEditTextBox)
   col.Width = 1000
   col.HeaderAlignment = jgexAlignCenter
   col.TextAlignment = jgexAlignCenter
   Set col = GridEX1.Columns.Add("ข้อความแจ้งเตือน", jgexText, jgexEditTextBox)
   col.Width = 3000
   col.HeaderAlignment = jgexAlignCenter
      
   Set m_arr = New CgrdArray
   m_arr.Init CN_COL_COUNT
   Set m_grd = New CGridEX
   Call m_grd.InitObject(GridEX1, m_arr, , True)
   Theme_SetGrid m_grd

   m_grd.Rebind
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Init_Control")
   Err.Raise gErrhandler.LastErrNo, "Init_Control", gErrhandler.LastErrMsg
End Sub

Public Function LK_SelectCalendar(ByVal AllowClear As Boolean, ByVal Parent As Form, ByRef MskEdBox As MaskEdBox) As Boolean
On Error GoTo ErrHandle
Dim frm As frmCalendar
Dim ret As Boolean
Dim dRet As Boolean
Dim s As String
   s = DateFormat(MskEdBox.Text, dfVarStrDDMMYYYY_THA, dfVarStrYYYYMMDD_ENG, False, dRet)
   Set frm = New frmCalendar
   If dRet Then
      frm.OldDate = s
   End If
   frm.Show vbModal, Parent
   If frm.Calendar1.selectDate = "CR" Then
      If AllowClear Then MskEdBox.Text = "__/__/____"
      ret = IIf(AllowClear, True, False)
   ElseIf Len(frm.Calendar1.selectDate) > 0 Then
      MskEdBox.Text = DateFormat(frm.Calendar1.selectDate, dfVarStrYYYYMMDD_ENG, dfVarStrDDMMYYYY_THA)
      ret = True
   Else
      ret = False
   End If
   Unload frm
   LK_SelectCalendar = ret
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   If Not frm Is Nothing Then
      Unload frm
   End If
   Call gErrhandler.LogError(MODULE_NAME, "LK_SelectCalendar")
   Err.Raise gErrhandler.LastErrNo, "LK_SelectCalendar", gErrhandler.LastErrMsg
End Function


Private Function AddImage_ToSever(ByVal sFileName As String, ByVal FileID As Long) As Boolean
On Error GoTo ErrHandle
Dim mSmtis As clsSmtis
Set mSmtis = New clsSmtis

AddImage_ToSever = False

   If Not mSmtis.Connect(SmarTISc1) Then GoTo BEFORE_EXIT
   If Not mSmtis.SendFile(SmarTISc1, sFileName, FileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(SmarTISc1)

AddImage_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "AddImage_ToSever")
   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
End Function


