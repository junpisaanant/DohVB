VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form frmEMSS611 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8745
   ClientLeft      =   60
   ClientTop       =   1575
   ClientWidth     =   11820
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   ScaleHeight     =   8745
   ScaleWidth      =   11820
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraToFile 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00FF0000&
      Height          =   525
      Left            =   5220
      TabIndex        =   14
      Top             =   6510
      Width           =   3555
      Begin EMS.SmartTextBox txtToFile 
         Height          =   315
         Left            =   1170
         TabIndex        =   16
         Top             =   150
         Width           =   1935
         _ExtentX        =   3413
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
      Begin VB.CommandButton cmdToFile 
         Caption         =   "..."
         Height          =   375
         Left            =   3120
         TabIndex        =   17
         Top             =   120
         Width           =   375
      End
      Begin VB.CheckBox chkToFile 
         BackColor       =   &H00FFFFFF&
         Caption         =   "นำลง File :"
         Height          =   285
         Left            =   120
         TabIndex        =   15
         Top             =   150
         Width           =   1095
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
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   4200
      TabIndex        =   13
      Top             =   6630
      Width           =   1005
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10200
      TabIndex        =   20
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   6630
      Width           =   1005
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1050
      TabIndex        =   10
      Top             =   6630
      Width           =   1005
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2100
      TabIndex        =   11
      Top             =   6630
      Width           =   1005
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   8805
      TabIndex        =   18
      Top             =   6630
      Width           =   1335
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   3150
      TabIndex        =   12
      Top             =   6630
      Width           =   1005
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Caption         =   "ข้อมูลยี่ห้อพัสดุ"
      Height          =   6525
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11655
      Begin VB.CommandButton cmdView 
         Caption         =   "..."
         Height          =   300
         Left            =   3480
         TabIndex        =   2
         Top             =   2040
         Width           =   315
      End
      Begin EMS.SmartTextBox txtDateModify 
         Height          =   315
         Left            =   9645
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   6105
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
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
      Begin EMS.SmartTextBox txtUserModify 
         Height          =   315
         Left            =   6345
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   6105
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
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
      Begin EMS.SmartTextBox txtDateCreate 
         Height          =   315
         Left            =   3705
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   6105
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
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
      Begin EMS.SmartTextBox txtUserCreate 
         Height          =   315
         Left            =   645
         TabIndex        =   5
         TabStop         =   0   'False
         Top             =   6105
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         BackColor       =   14936298
         BorderStyle     =   0
         BorderColor     =   14737632
         DisableForeColor=   0
         Enabled         =   0   'False
         MaxValue        =   0
         MaxLength       =   0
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
      Begin EMS.SmartTextBox txtMakeName 
         Height          =   315
         Left            =   2850
         TabIndex        =   3
         Top             =   2430
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   50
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
      Begin EMS.SmartTextBox txtMakeCode 
         Height          =   315
         Left            =   2850
         TabIndex        =   1
         Top             =   2040
         Width           =   585
         _ExtentX        =   1032
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   9999
         MaxLength       =   4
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
         Height          =   315
         Left            =   2850
         TabIndex        =   4
         Top             =   2850
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   250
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
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         ForeColor       =   &H00000000&
         Height          =   195
         Index           =   2
         Left            =   2130
         TabIndex        =   27
         Top             =   2910
         Width           =   675
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ยี่ห้อพัสดุ"
         ForeColor       =   &H00FF0000&
         Height          =   195
         Index           =   1
         Left            =   2190
         TabIndex        =   26
         Top             =   2490
         Width           =   615
      End
      Begin VB.Label lblData 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "รหัสยี่ห้อพัสดุ"
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   0
         Left            =   1905
         TabIndex        =   25
         Top             =   2100
         Width           =   900
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   195
         Index           =   5
         Left            =   5595
         TabIndex        =   24
         Top             =   6165
         Width           =   675
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   195
         Index           =   6
         Left            =   8700
         TabIndex        =   23
         Top             =   6165
         Width           =   885
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่สร้าง"
         Height          =   195
         Index           =   4
         Left            =   3000
         TabIndex        =   22
         Top             =   6165
         Width           =   645
      End
      Begin VB.Label lblData 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้สร้าง"
         Height          =   195
         Index           =   3
         Left            =   120
         TabIndex        =   21
         Top             =   6165
         Width           =   435
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10200
      TabIndex        =   19
      Top             =   6630
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS611"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Public mLogin As Boolean
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS611"
Private Const FORM_TITLE = "ข้อมูลยี่ห้อพัสดุ"
Private Const SCREEN_ID = "EMSS611"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private iModeOld As Enum_ScrMode

Private sMakeCodeOld As String

Private strMakeCodeOld As String

Private on_first_load As Boolean

Private m_colClsMake As Collection
Private m_colClsMakeOld As Collection
Private mPrint_CODE_Fr As String
Private mPrint_CODE_To As String
Private mPrint_MAKE_NAME As String
Private mOld_Doc_no As String


'##################################################################################################
'### Property #### Property #### Property #### Property #### Property #### Property #### Property #
'##################################################################################################
Public Property Let Mode(pData As Enum_ScrMode)
   iMode = pData
End Property

Private Sub chkToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If chkToFile.value = Checked Then
      cmdToFile.enabled = True
      txtToFile.Locked = False
      txtToFile.Text = gAppPathReport & SCREEN_ID & ".txt"
   Else
      cmdToFile.enabled = False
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

''#################################################################################################
''##########  InterFace  ##########  InterFace  ##########  InterFace  ###########  InterFace  ####
''#################################################################################################
''-------------------------------------------------------------------------------------------------
''                                           Command_Button_Event
''-------------------------------------------------------------------------------------------------
Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   iModeOld = iMode
   iMode = Add
   Set m_colClsMakeOld = m_colClsMake
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call ClearField
   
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
   
   iModeOld = iMode
   
   Call MyCancelClick
   mLock.UnlockUI
   If Not txtMakeCode.enabled Then
      txtMakeCode.enabled = True
   End If
   txtMakeCode.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub MyCancelClick()
On Error GoTo ErrHandle

   iMode = iModeOld
   
'   Set m_colClsMake = m_colClsMakeOld
'   If m_colClsMake Is Nothing Then
'      iMode = Initial
'      GoTo BEFORE_EXIT
'   Else
'      If Not m_colClsMake.count > 0 Then
'         iMode = Initial
'         GoTo BEFORE_EXIT
'      Else
'         iMode = ready
'      End If
'   End If
      
   If iMode = Add Then
      iMode = Initial
      Call ClearField
   Else
      Call LoadAll
      If Not GetData Then
         iMode = Ready
         GoTo BEFORE_EXIT
      End If
      Call LoadAll
      iMode = Ready  'ต้องไว้หลัง LoadAll
   End If
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCancelClick")
   Err.Raise gErrhandler.LastErrNo, "MyCancelClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not MyDeleteClick Then
      mLock.UnlockUI
      If Not txtMakeCode.enabled Then
         txtMakeCode.enabled = True
      End If
      txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   Call ClearData
   Call ClearField
   iMode = Initial
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MyDeleteClick() As Boolean
On Error GoTo ErrHandle
   MyDeleteClick = False
   If MsgBox(GetMsg(Delete_Data_Confirm), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbYes Then
      If Not DeleteData Then
         GoTo BEFORE_EXIT
      End If
   Else
      GoTo BEFORE_EXIT
   End If
   MyDeleteClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyDeleteClick")
   Err.Raise gErrhandler.LastErrNo, "MyDeleteClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iModeOld = iMode
   iMode = edit
   Set m_colClsMakeOld = m_colClsMake
   Call SetMode(Me, iMode)
   Call SetButton(iMode)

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
   Me.Hide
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

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim errcode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

   frmEMSS611p.pSCREEN_ID = SCREEN_ID
   frmEMSS611p.Show vbModal
   
   If frmEMSS611p.SelectPrint Then
      mPrint_CODE_Fr = frmEMSS611p.MAKE_CODE_FR
      mPrint_CODE_To = frmEMSS611p.MAKE_CODE_TO
      mPrint_MAKE_NAME = frmEMSS611p.MAKE_NAME
      Unload frmEMSS611p
      Screen.MousePointer = vbHourglass
      If Not PrintReport(errcode) Then GoTo BEFORE_EXIT
      Screen.MousePointer = vbDefault
   Else
      Unload frmEMSS611p
   
   End If
   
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

Private Function PrintReport(errcode As Long) As Boolean
On Error GoTo ErrHandle
Dim ClsReport As Object
Dim pVSP As SVSP
Dim pSuccess As Boolean
   PrintReport = False
   Load frmPreview
   Set ClsReport = New clsRptEMSS611
   Set pVSP = frmPreview.mSVSP
   ClsReport.LET_VSP = pVSP
   ClsReport.MAKE_CODE_FR = mPrint_CODE_Fr
   ClsReport.MAKE_CODE_TO = mPrint_CODE_To
   ClsReport.MAKE_NAME = mPrint_MAKE_NAME
   
   If chkToFile.value Then
      frmPreview.mSVSP.SaveFile = True
      frmPreview.mSVSP.FileName = Trim$(txtToFile.Text)
      Call frmPreview.mSVSP.OpenSaveFile
   Else
      frmPreview.mSVSP.SaveFile = False
   End If
   
   pSuccess = ClsReport.PrintReport
   If pSuccess Then
      Call Openform_Child(frmPreview, frmMain.hwnd, True)
   Else
      If Not frmPreview Is Nothing Then
         Unload frmPreview
      End If
   End If
   PrintReport = True
   
BEFORE_EXIT:
   Set ClsReport = Nothing
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PrintReport")
   Err.Raise gErrhandler.LastErrNo, "PrintReport", gErrhandler.LastErrMsg
End Function

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If Not MySaveClick Then
      mLock.UnlockUI
      If Not txtMakeCode.enabled Then
         txtMakeCode.enabled = True
      End If
'      mLock.UnlockUI
'      txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If iMode <> Add Then
      iMode = Ready
   Else
      Call ClearField
   End If
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function MySaveClick() As Boolean
On Error GoTo ErrHandle
   MySaveClick = False
'   Set m_colClsMakeOld = m_colClsMake
'   Set m_colClsMake = Nothing
'   Set m_colClsMake = New Collection
   If Not ValidateData Then GoTo BEFORE_EXIT
   Select Case iMode
      Case Add
         strMakeCodeOld = ""
         sMakeCodeOld = ""
         If Not AddData Then
            mLock.UnlockUI
            If Not txtMakeCode.enabled Then
               txtMakeCode.enabled = True
            End If
'            txtMakeCode.SetFocus
            Set m_colClsMake = m_colClsMakeOld
            GoTo BEFORE_EXIT
         End If
      Case edit
         If Not EditData Then
            mLock.UnlockUI
            If Not txtMakeCode.enabled Then
               txtMakeCode.enabled = True
            End If
'            txtMakeCode.SetFocus
            Set m_colClsMake = m_colClsMakeOld
            GoTo BEFORE_EXIT
         End If
         iMode = Ready
   End Select
   Set m_colClsMakeOld = m_colClsMake
   MySaveClick = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySaveClick")
   Err.Raise gErrhandler.LastErrNo, "MySaveClick", gErrhandler.LastErrMsg
End Function

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MySeachClick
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

Private Sub MySeachClick()
On Error GoTo ErrHandle
   
   iModeOld = iMode
   
   Screen.MousePointer = vbHourglass
   frmEMSS629.ModeOld = iModeOld
   frmEMSS629.SCREENNO = SCREEN_ID
   frmEMSS629.Show vbModal, Me
   If frmEMSS629.Choose Then
      'getdata[
      Set m_colClsMake = frmEMSS629.ColClsMake
      ']
      Call LoadAll
      iMode = Ready
      sMakeCodeOld = txtMakeCode.Text
      strMakeCodeOld = txtMakeCode.Text
   Else
      iMode = iModeOld
   End If
   mLock.UnlockUI
   If Not txtMakeCode.enabled Then
      txtMakeCode.enabled = True
   End If
   txtMakeCode.SetFocus
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   Call Unload(frmEMSS629)
   Set frmEMSS629 = Nothing
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MySeachClick")
   Err.Raise gErrhandler.LastErrNo, "MySeachClick", gErrhandler.LastErrMsg
End Sub

Private Sub cmdToFile_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SelectFile
   
   DoEvents
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   frmMain.lblScreenName.Caption = FORM_TITLE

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

Private Sub SelectFile()
On Error GoTo ErrHandle
Dim PathName As String

   cmdDialog.FileName = ""
   cmdDialog.DialogTitle = "ระบุชื่อ File"
   cmdDialog.InitDir = gAppPathReport
   cmdDialog.DefaultExt = "txt"
   cmdDialog.Flags = cdlOFNOverwritePrompt
   cmdDialog.Filter = "Text (*.txt)|*.txt"
   cmdDialog.FilterIndex = 1
   cmdDialog.ShowSave
   PathName = cmdDialog.FileName
   
   If PathName = "" Then
      txtToFile.Text = ""
      chkToFile.value = Unchecked
      'cmdToFile.Enabled = False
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

Private Sub cmdView_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call MySeachClick
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdView1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'-------------------------------------------------------------------------------------------------
'                                           Form_Event
'-------------------------------------------------------------------------------------------------
Private Sub Form_Activate()
On Error GoTo ErrHandle
   frmMain.cStatusBar1.FormNo = mSCREEN_NO
   frmMain.lblScreenName.Caption = FORM_TITLE
   
   If on_first_load Then
      mLock.UnlockUI
      txtMakeCode.SetFocus
      on_first_load = False
   End If
   
   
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

   mSCREEN_NO = SCREEN_ID '& "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdPrint.tag = "PRINT"
   cmdSearch.tag = "SEARCH"
   cmdView.tag = "SEARCH"
   
   on_first_load = True

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   Set m_colClsMake = New Collection
   iMode = Initial
   KeyPreview = True
   Call InitForm_Style(Me, , True)
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   mOld_Doc_no = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   Set m_colClsMake = Nothing
   Set m_colClsMakeOld = Nothing
   Set frmEMSS611 = Nothing
   frmMainMenu.Show
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_Change()
On Error GoTo ErrHandle
      
 If iMode <> edit And iMode <> Add Then
   mOld_Doc_no = ""
   If sMakeCodeOld <> "" Then
      If Trim$(sMakeCodeOld) <> Trim$(txtMakeCode.Text) Then
         Call ClearField_ExceptMake
         sMakeCodeOld = ""
      End If
   End If
   If iMode = Ready Then
      iMode = Initial
      Call SetMode(Me, iMode)
      Call SetButton(iMode)
   End If
 End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMakeCode_GotFocus()
On Error GoTo ErrHandle
   If txtMakeCode.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtMakeCode)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'------------------------------------------------------------------------------------------------
'                                           Textbox_Event
'------------------------------------------------------------------------------------------------
Private Sub txtMakeCode_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
Dim obj As control
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii = 13 And iMode <> edit And iMode <> Add Then
      
      If Not CheckKeyPress_Permission(cmdView.tag, KeyAscii) Then
         GoTo BEFORE_EXIT
      End If
   
      If Trim$(txtMakeCode.Text) = "" Then
            iMode = Initial
            Call ClearField
            Call ClearData
            mLock.UnlockUI
            If txtMakeCode.enabled And txtMakeCode.Visible Then
               txtMakeCode.SetFocus
            End If
            GoTo BEFORE_EXIT
      Else
            If Trim$(mOld_Doc_no) <> Trim$(txtMakeCode.Text) Then
                If Not GetData() Then
                   iMode = Initial
                   Call ClearField_ExceptMake
                   Call ClearData
                   mLock.UnlockUI
                   If txtMakeCode.enabled And txtMakeCode.Visible Then
                      txtMakeCode.SetFocus
                   End If
''                   If strMakeCodeOld <> "" Then
''                      txtMakeCode.Text = strMakeCodeOld
''                      If GetData Then
''                         sMakeCodeOld = txtMakeCode.Text
''                         Call LoadAll
''                         iMode = ready
''                      End If
''                   End If
                   mOld_Doc_no = ""
                   strMakeCodeOld = ""
                   GoTo BEFORE_EXIT
                Else
                   sMakeCodeOld = txtMakeCode.Text
                   strMakeCodeOld = txtMakeCode.Text
                   mOld_Doc_no = Trim$(txtMakeCode.Text)
                   Call LoadAll
                   iMode = Ready
                End If
            End If
      End If
'   Else
'      If iMode <> Edit Then
'         If Len(txtMakeCode.Text) = 5 Then
'            sMakeCodeOld = txtMakeCode.Text
'            For Each obj In Me
'            If (TypeOf obj Is SmartTextBox) Then
'               obj.Text = ""
'            End If
'            Next obj
'         End If
'      End If
   End If
   
BEFORE_EXIT:
   Call SetMode(Me, iMode)
   Call SetButton(iMode)
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeCode_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'##################################################################################################
'#####  Process Function  #####  Process Function  #####  Process Function  #####  Process Function
'##################################################################################################
Private Sub ClearData()
On Error GoTo ErrHandle
   Set m_colClsMake = Nothing
   Set m_colClsMakeOld = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearData")
   Err.Raise gErrhandler.LastErrNo, "ClearData", gErrhandler.LastErrMsg
End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control
   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If (TypeOf obj Is ComboBox) Then
         obj.listindex = -1
      End If
   Next obj
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub LoadAll()
On Error GoTo ErrHandle
   If m_colClsMake Is Nothing Then
      GoTo BEFORE_EXIT
   Else
      If Not m_colClsMake.count > 0 Then
         GoTo BEFORE_EXIT
      End If
   End If
   txtMakeCode.Text = m_colClsMake.Item(1).MakeCode
   txtMakeName.Text = m_colClsMake.Item(1).MakeName
   txtRemark.Text = m_colClsMake.Item(1).REMARK

   txtUserCreate.Text = m_colClsMake.Item(1).CrUser
   txtDateCreate.Text = m_colClsMake.Item(1).CrDate
   txtUserModify.Text = m_colClsMake.Item(1).UUser
   txtDateModify.Text = m_colClsMake.Item(1).UDate
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadAll")
   Err.Raise gErrhandler.LastErrNo, "LoadAll", gErrhandler.LastErrMsg
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control
   Select Case p_iActMode
      Case Initial
         'CommandButton
         cmdView.enabled = cBoolTag(cmdView.tag)
         cmdPrint.enabled = cBoolTag(cmdPrint.tag)
         
         cmdPrint.Visible = True
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         txtMakeCode.Locked = False
         
         fraToFile.Visible = True
         
         fraToFile.enabled = True
         chkToFile.enabled = True
         txtToFile.enabled = True
         cmdToFile.enabled = True
      Case Add
         'CommandButton
         cmdView.enabled = False
         cmdPrint.enabled = cBoolTag(cmdPrint.tag)
         
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
         If txtMakeCode.enabled And txtMakeCode.Visible And txtMakeCode.Text = "" Then
            mLock.UnlockUI
            txtMakeCode.SetFocus
         End If
         
         fraToFile.Visible = False
         
         fraToFile.enabled = True
         chkToFile.enabled = True
         txtToFile.enabled = True
         cmdToFile.enabled = True
         
         chkToFile.value = 0
         txtToFile.Text = ""
      Case edit
         'CommandButton
         cmdView.enabled = False
         cmdPrint.enabled = cBoolTag(cmdPrint.tag)
         
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = False
            End If
         Next obj
         If txtMakeCode.enabled And txtMakeCode.Visible Then
            mLock.UnlockUI
            txtMakeCode.SetFocus
         End If
         
         fraToFile.Visible = False
         
         fraToFile.enabled = True
         chkToFile.enabled = True
         txtToFile.enabled = True
         cmdToFile.enabled = True
      Case Ready
         'CommandButton
         cmdAdd.enabled = cBoolTag(cmdAdd.tag)
         cmdEdit.enabled = cBoolTag(cmdEdit.tag)
         cmdDelete.enabled = cBoolTag(cmdDelete.tag)
         cmdPrint.enabled = cBoolTag(cmdPrint.tag)
         cmdSearch.enabled = cBoolTag(cmdSearch.tag)
         cmdView.enabled = cBoolTag(cmdView.tag)
         
         'Textbox
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               obj.Locked = True
            End If
         Next obj
         txtMakeCode.Locked = False
         
         fraToFile.Visible = True
         
         fraToFile.enabled = True
         chkToFile.enabled = True
         txtToFile.enabled = True
         cmdToFile.enabled = True
   End Select
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
Dim o_Make As clsMake
   Set o_Make = New clsMake
   ValidateData = False
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @@@@@  Check Null  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If Trim$(txtMakeCode.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(0).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Len(Trim$(txtMakeCode.Text)) < 4 Then
      MsgBox "ข้อมูลรหัสยี่ห้อพัสดุไม่ถูกต้องโปรดระบุใหม่", vbExclamation, MSG_TITLE_EXCLAMATION
      mLock.UnlockUI
      txtMakeCode.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtMakeName.Text) = "" Then
      Call MsgBox(GetMsg(Missing_Data, lblData(1).Caption), vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      txtMakeName.SetFocus
      GoTo BEFORE_EXIT
   End If
   

'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @@@@@  Store Data  @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
   If iMode = edit Then
      o_Make.MakeID = m_colClsMakeOld.Item(1).MakeID
      o_Make.MakeCode = Trim$(txtMakeCode.Text)
      o_Make.MakeName = Trim$(txtMakeName.Text)
      o_Make.REMARK = Trim$(txtRemark.Text)
      m_colClsMake.Add o_Make
   End If
   
'------------------------------------------------------------------------------------------------
   ValidateData = True
BEFORE_EXIT:
   Set o_Make = Nothing
   Exit Function
ErrHandle:
   Set o_Make = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

'################################################################################################
'#####  Call Service Function  #####  Call Service Function  #####  Call Service Function  ######
'################################################################################################
Private Function AddData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sCode As String, sName As String, sMark As String
Dim sData As String
   AddData = False
 
'   sCode = m_colClsMake.Item(1).MakeCode
'   sName = m_colClsMake.Item(1).MakeName
'   sMark = m_colClsMake.Item(1).Remark
    sCode = Trim$(txtMakeCode.Text)
    sName = Trim$(txtMakeName.Text)
    sMark = Trim$(txtRemark.Text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E6_InsMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Insert(gSaSc, lngOutCode) Then
      If txtMakeCode.enabled Then
         mLock.UnlockUI
         txtMakeCode.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   AddData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "AddData")
   Err.Raise gErrhandler.LastErrNo, "AddData", gErrhandler.LastErrMsg
End Function

Private Function EditData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sCode As String, sName As String, sMark As String
Dim sID As String
Dim sData As String
   EditData = False
   sID = m_colClsMake.Item(1).MakeID
   
'   sCode = m_colClsMake.Item(1).MakeCode
'   sName = m_colClsMake.Item(1).MakeName
'   sMark = m_colClsMake.Item(1).Remark
    sCode = Trim$(txtMakeCode.Text)
    sName = Trim$(txtMakeName.Text)
    sMark = Trim$(txtRemark.Text)
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_ID", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_CODE", sCode) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_NAME", sName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "REMARK", sMark) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "USER_NAME", gUser.UserName) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", gUser.Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_TYPE", gCurrBudgetEquipType) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E6_UpdMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Update(gSaSc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If
   
   txtUserModify.Text = gSaSc.SASDGetValue(lngOutCode, "UPDATE_USER")
   txtDateModify.Text = BCDate(gSaSc.SASDGetValue(lngOutCode, "UPDATE_DATETIME"))
   
   EditData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "EditData")
   Err.Raise gErrhandler.LastErrNo, "EditData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim sID As String
Dim sData As String
'Dim sThaiDetail As String
'Dim mServiceName As String
'Dim sMsg As String
'
'sMsg = "ไม่สามารถลบข้อมูลได้"

   DeleteData = False
   sID = m_colClsMake.Item(1).MakeID
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_ID", sID) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E6_DelMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
   
   If Not SASDShow_Return_Delete(gSaSc, lngOutCode) Then
      GoTo BEFORE_EXIT
   End If

'   mServiceName = "E6_DelMake"
'   lngOutCode = gSASc.CallService(mServiceName, pSASD, CALL_SERVICE_TIMEOUT_TRANSECTION)
'   If lngOutCode <= 0 Then
'      Call GetResMsg(0, sMsg, mServiceName & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      Call EndProgram
'      GoTo BEFORE_EXIT
'   End If
'
'   sData = gSASc.SASDGetValue(lngOutCode, RET_CODE)
'   If val(sData) = RET_INVALID_DATABASE Then
'      sThaiDetail = gSASc.SASDGetValue(lngOutCode, RET_MSG_TH)
'      sData = gSASc.SASDGetValue(lngOutCode, RET_MSG)
'      Call GetResMsg(0, sMsg & vbNewLine & " เนื่องจาก" & sThaiDetail, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   ElseIf val(sData) = RET_DATA_NOT_FOUND Then
'      sThaiDetail = gSASc.SASDGetValue(lngOutCode, RET_MSG_TH)
'      sData = gSASc.SASDGetValue(lngOutCode, RET_MSG)
'      Call GetResMsg(0, sMsg & vbNewLine & " เนื่องจาก" & sThaiDetail, sData, vbExclamation, MSG_TITLE_EXCLAMATION)
'      GoTo BEFORE_EXIT
'   Else
'      sData = gSASc.SASDGetValue(lngOutCode, RET_MSG)
'      gDetail = sData
'      MsgBox GetMsg(Delete_Data_Fail), vbExclamation, MSG_TITLE_EXCLAMATION
'      GoTo BEFORE_EXIT
'   End If

   DeleteData = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function

Private Function GetData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim lngOutCode As Long
Dim rowCount As Long
Dim sData As String
Dim sID As String
Dim o_Make As clsMake

   GetData = False
   
   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   sID = Trim$(txtMakeCode.Text)
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "MAKE_CODE", sID) Then GoTo BEFORE_EXIT
   ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   If Not CallService(gSaSc, "E6_GetMake", pSASD, lngOutCode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, lngOutCode, , , True) Then
      GoTo BEFORE_EXIT
   End If
   'Output Data
   Set o_Make = New clsMake
   Set m_colClsMake = Nothing
   Set m_colClsMake = New Collection
   o_Make.MakeID = gSaSc.SASDGetValue(lngOutCode, "MAKE_ID[0]")
   o_Make.MakeCode = gSaSc.SASDGetValue(lngOutCode, "MAKE_CODE[0]")
   o_Make.MakeName = gSaSc.SASDGetValue(lngOutCode, "MAKE_NAME[0]")
   o_Make.REMARK = gSaSc.SASDGetValue(lngOutCode, "REMARK[0]")
   o_Make.CrUser = gSaSc.SASDGetValue(lngOutCode, "CREATE_USER[0]")
   o_Make.CrDate = BCDate(gSaSc.SASDGetValue(lngOutCode, "CREATE_DATETIME[0]"))
   o_Make.UUser = gSaSc.SASDGetValue(lngOutCode, "UPDATE_USER[0]")
   o_Make.UDate = BCDate(gSaSc.SASDGetValue(lngOutCode, "UPDATE_DATETIME[0]"))
   Call m_colClsMake.Add(o_Make)
   
   GetData = True

   Call gSaSc.SASDFree(pSASD)

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GetData")
   Err.Raise gErrhandler.LastErrNo, "GetData", gErrhandler.LastErrMsg
End Function



Private Sub txtMakeName_GotFocus()
On Error GoTo ErrHandle
   If txtMakeName.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtMakeName)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMakeName_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtRemark_GotFocus()
On Error GoTo ErrHandle
   If txtRemark.Text <> "" Then
      mLock.UnlockUI
      Call SetHighLightTextBox(txtRemark)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRemark_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub ClearField_ExceptMake()
On Error GoTo ErrHandle
Dim obj As Object
          
            For Each obj In Me
               If (TypeOf obj Is SmartTextBox) Then
                  If (obj.Name <> "txtMakeCode") Then
                    obj.Text = ""
                  End If
                End If
            Next obj
            
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_ExceptMake")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

