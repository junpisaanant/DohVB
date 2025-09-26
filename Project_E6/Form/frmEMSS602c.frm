VERSION 5.00
Begin VB.Form frmEMSS602c 
   BackColor       =   &H00E8EFE0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "คณะกรรมการกำหนดขอบเขตงาน"
   ClientHeight    =   2460
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   10260
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2460
   ScaleWidth      =   10260
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   8925
      TabIndex        =   1
      Top             =   2040
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   2040
      Width           =   1215
   End
   Begin EMS.SmartTextBox txtDomainName3 
      Height          =   315
      Left            =   4620
      TabIndex        =   2
      Top             =   840
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   100
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   -1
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
   Begin EMS.SmartTextBox txtDomainName2 
      Height          =   315
      Left            =   4620
      TabIndex        =   3
      Top             =   480
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   100
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   -1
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
   Begin EMS.SmartTextBox txtDomainName1 
      Height          =   315
      Left            =   4620
      TabIndex        =   4
      Top             =   120
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   100
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   -1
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
   Begin EMS.ComboSelect cboDomainName2 
      Height          =   315
      Left            =   360
      TabIndex        =   5
      Top             =   480
      Width           =   3285
      _ExtentX        =   5794
      _ExtentY        =   556
      LockLevel       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoleName        =   "คณะกรรมการเปิดซองราคา คนที่ 2"
   End
   Begin EMS.ComboSelect cboDomainName1 
      Height          =   315
      Left            =   360
      TabIndex        =   6
      Top             =   120
      Width           =   3285
      _ExtentX        =   5794
      _ExtentY        =   556
      LockLevel       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoleName        =   "คณะกรรมการเปิดซองราคา คนที่ 1"
   End
   Begin EMS.ComboSelect cboDomainName3 
      Height          =   315
      Left            =   360
      TabIndex        =   7
      Top             =   840
      Width           =   3285
      _ExtentX        =   5794
      _ExtentY        =   556
      LockLevel       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoleName        =   "คณะกรรมการเปิดซองราคา คนที่ 3"
   End
   Begin EMS.SmartTextBox txtDomainName5 
      Height          =   315
      Left            =   4620
      TabIndex        =   17
      Top             =   1560
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   100
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   -1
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
   Begin EMS.SmartTextBox txtDomainName4 
      Height          =   315
      Left            =   4620
      TabIndex        =   18
      Top             =   1200
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   100
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
      Id              =   ""
      FixLength       =   -1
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
   Begin EMS.ComboSelect cboDomainName4 
      Height          =   315
      Left            =   360
      TabIndex        =   19
      Top             =   1200
      Width           =   3285
      _ExtentX        =   5794
      _ExtentY        =   556
      LockLevel       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoleName        =   "คณะกรรมการเปิดซองราคา คนที่ 2"
   End
   Begin EMS.ComboSelect cboDomainName5 
      Height          =   315
      Left            =   360
      TabIndex        =   20
      Top             =   1560
      Width           =   3285
      _ExtentX        =   5794
      _ExtentY        =   556
      LockLevel       =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      RoleName        =   "คณะกรรมการเปิดซองราคา คนที่ 3"
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "4"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   26
      Top             =   1260
      Width           =   90
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "5"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   25
      Top             =   1620
      Width           =   90
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ตำแหน่ง"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3960
      TabIndex        =   24
      Top             =   1260
      Width           =   600
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ตำแหน่ง"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3960
      TabIndex        =   23
      Top             =   1620
      Width           =   600
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ความรับผิดชอบ กรรมการ"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   7800
      TabIndex        =   22
      Top             =   1260
      Width           =   1785
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ความรับผิดชอบ กรรมการ"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   7800
      TabIndex        =   21
      Top             =   1620
      Width           =   1785
   End
   Begin VB.Label Label53 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   16
      Top             =   180
      Width           =   75
   End
   Begin VB.Label Label52 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "2"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   15
      Top             =   540
      Width           =   90
   End
   Begin VB.Label Label51 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "3"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   14
      Top             =   900
      Width           =   90
   End
   Begin VB.Label Label50 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ตำแหน่ง"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3960
      TabIndex        =   13
      Top             =   180
      Width           =   600
   End
   Begin VB.Label Label49 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ตำแหน่ง"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3960
      TabIndex        =   12
      Top             =   540
      Width           =   600
   End
   Begin VB.Label Label48 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ตำแหน่ง"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   3960
      TabIndex        =   11
      Top             =   900
      Width           =   600
   End
   Begin VB.Label Label47 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ความรับผิดชอบ ประธานกรรมการ"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   7800
      TabIndex        =   10
      Top             =   180
      Width           =   2340
   End
   Begin VB.Label Label46 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ความรับผิดชอบ กรรมการ"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   7800
      TabIndex        =   9
      Top             =   540
      Width           =   1785
   End
   Begin VB.Label Label45 
      AutoSize        =   -1  'True
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "ความรับผิดชอบ กรรมการ"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   7800
      TabIndex        =   8
      Top             =   900
      Width           =   1785
   End
End
Attribute VB_Name = "frmEMSS602c"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS602c"
Private Const SCREEN_ID = "EMSS602c"
Private Const TITLE_NAME = "คณะกรรมการกำหนดขอบเขตงาน"

Private mClsReport As ClsReport

Private mSave As Boolean
Private sScreenMode As Boolean

'###############################################
'##                                              Property                                                    ##
'###############################################

Public Property Get P_SAVE() As Boolean
   P_SAVE = mSave
End Property

Public Property Let ScreenMode(ByVal pData As Boolean)
   sScreenMode = pData
End Property

'###############################################
'##                                         Combo Event                                              ##
'###############################################
Private Sub cboDomainName1_Click()
On Error GoTo ErrHandle
   txtDomainName1.Text = cboDomainName1.Text2
     
   If Not sScreenMode Then GoTo BEFORE_EXIT

   If cboDomainName1.Text = "" Then GoTo BEFORE_EXIT

   If cboDomainName1.Text = cboDomainName2.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName1.Enabled Then cboDomainName1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName1.Text = cboDomainName3.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName1.Enabled Then cboDomainName1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboDomainName1.Text = cboDomainName4.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName1.Enabled Then cboDomainName1.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName1.Text = cboDomainName5.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName1.Enabled Then cboDomainName1.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDomainName1_Click")
   Err.Raise gErrhandler.LastErrNo, "cboDomainName1_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboDomainName2_Click()
On Error GoTo ErrHandle
   txtDomainName2.Text = cboDomainName2.Text2
     
   If Not sScreenMode Then GoTo BEFORE_EXIT

   If cboDomainName2.Text = "" Then GoTo BEFORE_EXIT

   If cboDomainName2.Text = cboDomainName1.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName2.Enabled Then cboDomainName2.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName2.Text = cboDomainName3.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName2.Enabled Then cboDomainName2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboDomainName2.Text = cboDomainName4.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName2.Enabled Then cboDomainName2.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName2.Text = cboDomainName5.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName2.Enabled Then cboDomainName2.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDomainName2_Click")
   Err.Raise gErrhandler.LastErrNo, "cboDomainName2_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboDomainName3_Click()
On Error GoTo ErrHandle
   txtDomainName3.Text = cboDomainName3.Text2
     
   If Not sScreenMode Then GoTo BEFORE_EXIT

   If cboDomainName3.Text = "" Then GoTo BEFORE_EXIT

   If cboDomainName3.Text = cboDomainName1.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName3.Enabled Then cboDomainName3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName3.Text = cboDomainName2.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName3.Enabled Then cboDomainName3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboDomainName3.Text = cboDomainName4.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName3.Enabled Then cboDomainName3.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName3.Text = cboDomainName5.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName3.Enabled Then cboDomainName3.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDomainName3_Click")
   Err.Raise gErrhandler.LastErrNo, "cboDomainName3_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboDomainName4_Click()
On Error GoTo ErrHandle
   txtDomainName4.Text = cboDomainName4.Text2
     
   If Not sScreenMode Then GoTo BEFORE_EXIT

   If cboDomainName4.Text = "" Then GoTo BEFORE_EXIT

   If cboDomainName4.Text = cboDomainName1.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName4.Enabled Then cboDomainName4.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName4.Text = cboDomainName2.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName4.Enabled Then cboDomainName4.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboDomainName4.Text = cboDomainName3.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName4.Enabled Then cboDomainName4.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName4.Text = cboDomainName5.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName4.Enabled Then cboDomainName4.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDomainName4_Click")
   Err.Raise gErrhandler.LastErrNo, "cboDomainName4_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cboDomainName5_Click()
On Error GoTo ErrHandle
   txtDomainName5.Text = cboDomainName5.Text2
     
   If Not sScreenMode Then GoTo BEFORE_EXIT

   If cboDomainName5.Text = "" Then GoTo BEFORE_EXIT

   If cboDomainName5.Text = cboDomainName1.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName5.Enabled Then cboDomainName5.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName5.Text = cboDomainName2.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName5.Enabled Then cboDomainName5.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboDomainName5.Text = cboDomainName3.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName5.Enabled Then cboDomainName5.SetFocus
      GoTo BEFORE_EXIT
   End If

   If cboDomainName5.Text = cboDomainName4.Text Then
      Call GetResMsg(0, GetMsg(Duplicate_Data, "รายชื่อคณะกรรมการกำหนดขอบเขตงาน"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboDomainName5.Enabled Then cboDomainName5.SetFocus
      GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboDomainName5_Click")
   Err.Raise gErrhandler.LastErrNo, "cboDomainName5_Click", gErrhandler.LastErrMsg
End Sub

'###############################################
'##                                          Form Event                                                  ##
'###############################################

Private Sub Form_Load()
On Error GoTo ErrHandle
   
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Call SetControlProperty
   Call SetTabIndex
   Call InitialData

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

Private Sub Form_Unload(CANCEL As Integer)
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If

   Set mLock = Nothing
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                Command Button Event                                    ##
'###############################################
Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
     
   mSave = False

   Me.Hide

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

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.lockUI Then
      Exit Sub
   End If
     
   mSave = True

   Me.Hide

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdOK_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

'###############################################
'##                                         Sub & Function                                            ##
'###############################################

Private Sub SetControlProperty()
On Error GoTo ErrHandle

   'Call ResetControlProperty(Me)

   Me.Top = (Screen.Height - Me.Height) / 2
   Me.Left = (Screen.Width - Me.Width) / 2
   Screen.MousePointer = vbDefault
   
   cboDomainName1.Clone = gCboOfficer
   cboDomainName1.LockLevel = cbsOffice
   cboDomainName2.Clone = gCboOfficer
   cboDomainName2.LockLevel = cbsOffice
   cboDomainName3.Clone = gCboOfficer
   cboDomainName3.LockLevel = cbsOffice
   cboDomainName4.Clone = gCboOfficer
   cboDomainName4.LockLevel = cbsOffice
   cboDomainName5.Clone = gCboOfficer
   cboDomainName5.LockLevel = cbsOffice
   
   If sScreenMode Then
        cboDomainName1.Enabled = True
        txtDomainName1.Locked = False
        cboDomainName2.Enabled = True
        txtDomainName2.Locked = False
        cboDomainName3.Enabled = True
        txtDomainName3.Locked = False
        cboDomainName4.Enabled = True
        txtDomainName4.Locked = False
        cboDomainName5.Enabled = True
        txtDomainName5.Locked = False
        cmdOK.Visible = True
   Else
        cboDomainName1.Enabled = False
        txtDomainName1.Locked = True
        cboDomainName2.Enabled = False
        txtDomainName2.Locked = True
        cboDomainName3.Enabled = False
        txtDomainName3.Locked = True
        cboDomainName4.Enabled = False
        txtDomainName4.Locked = True
        cboDomainName5.Enabled = False
        txtDomainName5.Locked = True
        cmdOK.Visible = False
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetControlProperty")
   Err.Raise gErrhandler.LastErrNo, "SetControlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer

   Index = 0
   cboDomainName1.tabIndex = Index
   Index = Index + 1
   txtDomainName1.tabIndex = Index
   Index = Index + 1
   cboDomainName2.tabIndex = Index
   Index = Index + 1
   txtDomainName2.tabIndex = Index
   Index = Index + 1
   cboDomainName3.tabIndex = Index
   Index = Index + 1
   txtDomainName3.tabIndex = Index
   Index = Index + 1
   cboDomainName4.tabIndex = Index
   Index = Index + 1
   txtDomainName4.tabIndex = Index
   Index = Index + 1
   cboDomainName5.tabIndex = Index
   Index = Index + 1
   txtDomainName5.tabIndex = Index
   Index = Index + 1
   cmdOK.tabIndex = Index
   Index = Index + 1
   cmdCancel.tabIndex = Index
 
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub InitialData()
On Error GoTo ErrHandle

   mSave = False

   Me.Caption = TITLE_NAME


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitialData")
   Err.Raise gErrhandler.LastErrNo, "InitialData", gErrhandler.LastErrMsg
End Sub

