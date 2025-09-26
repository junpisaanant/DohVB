VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS352d 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   3420
   ClientLeft      =   4230
   ClientTop       =   2490
   ClientWidth     =   5430
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3420
   ScaleWidth      =   5430
   Begin VB.CommandButton cmdOK 
      Caption         =   "ตกลง"
      Height          =   330
      Left            =   1620
      TabIndex        =   1
      Top             =   3000
      Width           =   1100
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   330
      Left            =   2790
      TabIndex        =   2
      Top             =   3000
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   2145
      Left            =   60
      TabIndex        =   3
      Top             =   60
      Width           =   5325
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Caption         =   "กรณีมีเอกสาร พ.1-26"
         Height          =   975
         Left            =   990
         TabIndex        =   5
         Top             =   960
         Width           =   3465
         Begin VB.CommandButton cmdDocDate 
            Height          =   300
            Left            =   2760
            Style           =   1  'Graphical
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   585
            Width           =   300
         End
         Begin EMS.SmartTextBox txtP126 
            Height          =   285
            Left            =   1200
            TabIndex        =   8
            Top             =   240
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
            MultiLine       =   -1  'True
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
         Begin MSMask.MaskEdBox mskDocDate 
            Height          =   300
            Left            =   1200
            TabIndex        =   10
            Top             =   585
            Width           =   1515
            _ExtentX        =   2672
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            DragMode        =   1  'Automatic
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   360
            TabIndex        =   7
            Top             =   660
            Width           =   765
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่"
            DragMode        =   1  'Automatic
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   360
            TabIndex        =   9
            Top             =   300
            Width           =   765
         End
      End
      Begin EMS.SmartTextBox txtDesc 
         Height          =   585
         Left            =   1710
         TabIndex        =   0
         Top             =   300
         Width           =   2745
         _ExtentX        =   4842
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   14936298
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   100
         MultiLine       =   -1  'True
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
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         BackStyle       =   0  'Transparent
         Caption         =   "หมายเหตุ"
         DragMode        =   1  'Automatic
         ForeColor       =   &H00FF0000&
         Height          =   315
         Left            =   540
         TabIndex        =   4
         Top             =   300
         Width           =   1125
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00FFFFFF&
      Height          =   645
      Left            =   60
      TabIndex        =   11
      Top             =   2190
      Width           =   5325
      Begin EMS.SmartTextBox txtUpdateDate 
         Height          =   315
         Left            =   3510
         TabIndex        =   14
         Top             =   210
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin EMS.SmartTextBox txtUpdater 
         Height          =   315
         Left            =   990
         TabIndex        =   15
         Top             =   210
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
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
      Begin VB.Label lblUpdateDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่ปรับปรุง"
         Height          =   255
         Left            =   2490
         TabIndex        =   13
         Top             =   210
         Width           =   975
      End
      Begin VB.Label lblUpdater 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "ผู้ปรับปรุง"
         Height          =   255
         Left            =   210
         TabIndex        =   12
         Top             =   210
         Width           =   735
      End
   End
End
Attribute VB_Name = "frmEMSS352d"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mPetrolControlId As String
Private mAdd_P126 As Boolean
Private mMP As String
Private Const TITLE_NAME As String = "ยุบหน่วยบริการ"
Private mLock As clsLockUI
Private Const MODULE_NAME As String = "frmEMSS352d"

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDocDate_Click()
On Error GoTo ErrHandle
   
   Call ClickCalendar(mskDocDate)
   With mskDocDate
      If .Enabled And .Visible Then
         .SetFocus
      End If
   End With
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDocDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdOK_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If mAdd_P126 Then
   
      If Not ValidateData Then
         GoTo BEFORE_EXIT
      End If
   
      If Not ClosePetrol Then
         GoTo BEFORE_EXIT
      End If
   End If
   frmEMSS352.RefreshDrop = True
   If Not mLock Is Nothing Then mLock.UnlockUI
   Unload Me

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

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle

   ValidateData = False

   If Len(Trim$(txtDesc.Text)) = 0 Then
      MsgBox GetMsg(Missing_Data, "หมายเหตุ"), vbExclamation, MSG_TITLE_EXCLAMATION
      Me.Enabled = True
      If txtDesc.Enabled Then
         txtDesc.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
'   If Len(Trim$(txtP126.Text)) = 0 Then
'      MsgBox GetMsg(Missing_Data, "เลขที่"), vbExclamation, MSG_TITLE_EXCLAMATION
'      Me.Enabled = True
'      If txtP126.Enabled Then
'         txtP126.SetFocus
'      End If
'      GoTo BEFORE_EXIT
'   End If
   
   If Not Validate_Date_MaskEd(mskDocDate, "วันที่", False) Then
      Me.Enabled = True
      If mskDocDate.Enabled Then
         mskDocDate.SetFocus
      End If
      GoTo BEFORE_EXIT
   End If
   
   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function

Private Function ClosePetrol() As Boolean
On Error GoTo ErrHandle

   Dim lngSin As Long
   Dim lngSout As Long
   Dim strServiceName As String
   Dim strDate As String

   ClosePetrol = False

   strServiceName = "E3_ClosePetrol"

   lngSin = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, lngSin) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDAddVar(gSaSc, lngSin, "PETROL_CONTROL_ID", mPetrolControlId) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "ORG_ID", gUser.ORG_ID) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "BUDGET_EQUIP_TYPE", gCurrBudgetEquipType) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not SASDAddVar(gSaSc, lngSin, "P126_DOC_NO", Trim$(txtP126.Text)) Then
      GoTo BEFORE_EXIT
   End If
   strDate = mskDocDate.Text
   If strDate = gConstMskDate Then
      strDate = ""
   Else
      strDate = DateDMY2YMD(strDate)
   End If
   If Not SASDAddVar(gSaSc, lngSin, "P126_DOC_DATE", strDate) Then
      GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, lngSin, "P126_REMARK", Trim$(txtDesc.Text)) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not CallService(gSaSc, strServiceName, lngSin, lngSout, CALL_SERVICE_TIMEOUT_TRANSECTION) Then
      GoTo BEFORE_EXIT
   End If

   If Not SASDShow_Return_None(gSaSc, lngSout) Then
      GoTo BEFORE_EXIT
   End If

   ClosePetrol = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, lngSin, lngSout)
   Call gErrhandler.LogError(MODULE_NAME, "ClosePetrol")
   err.Raise gErrhandler.LastErrNo, "ClosePetrol", gErrhandler.LastErrMsg
End Function

Private Sub Form_Load()
On Error GoTo ErrHandle

   Dim strDate As String

   Set mLock = New clsLockUI
   Call mLock.init(Me)
   
   mMP = Screen.MousePointer
   
   Me.Caption = TITLE_NAME & " [" & SCREENNO(MODULE_NAME) & "]"
   Call InitForm_Style(Me)
   Call CenterForm(Me)
   cmdDocDate.Picture = LoadResPicture("CALENDAR", 0)

   
   If mAdd_P126 Then
      txtDesc.Text = ""
      txtP126.Text = ""
      mskDocDate.Text = gConstMskDate
      txtUpdater.Text = ""
      txtUpdateDate.Text = ""
   Else
      txtDesc.Locked = True
      txtP126.Locked = True
      mskDocDate.Enabled = False
      cmdDocDate.Enabled = False
   
      txtDesc.Text = frmEMSS352.P126_Remark
      txtP126.Text = frmEMSS352.P126_DocNo
      strDate = frmEMSS352.P126_DocDate
      If Len(strDate) = 0 Then
         strDate = gConstMskDate
      End If
      mskDocDate.Text = strDate
      txtUpdater.Text = frmEMSS352.P126_UpdateUser
      txtUpdateDate.Text = frmEMSS352.P126_UpdateDate
      cmdCancel.Visible = False
      cmdOK.Left = (Me.ScaleWidth - cmdOK.Width) / 2
   End If
   
   Screen.MousePointer = vbDefault
   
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
   Screen.MousePointer = mMP
   Set frmEMSS352s = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDocDate_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightMaskEdBox(mskDocDate)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDocDate_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDesc_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDesc)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDesc_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtP126_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtP126)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtP126_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Public Property Let Add_P126(pBln As Boolean)
   mAdd_P126 = pBln
End Property

Public Property Let PetrolControlID(pStr As String)
   mPetrolControlId = pStr
End Property
