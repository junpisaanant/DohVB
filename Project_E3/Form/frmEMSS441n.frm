VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS441n 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "จัดทำรายงานความก้าวหน้าของการซ่อมฯ"
   ClientHeight    =   1725
   ClientLeft      =   3990
   ClientTop       =   4365
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1725
   ScaleWidth      =   5775
   Begin VB.Frame fra1 
      BackColor       =   &H00FFFFFF&
      Height          =   1095
      Left            =   60
      TabIndex        =   4
      Top             =   180
      Width           =   5655
      Begin VB.CommandButton cmdDate 
         Height          =   300
         Left            =   3030
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   390
         Width           =   300
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ยกเลิก"
         Height          =   300
         Left            =   4320
         TabIndex        =   3
         Top             =   600
         Width           =   1100
      End
      Begin VB.CommandButton cmdOK 
         Caption         =   "ตกลง"
         Height          =   300
         Left            =   4320
         TabIndex        =   2
         Top             =   240
         Width           =   1100
      End
      Begin MSMask.MaskEdBox mskDate 
         Height          =   300
         Left            =   1710
         TabIndex        =   0
         Top             =   390
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         MaxLength       =   10
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblDate 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "วันที่"
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   990
         TabIndex        =   5
         Top             =   390
         Width           =   615
      End
   End
End
Attribute VB_Name = "frmEMSS441n"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Const MODULE_NAME As String = "frmEMSS441n"
Private mLock As clsLockUI
Private Const TITLE_NAME = "จัดทำรายงานความก้าวหน้าของการซ่อมฯ"
Private Const SCREEN_ID = "EMSS441n"

Private mSelect As Boolean
Private mDate As String

Public Property Get Event_Select() As Boolean
On Error GoTo ErrHandle

   Event_Select = mSelect

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_Event_Select")
   err.Raise gErrhandler.LastErrNo, "PropGet_Event_Select", gErrhandler.LastErrMsg
End Property

Public Property Get SelDate() As String
On Error GoTo ErrHandle

   SelDate = mDate

BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_SelDate")
   err.Raise gErrhandler.LastErrNo, "PropGet_SelDate", gErrhandler.LastErrMsg
End Property

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle

   mSelect = False
   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdClose_Click")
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
   
   If Trim$(mskDate.Text) <> gConstMskDate Then
      If Not Validate_Date(mskDate.Text, True, , "วันที่") Then
         ValidateData = False
         Me.enabled = True
         If mskDate.enabled And mskDate.Visible Then
            mskDate.SetFocus
         End If
         GoTo BEFORE_EXIT
      Else
         mDate = mskDate.Text
         mSelect = True
         Me.Hide
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSelect_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call CenterForm(Me)
   Me.Caption = TITLE_NAME & space(1) & "[" & SCREEN_ID & "]"
   mSelect = False
   cmdDate.Picture = LoadResPicture("CALENDAR", 0)
'   mskDate.Text = UserDate(Date2Str(Now, C_IS_THAI_DATE, "-"))
    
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

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = MODULE_NAME
   frmMain.lblScreenName.Caption = TITLE_NAME
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   err.Raise gErrhandler.LastErrNo, "Form_Activate", gErrhandler.LastErrMsg
End Sub

Private Function Date2Str(ByVal pDate As Date, Optional ByVal isThai As Boolean = False _
                                       , Optional ByVal DayDelimeter1 As String = "/" _
                                       , Optional ByVal TimeDelimeter1 As String = ":") As String
On Error GoTo ErrHandle
Dim iyear As Integer
Dim s As String
Dim DayDelimeter2 As String

   DayDelimeter2 = "-"
   iyear = IIf(isThai, 543, 0)
      s = Format(VBA.year(pDate), "0000") & DayDelimeter1 & Format(VBA.month(pDate), "00") & DayDelimeter1 & Format(VBA.day(pDate), "00")
      s = s & " " & Format(Hour(pDate), "00") & TimeDelimeter1 & Format(Minute(pDate), "00") & TimeDelimeter1 & Format(Second(pDate), "00")
   Date2Str = s
   
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Date2Str")
   err.Raise gErrhandler.LastErrNo, "Date2Str", gErrhandler.LastErrMsg
End Function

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
