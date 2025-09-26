VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Begin VB.Form frmInputBps 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "กำหนดค่า BPS"
   ClientHeight    =   2100
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   5055
   Icon            =   "frmInputBps.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2100
   ScaleWidth      =   5055
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin SmartUI.SUITextCtrl txtBps 
      Height          =   345
      Left            =   450
      TabIndex        =   0
      Top             =   720
      Width           =   4050
      _ExtentX        =   7144
      _ExtentY        =   609
      enabled         =   "True"
      maxlength       =   "7"
      inputstyle      =   "2"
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
      captionwidth    =   "2300"
      caption         =   "Byte Per Second (Bps)"
      captioncolor    =   -2147483640
      backcolor       =   16777215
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
      textalignment   =   1
      bordercolor     =   -2147483642
      hinttext        =   ""
      tabonenter      =   -1  'True
      locked          =   0   'False
      appearance      =   0
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ตกลง"
      Height          =   360
      Index           =   0
      Left            =   1305
      MaskColor       =   &H80000012&
      TabIndex        =   1
      Top             =   1620
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   2580
      MaskColor       =   &H80000012&
      TabIndex        =   2
      Top             =   1620
      WhatsThisHelpID =   2
      Width           =   1170
   End
End
Attribute VB_Name = "frmInputBps"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const MODULE_NAME = "frmInputBps"

Public RetVal As eRetValue
Public RetBps As String

Private Sub Form_Load()
On Error GoTo ErrHandle
   Call Theme_SetForm(Me)
   SYS_RemoveMenus Me.hWnd, False, False, True, True, True, True, True
   
   txtBps.Text = DTMA_DEF_CPS
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
Static bInitialized As Boolean
   If Not bInitialized Then
      bInitialized = True
      Screen.MousePointer = vbDefault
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

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
   If UnloadMode = vbFormControlMenu Then
      RetVal = ev_RET_CANCEL
      Cancel = True
      Me.Hide
   End If
End Sub

Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
Dim sErrMsg As String
Dim sBps As String
Dim k As Long

   Select Case Index
   Case 0
      sBps = Trim$(txtBps.Text)
      If Len(sBps) = 0 Then
         sErrMsg = Format_MSG(MSG_SEC_ERR_0031, "BPS")
         Call ShowMsg(sErrMsg, vbInformation)
         txtBps.SetFocus
         GoTo BEFORE_EXIT
      End If
      
      RetVal = ev_RET_OK
      RetBps = sBps
      Me.Hide

   Case 1
      RetVal = ev_RET_CANCEL
      Me.Hide
   End Select

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


