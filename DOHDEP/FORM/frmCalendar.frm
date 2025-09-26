VERSION 5.00
Begin VB.Form frmCalendar 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ปฏิทิน"
   ClientHeight    =   4110
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5745
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmCalendar.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4110
   ScaleWidth      =   5745
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin DOHDEP.Calendar Calendar1 
      Height          =   4095
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5775
      _ExtentX        =   10186
      _ExtentY        =   7223
      FocusRectColor  =   13144064
      day             =   7
      month           =   10
      Year            =   2010
   End
End
Attribute VB_Name = "frmCalendar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private m_OldMP As Integer
Private Const MODULE_NAME As String = "frmCalendar"
Private m_lCurDate As String

Public Property Let OldDate(ByVal v As String)
   m_lCurDate = v
End Property

Private Sub Calendar1_daySelected()
   Me.Hide
End Sub


Private Sub Form_Load()
Dim d1 As Date

   SYS_RemoveMenus Me.hwnd, False, False, False, False, False, False, True
   m_OldMP = Screen.MousePointer
   Screen.MousePointer = vbDefault
   If Len(m_lCurDate) > 0 Then
      d1 = DateFormat(m_lCurDate, dfVarStrYYYYMMDD_ENG, dfVarDate)
   Else
      d1 = Now
   End If
   Calendar1.day = day(d1)
   Calendar1.month = month(d1)
   Calendar1.year = year(d1)
End Sub


Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Screen.MousePointer = m_OldMP
   Set frmCalendar = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



