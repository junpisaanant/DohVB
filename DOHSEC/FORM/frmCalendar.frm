VERSION 5.00
Begin VB.Form frmCalendar 
   BorderStyle     =   0  'None
   Caption         =   "ปฏิทิน"
   ClientHeight    =   3885
   ClientLeft      =   0
   ClientTop       =   -105
   ClientWidth     =   5640
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmCalendar.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3885
   ScaleWidth      =   5640
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin DOHSEC.Calendar Calendar1 
      Height          =   3795
      Left            =   30
      TabIndex        =   0
      Top             =   30
      Width           =   5565
      _ExtentX        =   9816
      _ExtentY        =   6694
      FocusRectColor  =   1796865
      day             =   24
      month           =   2
      Year            =   2011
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

   SYS_RemoveMenus Me.hWnd, False, False, False, False, False, False, True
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



