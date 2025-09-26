VERSION 5.00
Begin VB.Form frmMsgbox 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "XXXXXXXX"
   ClientHeight    =   3405
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5610
   Icon            =   "frmMsgbox.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3405
   ScaleWidth      =   5610
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      Caption         =   "แสดง error ของฐานข้อมูล"
      Height          =   225
      Left            =   1845
      TabIndex        =   4
      Top             =   1335
      Visible         =   0   'False
      Width           =   2070
   End
   Begin VB.TextBox txtDBMsg 
      BackColor       =   &H00FFFFFF&
      Height          =   1215
      Left            =   653
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   2085
      Width           =   4305
   End
   Begin VB.TextBox txtNormMsg 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      Height          =   1215
      Left            =   1335
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   225
      Width           =   3630
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Caption         =   "ตกลง"
      Default         =   -1  'True
      Height          =   360
      Index           =   0
      Left            =   1485
      MaskColor       =   &H80000012&
      TabIndex        =   1
      Top             =   1635
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.CommandButton cmdAct 
      Appearance      =   0  'Flat
      Cancel          =   -1  'True
      Caption         =   "ยกเลิก"
      Height          =   360
      Index           =   1
      Left            =   2835
      MaskColor       =   &H80000012&
      TabIndex        =   0
      Top             =   1635
      WhatsThisHelpID =   2
      Width           =   1170
   End
   Begin VB.Label lblTest 
      AutoSize        =   -1  'True
      Caption         =   "Label1"
      Height          =   195
      Left            =   345
      TabIndex        =   5
      Top             =   1725
      Visible         =   0   'False
      Width           =   465
   End
   Begin VB.Image imgInfomation 
      Height          =   360
      Left            =   150
      Picture         =   "frmMsgbox.frx":000C
      Top             =   225
      Visible         =   0   'False
      Width           =   360
   End
   Begin VB.Image imgQuestion 
      Height          =   480
      Left            =   90
      Picture         =   "frmMsgbox.frx":01D0
      Top             =   225
      Visible         =   0   'False
      Width           =   480
   End
End
Attribute VB_Name = "frmMsgbox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME As String = "frmMsgbox"
Private Const Y_SPACING = 200

Public m_sNMsg As String
Public m_sDBMsg As String
Public m_eStyle As VbMsgBoxStyle
Public m_eRetVal As VbMsgBoxResult
Private m_lW As Long
Private m_lH1 As Long
Private m_lH2 As Long
Private m_lOldMP As Long
Private mLock As clsLockUI



Private Sub Check1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Me.Height = IIf(Check1.Value, m_lH2, m_lH1)
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Check1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAct_Click(Index As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Select Case Index
      Case 0
         m_eRetVal = vbOK
      Case 1
         m_eRetVal = vbCancel
   End Select
   Screen.MousePointer = m_lOldMP
   Me.Hide
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAct_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim Line As Long
   Dim A As Long, B As Long, c As Long
   Dim i As Long, n As Long
   Set mLock = New clsLockUI
   mLock.Init Me
   
   m_lOldMP = Screen.MousePointer
   Me.Caption = MAIN_SCREEN_CAPTION
   SYS_RemoveMenus Me.hwnd, False, False, True, True, True, True, True
   'Show Icon
   If m_eStyle And vbInformation Then
      imgInfomation.Visible = True
   ElseIf m_eStyle And vbQuestion Then
      imgQuestion.Visible = True
   End If
   
   'Show Normal Message
   txtNormMsg.Text = m_sNMsg
   Line = SendMessage(txtNormMsg.hwnd, EM_GETLINECOUNT, 0, 0&)
   Line = IIf(Line = 1, 3, Line + 1)
   'Get Max Line Len
   A = 1
   B = 0
   For i = 1 To Len(m_sNMsg)
      txtNormMsg.SelStart = i
      n = SendMessage(txtNormMsg.hwnd, EM_LINEFROMCHAR, i, 0&) + 1
      If n <> A Then
         lblTest.Caption = Mid$(m_sNMsg, B + 1, i - B + 2)
         If c < lblTest.Width Then
            c = lblTest.Width
         End If
         B = i
         A = n
      End If
   Next i
   lblTest.Caption = Mid$(m_sNMsg, B + 1, i - B + 2)
   If c < lblTest.Width Then
      c = lblTest.Width
   End If
   If Len(m_sDBMsg) > 0 Then
      txtNormMsg.Width = IIf(c > 3500, c, 3500)
   Else
      txtNormMsg.Width = IIf(c > 2000, c, 2000)
   End If
   m_lW = txtNormMsg.Width + (txtNormMsg.Left * 2)
   
   txtDBMsg.Left = Y_SPACING
   txtDBMsg.Width = (m_lW - (Y_SPACING * 2))
   txtNormMsg.Height = Line * txtNormMsg.Font.Size * 25
   
   n = txtNormMsg.Top + txtNormMsg.Height
   
   'Show Checkbox
   If Len(m_sDBMsg) > 0 Then
      Check1.Top = n
      Check1.Left = (m_lW - Check1.Width) \ 2
      Check1.Visible = True
      txtDBMsg.Text = m_sDBMsg
      n = n + Check1.Height + Y_SPACING
   End If
   
   'Show Button
   cmdAct(0).Top = n
   cmdAct(1).Top = n
   If m_eStyle And vbOKCancel Then
      A = (m_lW - ((cmdAct(0).Width * 2) + 180)) \ 2
      cmdAct(0).Left = A
      cmdAct(1).Left = cmdAct(0).Left + cmdAct(0).Width + 180
   Else
      cmdAct(1).Visible = False
      cmdAct(0).Left = (m_lW - cmdAct(0).Width) \ 2
   End If
   n = n + cmdAct(0).Height + Y_SPACING
      
   m_lH1 = n + 400 'Titlebar
   n = n + Y_SPACING
   'Show Db Message
   txtDBMsg.Top = n
   If Len(m_sDBMsg) > 0 Then
      txtDBMsg.Text = m_sDBMsg
      n = n + txtDBMsg.Height + Y_SPACING
   End If
   
   m_lH2 = n + 300
   Screen.MousePointer = vbDefault
   
   Me.Width = m_lW
   Me.Height = m_lH1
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
   Set frmMsgbox = Nothing
   Screen.MousePointer = m_lOldMP
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


