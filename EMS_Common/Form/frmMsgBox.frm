VERSION 5.00
Begin VB.Form frmMsgBox 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   4770
   ClientLeft      =   4590
   ClientTop       =   2940
   ClientWidth     =   4380
   Icon            =   "frmMsgBox.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4770
   ScaleWidth      =   4380
   StartUpPosition =   1  'CenterOwner
   Visible         =   0   'False
   Begin VB.TextBox tmpCtrl 
      Height          =   285
      Index           =   0
      Left            =   840
      MultiLine       =   -1  'True
      TabIndex        =   6
      Text            =   "frmMsgBox.frx":000C
      Top             =   1110
      Width           =   255
   End
   Begin VB.CommandButton cmdDetail 
      Caption         =   "รายละเอียด"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   2730
      MaskColor       =   &H00000000&
      TabIndex        =   3
      Top             =   1440
      WhatsThisHelpID =   2
      Width           =   1065
   End
   Begin VB.CommandButton cmd2 
      Caption         =   "ยกเลิก"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   1650
      MaskColor       =   &H00000000&
      TabIndex        =   1
      Top             =   1440
      WhatsThisHelpID =   2
      Width           =   1065
   End
   Begin VB.CommandButton cmd1 
      Caption         =   "ตกลง"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   570
      MaskColor       =   &H00000000&
      TabIndex        =   0
      Top             =   1440
      WhatsThisHelpID =   2
      Width           =   1065
   End
   Begin VB.TextBox txtDetail 
      Appearance      =   0  'Flat
      Height          =   1155
      Left            =   30
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Text            =   "frmMsgBox.frx":0012
      Top             =   1890
      Width           =   4305
   End
   Begin EMS.SmartTextBox txtPrompt 
      Height          =   855
      Left            =   840
      TabIndex        =   5
      Top             =   210
      Width           =   3435
      _ExtentX        =   6059
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   0
      LockedBorderColor=   16777215
      DisableForeColor=   0
      MaxValue        =   0
      MaxLength       =   0
      MultiLine       =   -1  'True
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   $"frmMsgBox.frx":001B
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
   Begin VB.Label lblAutoSize 
      Caption         =   "Auto Size"
      Height          =   195
      Left            =   90
      TabIndex        =   4
      Top             =   990
      Width           =   675
   End
   Begin VB.Image ImgPicStyle 
      Appearance      =   0  'Flat
      Height          =   585
      Left            =   90
      Top             =   150
      Width           =   585
   End
End
Attribute VB_Name = "frmMsgBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Private Const WINDOW_BORDER = 360
Private mWINDOW_BORDER As Long

Private Const MAX_STRLEN = 50 'Max str len is allowed (if there no space)
Private Const MAX_LABEL_WIDTH = 4800
Private Const MAX_LABEL_HEIGHT = 6000
Private Const FROM_WIDTH1 = 3000
Private Const FROM_WIDTH2 = 3600
Private Const FROM_WIDTH3 = 4200
Private Const GAP_BETWEEN_CMD_TOP_AND_BRODER_BOTTOM = 400
Private Const EM_GETLINECOUNT = &HBA
'================================================

'--- For normal window --------------------------
Private Const X_GAP = 30
Private Const Y_GAP = 150
Private Const TOP_GAP = 200
Private Const BOTTOM_GAP = 40
Private Const X_BORDER = 40

'================================================

'For MySkin window ------------------------------
'Private Const X_GAP = 30
'Private Const Y_GAP = 200
'Private Const TOP_GAP = 650
'Private Const BOTTOM_GAP = 100
'Private Const X_BORDER = 200

'================================================
Private mPrompt As String
Private mTitle As String
Private mStyle As VbMsgBoxStyle
Private mResult As VbMsgBoxResult

Private mButton As Long
Private mPicStyle As Long
Private mSetFocus As Long

Private mMousePointer As Long
Private mblnConfirm As Boolean
Private mNotWordWrap As Boolean


Private Sub cmd1_Click()
   Select Case mButton
      Case vbOKOnly
         mResult = vbOK
      Case vbYesNo
         mResult = vbYes
      Case vbOKCancel
         mResult = vbOK
      Case vbAbortRetryIgnore, vbYesNoCancel, vbRetryCancel '---Not use
         mResult = vbOK
   End Select
   modMsgbox.LetResult = mResult
   mblnConfirm = True
   Unload Me
End Sub

Private Sub cmd2_Click()
   Select Case mButton
      Case vbOKOnly
      
      Case vbYesNo
           mResult = vbNo
      Case vbOKCancel
           mResult = vbCancel
      Case vbAbortRetryIgnore, vbYesNoCancel, vbRetryCancel '---Not use
      
   End Select
   modMsgbox.LetResult = mResult
   Unload Me
End Sub

Private Sub cmdDetail_Click()
'================================================

'--- For normal window --------------------------
   If txtDetail.Visible Then
      txtDetail.Visible = False
      Me.Height = Me.Height - txtDetail.Height - BOTTOM_GAP
   Else
      txtDetail.Visible = True
      Me.Height = Me.Height + txtDetail.Height + BOTTOM_GAP
   End If
'================================================

'--- For normal window --------------------------
'   If cmdDetail.Caption = "<<" Then
'      cmdDetail.Caption = ">>"
'      txtDetail.Visible = False
'      Me.Height = Me.Height - txtDetail.Height - BOTTOM_GAP
'   ElseIf cmdDetail.Caption = ">>" Then
'      cmdDetail.Caption = "<<"
'      txtDetail.Visible = True
'      Me.Height = Me.Height + txtDetail.Height + BOTTOM_GAP
'   End If

'================================================
End Sub

Private Sub SplitMsgBoxStyle()
   Dim i As Long
   Dim r As Long
   Dim b As Boolean
   
   mSetFocus = 0
   mPicStyle = 0
   mButton = 0
   
   If mStyle > 768 + 64 + 5 Then
      mStyle = 0
   End If
   b = False
   i = 0
   Do While Not b
      i = i + 1
      r = mStyle \ (i * 256)
      If r = 0 Then
         If i > 1 Then
            mStyle = mStyle Mod ((i - 1) * 256)
            mSetFocus = ((i - 1) * 256)
         End If
         b = True
      End If
   Loop
   b = False
   i = 0
   Do While Not b
      i = i + 1
      r = mStyle \ (i * 16)
      If r = 0 Then
         If i > 1 Then
            mStyle = mStyle Mod ((i - 1) * 16)
            mPicStyle = ((i - 1) * 16)
         End If
         b = True
      End If
   Loop
   mButton = mStyle Mod 16
   
End Sub

Private Sub Form_Load()

   Dim lngX_Shift As Long
   Dim lngY_Shift As Long
   Dim i As Long
   Dim lngMousePointer As Long
   
   mWINDOW_BORDER = Me.Height - Me.ScaleHeight
   mblnConfirm = False
  ' Me.StartUpPosition = 1 ' CenterOwner
   Me.ScaleWidth = Me.Width
   Me.BackColor = &HFFFFFF
   
   If Len(mTitle) = 0 Then
'      mTitle = APP_NAME
   End If
   
   lblAutoSize.AutoSize = True
   
   lblAutoSize.Caption = Replace(mPrompt, vbNewLine, " ")    ' ข้อความที่จะแสดง
   lblAutoSize.Visible = False
   
'   If mNotWordWrap Then
'      txtPrompt.AutoSize = True
'   Else
   If lblAutoSize.Width > MAX_LABEL_WIDTH Then
      If Len(mPrompt) > MAX_STRLEN Then
         If InStr(mPrompt, " ") + InStr(mPrompt, vbCrLf) = 0 Then
         '   For i = MAX_STRLEN To Len(mPrompt) Step MAX_STRLEN
         '      mPrompt = Left(mPrompt, i) & vbCrLf & mID(mPrompt, i + 1)
         '   Next i
         '   txtPrompt.AutoSize = True
            
         Else
           ' txtPrompt.AutoSize = False
           ' txtPrompt.WordWrap = True
         End If
      Else
         'txtPrompt.Height = lblAutoSize.Height
         'txtPrompt.AutoSize = False
      End If
   Else
      'txtPrompt.AutoSize = True
   End If
 '  End If
   
   'txtPrompt.BackColor = vbTransparent
  ' txtPrompt.Caption = mPrompt
   txtPrompt.Text = mPrompt
   txtPrompt.BackColor = vbWhite
   txtPrompt.ForeColor = vbBlack
   txtPrompt.BorderColor = vbWhite
   txtPrompt.Top = TOP_GAP
   txtPrompt.Locked = True
   
   Me.Caption = mTitle
   
   Call SplitMsgBoxStyle
   
   ImgPicStyle.Stretch = True
   Select Case mPicStyle
      Case 0
         ImgPicStyle.Visible = False
         lngX_Shift = 0
         lngY_Shift = 0
      Case vbCritical
         ImgPicStyle.Picture = LoadResPicture("MBERROR", 0)
         lngX_Shift = ImgPicStyle.Width
         lngY_Shift = ImgPicStyle.Height
      Case vbQuestion
         ImgPicStyle.Picture = LoadResPicture("MBQUESTION", 0)
         lngX_Shift = ImgPicStyle.Width
         lngY_Shift = ImgPicStyle.Height
       
      Case vbExclamation
         ImgPicStyle.Picture = LoadResPicture("MBWARNING", 0)
         lngX_Shift = ImgPicStyle.Width
         lngY_Shift = ImgPicStyle.Height
      Case vbInformation
         ImgPicStyle.Picture = LoadResPicture("MBINFORMATION", 0)
         lngX_Shift = ImgPicStyle.Width
         lngY_Shift = ImgPicStyle.Height
   End Select
   
   ImgPicStyle.Top = TOP_GAP - 100 '100 is space of picture
   
   If txtPrompt.Height >= lngY_Shift Then
      cmd1.Top = txtPrompt.Height + Y_GAP + TOP_GAP
   Else
      cmd1.Top = lngY_Shift + Y_GAP + TOP_GAP
      'txtPrompt.Top = (lngY_Shift / 4) + Y_GAP 'set Y center
   End If
      
   
'   If txtPrompt.Width < lblAutoSize.Width Then
'      txtPrompt.Height = txtPrompt.Height + (lblAutoSize.Width / txtPrompt.Width) * 40
'
'      If txtPrompt.Height > MAX_LABEL_HEIGHT Then txtPrompt.Height = MAX_LABEL_HEIGHT
'      cmd1.Top = txtPrompt.Height + GAP_BETWEEN_CMD_TOP_AND_BRODER_BOTTOM
'   End If
'
   tmpCtrl(0).Visible = False
   Load tmpCtrl(1)
   tmpCtrl(1).Width = txtPrompt.Width
   tmpCtrl(1).Height = txtPrompt.Height
   tmpCtrl(1).Text = txtPrompt.Text
   Dim n As Long
   n = SendMessage(tmpCtrl(1).hwnd, EM_GETLINECOUNT, 0, ByVal 0&)
   
   If n > 4 Then
    txtPrompt.ScrollBars = vbVertical
   End If
   
   Me.Width = txtPrompt.Width + lngX_Shift + (2 * X_BORDER) + (2 * X_GAP)
   
   Select Case mButton
      Case vbOKOnly
         cmd2.Visible = False
         If Len(gDetail) > 0 Then
            If Me.Width < FROM_WIDTH2 Then
               Me.Width = FROM_WIDTH2
            End If
            cmd1.Left = (Me.ScaleWidth - (2 * cmd1.Width) - X_GAP) / 2
            cmdDetail.Visible = True
            cmdDetail.Left = cmd1.Left + cmd1.Width + X_GAP
         Else
            If Me.Width < FROM_WIDTH1 Then
               Me.Width = FROM_WIDTH1
            End If
            cmd1.Left = (Me.ScaleWidth - cmd1.Width) / 2
            cmdDetail.Visible = False
         End If
      Case vbYesNo, vbOKCancel
         If Len(gDetail) > 0 Then
            If Me.Width < FROM_WIDTH3 Then
               Me.Width = FROM_WIDTH3
            End If
            cmd1.Left = (Me.ScaleWidth - (3 * cmd1.Width) - (2 * X_GAP)) / 2
            cmd2.Left = cmd1.Left + cmd1.Width + X_GAP
            cmdDetail.Visible = True
            cmdDetail.Left = cmd2.Left + cmd2.Width + X_GAP
         Else
            If Me.Width < FROM_WIDTH2 Then
               Me.Width = FROM_WIDTH2
            End If
            cmd1.Left = (Me.ScaleWidth - (2 * cmd1.Width) - X_GAP) / 2
            cmd2.Left = cmd1.Left + cmd1.Width + X_GAP
            cmdDetail.Visible = False
            
         End If
         cmd2.Top = cmd1.Top
         If mButton = vbYesNo Then mResult = vbNo Else mResult = vbCancel
         
      Case vbAbortRetryIgnore, vbYesNoCancel, vbRetryCancel '---Not use
         If Len(gDetail) > 0 Then
            If Me.Width < FROM_WIDTH3 Then
               Me.Width = FROM_WIDTH3
            End If
            cmd1.Left = (Me.ScaleWidth - (3 * cmd1.Width) - (2 * X_GAP)) / 2
            cmd2.Left = cmd1.Left + cmd1.Width + (X_GAP)
            cmdDetail.Visible = True
            cmdDetail.Left = cmd2.Left + cmd2.Width + X_GAP
         Else
            If Me.Width < FROM_WIDTH2 Then
               Me.Width = FROM_WIDTH2
            End If
            cmd1.Left = (Me.ScaleWidth - (2 * cmd1.Width) - X_GAP) / 2
            cmd2.Left = cmd1.Left + cmd1.Width + X_GAP
            cmdDetail.Visible = False
         End If
         cmd2.Top = cmd1.Top
   End Select
   cmdDetail.Top = cmd1.Top
   
   ' --- Set picture and label to center --------
'   ImgPicStyle.Left = (Me.ScaleWidth - txtPrompt.Width - lngX_Shift - (2 * X_BORDER)) / 2
   
   ' --- Set picture and label to left ----------
   ImgPicStyle.Left = X_BORDER
   
   txtPrompt.Left = ImgPicStyle.Left + lngX_Shift + X_GAP
   
   txtDetail.Visible = False
   txtDetail.Locked = True
   txtDetail.Text = gDetail
   txtDetail.Top = cmd1.Top + cmd1.Height + Y_GAP
   txtDetail.Width = Me.ScaleWidth - (2 * X_BORDER)
   txtDetail.Left = X_BORDER
   
   Me.Height = cmd1.Top + cmd1.Height + mWINDOW_BORDER + Y_GAP
     
   If Me.Height < txtPrompt.Height Then Me.Height = Me.Height + txtPrompt.Height
   
   
   
   
   If mSetFocus = vbDefaultButton1 Then
      cmd1.TabIndex = 0
      cmd2.TabIndex = 1
      cmdDetail.TabIndex = 2
      txtDetail.TabIndex = 3
   ElseIf mSetFocus = vbDefaultButton2 Then
      cmd2.TabIndex = 0
      cmdDetail.TabIndex = 1
      txtDetail.TabIndex = 2
      cmd1.TabIndex = 3
   ElseIf mSetFocus = vbDefaultButton2 Then
      cmdDetail.TabIndex = 0
      txtDetail.TabIndex = 1
      cmd1.TabIndex = 2
      cmd2.TabIndex = 3
   End If
   
   'for MySkin window ---------------------------
'   SendKeys "{TAB}"
   '---------------------------------------------
   
   mMousePointer = Screen.MousePointer
   Screen.MousePointer = vbDefault
   
   gDetail = ""
   
   

    
   Call InitForm_Style(Me, False, True, False)
   Call CenterForm(Me)
   
End Sub

Private Sub Form_Resize()
   'Me.ScaleWidth = Me.Width
   'Me.ScaleHeight = Me.Height
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Screen.MousePointer = mMousePointer
   If Not mblnConfirm Then
      Select Case mButton
         Case vbOKOnly
         
         Case vbYesNo
              mResult = vbNo
         Case vbOKCancel
              mResult = vbCancel
         Case vbAbortRetryIgnore, vbYesNoCancel, vbRetryCancel '---Not use
         
      End Select
      modMsgbox.LetResult = mResult
   End If
   Set frmMsgBox = Nothing
End Sub

Public Property Let LetPrompt(pPrompt As String)
   mPrompt = pPrompt
End Property

Public Property Let LetTitle(pTitle As String)
   mTitle = pTitle
End Property

Public Property Let LetStyle(pStyle As VbMsgBoxStyle)
   mStyle = pStyle
End Property

Public Property Let LetResult(pResult As VbMsgBoxResult)
   mResult = pResult
End Property

Public Property Let NotWordWrap(pNotWordWrap As Boolean)
   mNotWordWrap = pNotWordWrap
End Property
