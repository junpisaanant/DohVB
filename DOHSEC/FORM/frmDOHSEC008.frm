VERSION 5.00
Object = "{9549825A-3FC1-4B06-A75C-63817C37DA3A}#1.0#0"; "SmartUI.ocx"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{0357D97A-FA53-484E-8B28-3B1BDAD37129}#5.2#0"; "SMTISC5.ocx"
Begin VB.Form frmDOHSEC008 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "ประกาศ"
   ClientHeight    =   7590
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   11085
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7590
   ScaleWidth      =   11085
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   390
      Top             =   8160
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame fraMain 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   390
      Left            =   30
      TabIndex        =   12
      Top             =   7140
      Width           =   11070
      Begin VB.CommandButton cmdExit 
         Appearance      =   0  'Flat
         Caption         =   "ออก"
         Height          =   360
         HelpContextID   =   1
         Index           =   3
         Left            =   9840
         MaskColor       =   &H80000012&
         TabIndex        =   9
         Top             =   30
         WhatsThisHelpID =   1
         Width           =   1170
      End
      Begin VB.CommandButton cmdMain 
         Appearance      =   0  'Flat
         Caption         =   "ตกลง"
         Height          =   360
         Index           =   4
         Left            =   8640
         MaskColor       =   &H80000012&
         TabIndex        =   8
         Tag             =   "0"
         Top             =   30
         WhatsThisHelpID =   2
         Width           =   1170
      End
   End
   Begin SmartUI.SUIFrame SUIFrame1 
      Height          =   7110
      Left            =   30
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   -30
      Width           =   11025
      _ExtentX        =   19447
      _ExtentY        =   12541
      enabled         =   -1  'True
      borderstyle     =   1
      caption         =   "ข้อความประกาศ"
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
      Begin VB.ComboBox cboFontSize 
         Height          =   315
         ItemData        =   "frmDOHSEC008.frx":0000
         Left            =   210
         List            =   "frmDOHSEC008.frx":0034
         TabIndex        =   0
         Text            =   "14"
         Top             =   330
         Width           =   675
      End
      Begin VB.PictureBox cmdBold 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   1500
         Picture         =   "frmDOHSEC008.frx":0076
         ScaleHeight     =   330
         ScaleWidth      =   360
         TabIndex        =   1
         Top             =   330
         Width           =   360
      End
      Begin VB.PictureBox cmdAlignC 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   3870
         Picture         =   "frmDOHSEC008.frx":06E8
         ScaleHeight     =   330
         ScaleWidth      =   360
         TabIndex        =   6
         Top             =   330
         Width           =   360
      End
      Begin VB.PictureBox cmdAlignL 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   3510
         Picture         =   "frmDOHSEC008.frx":0D5A
         ScaleHeight     =   330
         ScaleWidth      =   360
         TabIndex        =   5
         Top             =   330
         Width           =   360
      End
      Begin VB.PictureBox cmdBullet 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   2880
         Picture         =   "frmDOHSEC008.frx":13CC
         ScaleHeight     =   330
         ScaleWidth      =   360
         TabIndex        =   4
         Top             =   330
         Width           =   360
      End
      Begin VB.PictureBox cmdUnderline 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   2220
         Picture         =   "frmDOHSEC008.frx":1A3E
         ScaleHeight     =   330
         ScaleWidth      =   360
         TabIndex        =   3
         Top             =   330
         Width           =   360
      End
      Begin VB.PictureBox cmdItalic 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   1860
         Picture         =   "frmDOHSEC008.frx":20B0
         ScaleHeight     =   330
         ScaleWidth      =   360
         TabIndex        =   2
         Top             =   330
         Width           =   360
      End
      Begin VB.PictureBox cmdColor 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   4800
         Picture         =   "frmDOHSEC008.frx":2722
         ScaleHeight     =   330
         ScaleWidth      =   360
         TabIndex        =   7
         Top             =   330
         Width           =   360
      End
      Begin VB.PictureBox cmdAlignR 
         Appearance      =   0  'Flat
         BackColor       =   &H00E0E0E0&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   330
         Left            =   4230
         Picture         =   "frmDOHSEC008.frx":2D94
         ScaleHeight     =   330
         ScaleWidth      =   360
         TabIndex        =   14
         Top             =   330
         Width           =   360
      End
      Begin VB.CommandButton cmdPrint 
         Height          =   420
         Index           =   0
         Left            =   10260
         Picture         =   "frmDOHSEC008.frx":3406
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         Top             =   210
         Width           =   495
      End
      Begin RichTextLib.RichTextBox rtfField 
         Height          =   6255
         Left            =   210
         TabIndex        =   13
         Top             =   750
         Width           =   10545
         _ExtentX        =   18600
         _ExtentY        =   11033
         _Version        =   393217
         Enabled         =   -1  'True
         ScrollBars      =   2
         TextRTF         =   $"frmDOHSEC008.frx":355E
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
   End
   Begin SMTISC5.SmarTISc SmartTisC 
      Height          =   645
      Left            =   8790
      TabIndex        =   15
      Top             =   4500
      Width           =   675
      _ExtentX        =   1191
      _ExtentY        =   1138
   End
End
Attribute VB_Name = "frmDOHSEC008"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME$ = "frmDOHSEC008"
Private Const OBJECT_CODE$ = "SECS008"
Private Const CORDIA_NEW = 4
Private Const DEFAULT_FONT_NAME = "TH SarabunPSK"
Private Const SPACIAL_CHARACTER = "`"
Private mLock As clsLockUI
Private Index As Integer
Private mFileName As String
Private canChangeFormat As Boolean
Private mCancel As Boolean
Public MaxFileSize As String

Public Property Get IsCancel() As Boolean
   IsCancel = mCancel
End Property
Public Property Get FileName() As String
   FileName = mFileName
End Property
Public Property Let pMaxFileSize(val As String)
   MaxFileSize = val
End Property

Public Property Let FileName(val As String)
   mFileName = val
End Property

Public Property Get ObjCode()
On Error GoTo ErrHandle
   ObjCode = OBJECT_CODE$
BEFORE_EXIT:
   Exit Property
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "PropGet_ObjCode")
   Err.Raise gErrhandler.LastErrNo, "PropGet_ObjCode", gErrhandler.LastErrMsg
End Property

Private Sub cboFontSize_Click()
On Error GoTo ErrHandle
   selectFontSize
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboFontSize_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cboFontSize_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyAscii = 13 Then
      selectFontSize
   End If
   
   If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
      KeyAscii = 0
   End If


   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cboFontSize_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub selectFontSize()
On Error GoTo ErrHandle
   If canChangeFormat Then
      rtfField.SelFontSize = cboFontSize.Text
   '   rtfField.SetFocus
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "selectFontSize")
   Err.Raise gErrhandler.LastErrNo, "selectFontSize", gErrhandler.LastErrMsg
End Sub

Private Sub cmdAlignC_Click()
On Error GoTo ErrHandle
   
   alignCClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAlignC_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub cmdAlignL_Click()
On Error GoTo ErrHandle
   alignLClick
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAlignL_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdAlignR_Click()
On Error GoTo ErrHandle
   
   alignRClick
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdAlignR_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBold_Click()
On Error GoTo ErrHandle

   If rtfField.SelBold Then
      boldClick False
   Else
      boldClick True
   End If
      
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBold_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdBullet_Click()
On Error GoTo ErrHandle
    If rtfField.SelBullet Then
      BulletClick False
   Else
      BulletClick True
   End If
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdBullet_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdColor_Click()
On Error GoTo ErrHandle
   colorClick
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdColor_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub colorClick()
On Error GoTo ErrHandle
   CommonDialog1.ShowColor
   rtfField.SelColor = CommonDialog1.color
   rtfField.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "colorClick")
   Err.Raise gErrhandler.LastErrNo, "colorClick", gErrhandler.LastErrMsg
End Sub


Private Sub cmdExit_Click(Index As Integer)
On Error GoTo ErrHandle
   
   mCancel = True
   Me.Hide
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdItalic_Click()
On Error GoTo ErrHandle
   
   If rtfField.SelItalic Then
      ItalicClick False
   Else
      ItalicClick True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdItalic_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdMain_Click(Index As Integer)
On Error GoTo ErrHandle
   Dim filesize  As Long
   Dim ErrMsg  As String
   mFileName = App.path & "\tmpFile.rtf"
   rtfField.SaveFile mFileName
   filesize = FileLen(FileName) ' bytes
   
   If MaxFileSize = "" Then
      ErrMsg = "ไม่สามารถสร้างไฟล์ได้เนื่องจากยังไม่มีการกำหนด NOTICE_MAX_FILE_SIZE"
      ShowMsg ErrMsg, vbInformation
      mLock.UnlockUI
      Exit Sub
   ElseIf CDbl(MaxFileSize) < filesize Then
      ErrMsg = "ไม่สามารถบันทึกไฟล์ได้เนื่องจากขนาดไฟล์ใหญ่กว่าที่กำหนดไว้ ( " & MaxFileSize & " bytes )"
      ShowMsg ErrMsg, vbInformation
      mLock.UnlockUI
      Exit Sub
   End If
   
   mCancel = False
  ' AddImage_ToSever FileName, 10000
   Me.Hide
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   Err.Raise gErrhandler.LastErrNo, "cmdExit_Click", gErrhandler.LastErrMsg
End Sub

Private Sub cmdUnderline_Click()
On Error GoTo ErrHandle
         
   If rtfField.SelUnderline Then
      UnderlineClick False
   Else
      UnderlineClick True
   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdUnderline_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Dim s As String
   Set mLock = New clsLockUI
   mLock.Init Me
   If Not mLock.LockUI Then
      Exit Sub
   End If
   canChangeFormat = True
   Theme_SetForm Me
   If FileName <> "" Then
      rtfField.FileName = FileName
   End If
      
   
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle
   Set mLock = Nothing
   RestoreStatus
   Set frmDOHSEC008 = Nothing
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub


Private Sub BulletClick(Value As Boolean)
On Error GoTo ErrHandle

   If Not canChangeFormat Then
      Exit Sub
   End If
   
   If Value Then
      rtfField.SelBullet = 1
      cmdBullet.Picture = LoadResPicture("BULLET_C", vbResBitmap)
   Else
      rtfField.SelBullet = 0
      cmdBullet.Picture = LoadResPicture("BULLET", vbResBitmap)
   End If
   rtfField.SetFocus
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "BulletClick")
   Err.Raise gErrhandler.LastErrNo, "BulletClick", gErrhandler.LastErrMsg
End Sub


Private Sub boldClick(Value As Boolean)
On Error GoTo ErrHandle


   If Not canChangeFormat Then
      Exit Sub
   End If
   
   If Value Then
      rtfField.SelBold = 1
      cmdBold.Picture = LoadResPicture("B_C", vbResBitmap)
   Else
      rtfField.SelBold = 0
      cmdBold.Picture = LoadResPicture("B", vbResBitmap)
   End If
   rtfField.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "boldClick")
   Err.Raise gErrhandler.LastErrNo, "boldClick", gErrhandler.LastErrMsg
End Sub

Private Sub ItalicClick(Value As Boolean)
On Error GoTo ErrHandle
   
   If Not canChangeFormat Then
      Exit Sub
   End If
   
   If Value Then
      rtfField.SelItalic = 1
      cmdItalic.Picture = LoadResPicture("I_C", vbResBitmap)
   Else
      rtfField.SelItalic = 0
      cmdItalic.Picture = LoadResPicture("I", vbResBitmap)
   End If
   
   rtfField.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ItalicClick")
   Err.Raise gErrhandler.LastErrNo, "ItalicClick", gErrhandler.LastErrMsg
End Sub


Private Sub UnderlineClick(Value As Boolean)
On Error GoTo ErrHandle


   If Not canChangeFormat Then
      Exit Sub
   End If
   
   
   If Value Then
      rtfField.SelUnderline = 1
      cmdUnderline.Picture = LoadResPicture("U_C", vbResBitmap)
   Else
      rtfField.SelUnderline = 0
      cmdUnderline.Picture = LoadResPicture("U", vbResBitmap)
   End If
   rtfField.SetFocus
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "UnderlineClick")
   Err.Raise gErrhandler.LastErrNo, "UnderlineClick", gErrhandler.LastErrMsg
End Sub


Private Sub alignLClick()
On Error GoTo ErrHandle

   If Not canChangeFormat Then
      Exit Sub
   End If
   
   resetAlign
   rtfField.SelAlignment = 0
   cmdAlignL.Picture = LoadResPicture("L_C", vbResBitmap)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "alignLClick")
   Err.Raise gErrhandler.LastErrNo, "alignLClick", gErrhandler.LastErrMsg
End Sub


Private Sub alignCClick()
On Error GoTo ErrHandle

   If Not canChangeFormat Then
      Exit Sub
   End If
   
   resetAlign
   rtfField.SelAlignment = 2
   cmdAlignC.Picture = LoadResPicture("C_C", vbResBitmap)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "alignCClick")
   Err.Raise gErrhandler.LastErrNo, "alignCClick", gErrhandler.LastErrMsg
End Sub

Private Sub alignRClick()
On Error GoTo ErrHandle

   If Not canChangeFormat Then
      Exit Sub
   End If
   
   resetAlign
   rtfField.SelAlignment = 1
   cmdAlignR.Picture = LoadResPicture("R_C", vbResBitmap)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "alignRClick")
   Err.Raise gErrhandler.LastErrNo, "alignRClick", gErrhandler.LastErrMsg
End Sub

Private Sub resetAlign()
On Error GoTo ErrHandle
   cmdAlignC.Picture = LoadResPicture("C", vbResBitmap)
   cmdAlignL.Picture = LoadResPicture("L", vbResBitmap)
   cmdAlignR.Picture = LoadResPicture("R", vbResBitmap)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "resetAlign")
   Err.Raise gErrhandler.LastErrNo, "resetAlign", gErrhandler.LastErrMsg
End Sub


Private Function AddImage_ToSever(ByVal sFileName As String, ByVal FileID As Long) As Boolean
On Error GoTo ErrHandle
Dim mSmtis As clsSmtis
Set mSmtis = New clsSmtis

AddImage_ToSever = False

   If Not mSmtis.Connect(SmartTisC) Then GoTo BEFORE_EXIT
   If Not mSmtis.SendFile(SmartTisC, sFileName, FileID) Then GoTo BEFORE_EXIT
   Call mSmtis.DisConnect(SmartTisC)

AddImage_ToSever = True

BEFORE_EXIT:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Exit Function
ErrHandle:
   If Not mSmtis Is Nothing Then Set mSmtis = Nothing
   Call gErrhandler.LogError(MODULE_NAME, "AddImage_ToSever")
   Err.Raise gErrhandler.LastErrNo, "AddImage_ToSever", gErrhandler.LastErrMsg
End Function



Private Sub rtfField_Click()
On Error GoTo ErrHandle

   setFormat rtfField
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "rtfField_Click")
   Err.Raise gErrhandler.LastErrNo, "rtfField_Click", gErrhandler.LastErrMsg
End Sub



Private Sub rtfField_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   Index = rtfField.SelStart
   If KeyCode <> 46 Then GoTo BEFORE_EXIT  ' Delete Press
   
   If Len(rtfField.Text) = 0 Then
      rtfField.TextRTF = ""
   End If
  
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "rtfField_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub rtfField_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   Dim indexTmp As Integer
   indexTmp = rtfField.SelStart
   If KeyAscii = 22 Then  ' ctrl + v
      indexTmp = rtfField.SelStart
      rtfField.SelStart = Index
      'rtfField.SelStart = 0
      'rtfField.Span SPACIAL_CHARACTER, True, True
      rtfField.SelLength = rtfField.SelLength + 1 + indexTmp
      rtfField.font.Name = DEFAULT_FONT_NAME
      rtfField.SelFontName = DEFAULT_FONT_NAME
      rtfField.SelStart = indexTmp
   End If
   


BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "rtfField_KeyPress")
   Err.Raise gErrhandler.LastErrNo, "rtfField_KeyPress", gErrhandler.LastErrMsg
End Sub
Private Sub setFormat(ctrl As RichTextBox)
On Error GoTo ErrHandle

   canChangeFormat = False
   If ctrl.SelAlignment = 0 Then alignLClick
   If ctrl.SelAlignment = 1 Then alignRClick
   If ctrl.SelAlignment = 2 Then alignCClick
   
   If ctrl.SelBold Then
      boldClick True
   Else:
      boldClick False
   End If
   
   If ctrl.SelBullet Then
      BulletClick True
   Else: BulletClick False
   End If
   
   If ctrl.SelItalic Then
      ItalicClick True
   Else: ItalicClick False
   End If
   
   If ctrl.SelUnderline Then
      UnderlineClick True
   Else: UnderlineClick False
   End If
   
   If ctrl.SelFontSize <> Null Then
      cboFontSize.Text = ctrl.SelFontSize
   End If
   
   canChangeFormat = True
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "setFormat")
   Err.Raise gErrhandler.LastErrNo, "setFormat", gErrhandler.LastErrMsg
End Sub
