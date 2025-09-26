VERSION 5.00
Begin VB.UserControl cStatusBar 
   Alignable       =   -1  'True
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   ClientHeight    =   495
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   15390
   ClipControls    =   0   'False
   ScaleHeight     =   450
   ScaleMode       =   0  'User
   ScaleWidth      =   800
   ToolboxBitmap   =   "cStatusBar.ctx":0000
   Begin VB.TextBox txtStatus 
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   2
      Left            =   4590
      Locked          =   -1  'True
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   104
      Visible         =   0   'False
      Width           =   2400
   End
   Begin VB.TextBox txtStatus 
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   1
      Left            =   2610
      Locked          =   -1  'True
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   104
      Width           =   1815
   End
   Begin VB.TextBox txtStatus 
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   0
      Left            =   660
      Locked          =   -1  'True
      TabIndex        =   3
      TabStop         =   0   'False
      Text            =   " ADMIN"
      Top             =   104
      Width           =   1455
   End
   Begin VB.TextBox txtStatus 
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   4
      Left            =   9720
      Locked          =   -1  'True
      TabIndex        =   2
      TabStop         =   0   'False
      Text            =   "Version : ๑.๐.๐"
      Top             =   104
      Width           =   1545
   End
   Begin VB.TextBox txtStatus 
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   3
      Left            =   7380
      Locked          =   -1  'True
      TabIndex        =   1
      TabStop         =   0   'False
      Text            =   "หน้าจอที่ : ๙.๙.๙.๙.๙.๙.๙.๙"
      Top             =   104
      Width           =   1875
   End
   Begin VB.TextBox txtStatus 
      BorderStyle     =   0  'None
      Height          =   255
      Index           =   5
      Left            =   11430
      Locked          =   -1  'True
      TabIndex        =   0
      TabStop         =   0   'False
      Text            =   "LANG"
      Top             =   104
      Width           =   345
   End
   Begin VB.Timer tmrTime 
      Interval        =   1000
      Left            =   120
      Top             =   30
   End
   Begin VB.Shape ShpProgressBG 
      BackColor       =   &H00B56B31&
      BackStyle       =   1  'Opaque
      BorderColor     =   &H00B56B31&
      FillColor       =   &H00B56B31&
      FillStyle       =   0  'Solid
      Height          =   390
      Left            =   0
      Top             =   0
      Width           =   11925
   End
End
Attribute VB_Name = "cStatusBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Comment tmrTime  กับ  Hook ไปนะ เอาออกก่อน Make Program ด้วย

Public gDiffTime As Date
Private Const COLOR_MANUBAR = &H8B705B

Private Type RECT
   Left As Long
   Top As Long
   Right As Long
   Bottom As Long
End Type

Public Enum StatusMode
   SM_NORMAL = 0
   SM_ADD
   SM_EDIT
   SM_DEL
   SM_QUERY
   SM_REPORT
End Enum

Private Const BDR_RAISEDINNER = &H4
Private Const BF_LEFT = &H1
Private Const BF_RIGHT = &H4
Private Const BF_TOP = &H2
Private Const BF_BOTTOM = &H8
Private Const BF_RECT = (BF_LEFT Or BF_TOP Or BF_RIGHT Or BF_BOTTOM)
Const mMode = "" '"Mode : "

Dim m_Mode As String
Private self As Boolean

Private sTime As String
Private m_min As Double
Private m_max As Double
Private WithEvents m_ShellHook As CShellHookEvent
Attribute m_ShellHook.VB_VarHelpID = -1

Private Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, lpRect As RECT) As Long
Private Declare Function DrawEdge Lib "user32" (ByVal hdc As Long, qrc As RECT, ByVal edge As Long, ByVal grfFlags As Long) As Long

'pData : yyyy-mm-dd hh:mm:ss
Public Property Let CurrentTime(pDateTime As String)
Dim dNow As Date
Dim dSet As Date
Dim yy As Integer
Dim mm As Integer
Dim dd As Integer
Dim hh As Integer
Dim mi As Integer
Dim ss As Integer
   dNow = Now
   yy = Left(pDateTime, 4)
   mm = mID(pDateTime, 6, 2)
   dd = mID(pDateTime, 9, 2)
   hh = mID(pDateTime, 12, 2)
   mi = mID(pDateTime, 15, 2)
   ss = mID(pDateTime, 18, 2)
   dSet = DateSerial(yy, mm, dd) + TimeSerial(hh, mi, ss)
   gDiffTime = dSet - dNow
End Property

'return yyyy-mm-dd hh:mm:ss
Public Property Get CurrentTime() As String
Attribute CurrentTime.VB_MemberFlags = "400"
   Dim dDate As Date
   Dim syy As String
   Dim smm As String
   Dim sdd As String
   Dim shh As String
   Dim smi As String
   Dim sss As String
   dDate = Now + gDiffTime
   syy = Format(year(dDate), "0000")
   smm = Format(month(dDate), "00")
   sdd = Format(day(dDate), "00")
   shh = Format(Hour(dDate), "00")
   smi = Format(Minute(dDate), "00")
   sss = Format(Second(dDate), "00")
   CurrentTime = syy & "-" & smm & "-" & sdd & " " & shh & ":" & smi & ":" & sss
'it can't use this coz yyyy is depend on locale
'   CurrentTime = Format(Now + gDiffTime, "yyyy-mm-dd hh:mm:ss")
End Property

Public Property Let User(pData As String)

      txtStatus(0).Text = "ผู้ใช้ : " & gUserName

'   If TESTING_TIME Then
'      txtStatus(0).Text = ""
'   Else
'      txtStatus(0).Text = gUserName
'   End If
End Property

Public Property Let Mode(pData As String)
    
    txtStatus(2).Text = "Mode : " & pData
   m_Mode = pData
'   If TESTING_TIME Then
'      txtStatus(2).Text = "Mode : "
'   Else
'      txtStatus(2).Text = "Mode : " & pData
'   End If
End Property

Public Property Let FormNo(pData As String)
   txtStatus(3).Text = "หน้าจอ : " & pData
   
'   If TESTING_TIME Then
'      txtStatus(3).Text = "Screen No. : "
'   Else
'      txtStatus(3).Text = "Screen No. : " & pData
'   End If
End Property

Public Property Let Version(pData As String)
   
   txtStatus(4).Text = "เวอร์ชั่น : " & pData
'   If TESTING_TIME Then
'      txtStatus(4).Text = "Version : "
'   Else
'      txtStatus(4).Text = "Version : " & pData
'   End If
End Property

Public Property Let max(pData As Double)
   m_max = pData
End Property

Public Property Let Min(pData As Double)
   m_min = pData
End Property

Public Property Let value(pData As Double)
Dim dValue As Double
Dim capt As String
Dim wid As Integer
   wid = ShpProgressBG.Width
   If pData > m_max Then
      dValue = m_max
   ElseIf pData < m_min Then
      dValue = m_min
   Else
      dValue = pData
   End If
   If m_max - m_min = 0 Then
'      ShpProgressBG.Caption = ""
'      pnlProgressFG.Caption = ""
   Else
      'pnlProgressFG.Width = (pData - m_min) / (m_max - m_min) * wid
      capt = Format((pData - m_min) / (m_max - m_min) * 100, "##0.00") & " %"
      'ShpProgressBG.Caption = Space(10) & capt
      'pnlProgressFG.Caption = Space(10) & capt
   End If
End Property

Public Property Let ShowProgress(pData As Boolean)
   ShpProgressBG.Visible = pData
End Property

'pUpdateDate : yyyy-mm-dd hh:mm:ss
Public Sub SetUpdate(pUpdateUser As String, pUpdateDate As String)
Dim tmp As String
   If TESTING_TIME Then
      txtStatus(2).Text = "Mode : "
   Else
      tmp = EngShortDate2(Left(pUpdateDate, 10)) & Right(pUpdateDate, 9)
      txtStatus(2).Text = "Mode : " & pUpdateUser & " " & tmp
   End If
End Sub

Private Sub m_ShellHook_LanguageChange(ByVal LocID As Long)
   Dim s As String
   s = modSysUtil.GetLocaleInfo(LocID, LOCALE_SISO639LANGNAME)
   txtStatus(5).Text = UCase$(s) 'UCase$(Left$(s, 1)) & LCase$(mID$(s, 2))
End Sub

Private Sub tmrTime_Timer()
Dim sNow As String


   sNow = Format(Now + gDiffTime, "yyyy-mm-dd hh:mm:ss")

   If mID(sNow, 1, 4) > val(gConstYearLimit) Then
      sTime = ThaiShortDate(Left(sNow, 10)) & Right(sNow, 9)
   Else
      sTime = ThaiShortDate(Left(sNow, 10)) & Right(sNow, 9)
   End If
   If TESTING_TIME Then
      txtStatus(1).Text = ""
   Else
      If gUserName <> "" Then
         txtStatus(1).Text = sTime
      End If
   End If

End Sub

Private Sub UserControl_Initialize()
   Dim s As String
   
   If gRuntime Then
      Call modShellHook.Initialize
   End If
   
   UserControl.Picture = LoadResPicture("STATUS_BAR", 0)
   ShpProgressBG.Visible = False
   ShpProgressBG.Top = 0
   txtStatus(0).Text = gUserName
   txtStatus(1).Text = ""
   txtStatus(2).Text = mMode
   txtStatus(3).Text = "หน้าจอ : "
'   If TESTING_TIME Then
'      txtStatus(4).Text = "Version : "
'   Else
      txtStatus(4).Text = "เวอร์ชั่น  : " & gVersion
'   End If
   
   Call UserControl_Show
   
   If gRuntime Then
      Set m_ShellHook = modShellHook.ShellHookEvent
   End If
   s = modSysUtil.GetLocaleInfo(GetKeyboardLocaleID(), LOCALE_SISO639LANGNAME)
   txtStatus(5).Text = UCase$(s) 'UCase$(Left$(s, 1)) & LCase$(mID$(s, 2))
   
End Sub

'Private Sub UserControl_Paint()
'   Dim rc As RECT
'
'   GetClientRect UserControl.hWnd, rc
'   rc.Top = rc.Top + 1
'   DrawEdge UserControl.hdc, rc, BDR_RAISEDINNER, BF_RECT
'   'pnlStatus.BackColor = COLOR_MANUBAR
'End Sub

Private Sub UserControl_Resize()
   ' UserControl.Height = 600
   'UserControl.Width = 800
End Sub

Private Sub UserControl_Show()
Dim sNow As String
   sNow = Format(Now, "yyyy-mm-dd hh:mm:ss")
   If mID(sNow, 1, 4) > val(gConstYearLimit) Then
      sTime = ThaiShortDate(Left(sNow, 10)) & Right(sNow, 9)
   Else
      sTime = ThaiShortDate(Left(sNow, 10)) & Right(sNow, 9)
   End If
   If TESTING_TIME Then
      txtStatus(1).Text = ""
   Else
      If gUserName <> "" Then
         txtStatus(1).Text = sTime
      End If
   End If
End Sub

Private Sub UserControl_Terminate()
  'Call modShellHook.Terminate
   If gRuntime Then
      Call modShellHook.TerminateHook
   End If
End Sub

Property Let MsgMode(sMsg As String)
   m_Mode = sMsg
   txtStatus(2).Text = mMode & m_Mode
End Property

Property Get MsgMode() As String
   MsgMode = m_Mode
End Property
