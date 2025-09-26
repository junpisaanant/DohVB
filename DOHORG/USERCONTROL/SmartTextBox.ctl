VERSION 5.00
Begin VB.UserControl SmartTextBox 
   AutoRedraw      =   -1  'True
   ClientHeight    =   375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1455
   ScaleHeight     =   375
   ScaleWidth      =   1455
   ToolboxBitmap   =   "SmartTextBox.ctx":0000
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   315
      Index           =   1
      Left            =   30
      MultiLine       =   -1  'True
      TabIndex        =   2
      Text            =   "SmartTextBox.ctx":0312
      Top             =   30
      Width           =   1380
   End
   Begin VB.PictureBox Picture1 
      AutoRedraw      =   -1  'True
      Height          =   375
      Left            =   0
      ScaleHeight     =   315
      ScaleWidth      =   1395
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   1455
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         Height          =   315
         Index           =   0
         Left            =   0
         TabIndex        =   1
         Text            =   "Text1"
         Top             =   0
         Width           =   1380
      End
   End
End
Attribute VB_Name = "SmartTextBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const mNumOfScale = 20

Private Const mInitBorderWidth = 1

Private mBorderWidth As Long
Private mBorderStyle As eBorderStyle
Private mBorderColor As OLE_COLOR
Private mBackColor As OLE_COLOR
Private mBorderImage As StdPicture
Private mEnabled As Boolean
Private mDisableBackColor As OLE_COLOR
Private mDisableForeColor As OLE_COLOR
Private mInputStyle As eInputStyle
Private mMaxLength As Long
Private mMaxValue As Double
Private mMultiLine As Boolean
Private mPasswordChar As String
Private mScrollBars As ScrollBarConstants
Private mText As String
Private mTabOnEnter As Boolean
Private mForeColor As OLE_COLOR

Private mLastKeyAscii As Long
Private mAfterDot As Long

Private mMultiLineIndex As Long
Private mMouseEnter As Boolean

Private mLastPosX As Single
Private mLastPosY As Single
Private mLock As Boolean

Event Click()
Event Change()
Event KeyDown(KeyCode As Integer, Shift As Integer)
Event KeyPress(KeyAscii As Integer)
Event MouseEnter()
Event MouseExit()
Event KeyUp(KeyCode As Integer, Shift As Integer)
Private mPrevProc As Long
Private mNochange As Boolean

Public Property Let NoChange(pValue As Boolean)
   mNochange = pValue
   PropertyChanged "NoChange"
End Property

Public Property Get NoChange() As Boolean
   NoChange = mNochange
End Property

Public Property Get hwnd() As Long
   hwnd = Text1(0).hwnd
End Property
Public Sub DrawRefresh()
   Call Refresh_UserControl
End Sub

Public Property Let Alignment(pValue As AlignmentConstants)
   Text1(0).Alignment = pValue
   Text1(1).Alignment = pValue
   PropertyChanged "Alignment"
End Property

Public Property Get Alignment() As AlignmentConstants
   Alignment = Text1(0).Alignment
End Property

Public Property Let BackColor(pValue As OLE_COLOR)
   mBackColor = pValue
   PropertyChanged "BackColor"
   Refresh_UserControl
End Property

Public Property Get BackColor() As OLE_COLOR
   BackColor = mBackColor
End Property

Public Property Let BorderColor(pValue As OLE_COLOR)
   mBorderColor = pValue
   PropertyChanged "BorderColor"
   Refresh_UserControl
End Property

Public Property Get BorderColor() As OLE_COLOR
Attribute BorderColor.VB_ProcData.VB_Invoke_Property = ";Appearance"
Attribute BorderColor.VB_UserMemId = -520
   BorderColor = mBorderColor
End Property

Public Property Let BorderWidth(pValue As Long)
   mBorderWidth = pValue
   PropertyChanged "BorderWidth"
   Refresh_UserControl
End Property

Public Property Get BorderWidth() As Long
Attribute BorderWidth.VB_ProcData.VB_Invoke_Property = ";Appearance"
Attribute BorderWidth.VB_UserMemId = -505
   BorderWidth = mBorderWidth
End Property

Public Property Set BorderImage(pValue As StdPicture)
   Set mBorderImage = pValue
   PropertyChanged "BorderImage"
   Refresh_UserControl
End Property

Public Property Get BorderImage() As StdPicture
   Set BorderImage = mBorderImage
End Property

Public Property Let BorderStyle(pValue As eBorderStyle)
   mBorderStyle = pValue
   PropertyChanged "BorderStyle"
   Refresh_UserControl
End Property

Public Property Get BorderStyle() As eBorderStyle
   BorderStyle = mBorderStyle
End Property

Public Property Let Enabled(pValue As Boolean)
   mEnabled = pValue
   PropertyChanged "Enabled"
   Refresh_UserControl
End Property

Public Property Get Enabled() As Boolean
   Enabled = mEnabled
End Property

Public Property Let DisableBackColor(pValue As OLE_COLOR)
   mDisableBackColor = pValue
   PropertyChanged "DisableBackColor"
   Refresh_UserControl
End Property

Public Property Get DisableBackColor() As OLE_COLOR
   DisableBackColor = mDisableBackColor
End Property

Public Property Let DisableForeColor(pValue As OLE_COLOR)
   mDisableForeColor = pValue
   PropertyChanged "DisableForeColor"
   Refresh_UserControl
End Property

Public Property Get DisableForeColor() As OLE_COLOR
   DisableForeColor = mDisableForeColor
End Property

Public Property Let InputStyle(pValue As eInputStyle)
   mInputStyle = pValue
   PropertyChanged "InputStyle"
   Refresh_UserControl
End Property

Public Property Get InputStyle() As eInputStyle
   InputStyle = mInputStyle
End Property

Public Property Let Locked(pValue As Boolean)
   mLock = pValue
   PropertyChanged "Locked"
   Refresh_UserControl
End Property

Public Property Get Locked() As Boolean
   Locked = mLock
End Property

Public Property Let PasswordChar(pValue As String)
   mPasswordChar = pValue
   PropertyChanged "PasswordChar"
   Refresh_UserControl
End Property

Public Property Get PasswordChar() As String
   PasswordChar = mPasswordChar
End Property

Public Property Let MaxLength(pValue As Long)
   mMaxLength = pValue
   PropertyChanged "MaxLength"
   Refresh_UserControl
End Property

Public Property Get MaxLength() As Long
   MaxLength = mMaxLength
End Property

Public Property Let MaxValue(pValue As Double)
   mMaxValue = pValue
   PropertyChanged "MaxValue"
   Refresh_UserControl
End Property

Public Property Get MaxValue() As Double
   MaxValue = mMaxValue
End Property

Public Property Let Multiline(pValue As Boolean)
   mMultiLine = pValue
   PropertyChanged "MultiLine"
   Refresh_UserControl
End Property

Public Property Get Multiline() As Boolean
   Multiline = mMultiLine
End Property

Public Property Let ScrollBars(pValue As ScrollBarConstants)
   mScrollBars = pValue
   PropertyChanged "ScrollBars"
   Refresh_UserControl
End Property

Public Property Get ScrollBars() As ScrollBarConstants
   ScrollBars = mScrollBars
End Property


Public Property Let SelStart(pValue As Long)
   Text1(0).SelStart = pValue
   Text1(1).SelStart = pValue
End Property

Public Property Get SelStart() As Long
   SelStart = Text1(0).SelStart
End Property

Public Property Let SelLenth(pValue As Long)
   Text1(0).SelLength = pValue
   Text1(1).SelLength = pValue
End Property

Public Property Get SelLenth() As Long
   SelLenth = Text1(0).SelLength
End Property

Public Property Let TabOnEnter(pValue As Boolean)
   mTabOnEnter = pValue
   PropertyChanged "TabOnEnter"
   Refresh_UserControl
End Property

Public Property Get TabOnEnter() As Boolean
   TabOnEnter = mTabOnEnter
End Property

Public Property Let Text(pValue As String)
   mText = pValue
   PropertyChanged "Text"
   Refresh_UserControl
End Property

Public Property Get Text() As String
   Text = mText
End Property

Public Property Let ForeColor(pValue As OLE_COLOR)
   mForeColor = pValue
   PropertyChanged "ForeColor"
   Refresh_UserControl
End Property

Public Property Get ForeColor() As OLE_COLOR
   ForeColor = mForeColor
End Property

Public Property Set TextFont(pValue As Font)
   Set Text1(0).Font = pValue
   Set Text1(1).Font = pValue
   PropertyChanged "TextFont"
   Refresh_UserControl
End Property

Public Property Get TextFont() As Font
   Set TextFont = Text1(mMultiLineIndex).Font
End Property

Private Sub Picture1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
   
   If X > mLastPosX Or Y > mLastPosY Then
      mMouseEnter = False
      mLastPosX = X
      mLastPosY = Y
      RaiseEvent MouseExit
   Else
      mMouseEnter = True
      mLastPosX = X
      mLastPosY = Y
      RaiseEvent MouseEnter
   End If
End Sub

Private Sub Text1_Change(Index As Integer)
   mText = Text1(Index).Text
   RaiseEvent Change
End Sub

Private Sub Text1_Click(Index As Integer)
   If mInputStyle = eCurrency Then
      Dim dotpos As Long
      dotpos = InStr(1, Text1(mMultiLineIndex).Text, ".")
      If dotpos > 0 Then
         If mAfterDot < 0 Then
            Text1(mMultiLineIndex).SelStart = dotpos - mAfterDot
         Else
            Text1(mMultiLineIndex).SelStart = dotpos - 1
         End If
      Else
         Text1(mMultiLineIndex).SelStart = 0
      End If
   End If
   RaiseEvent Click
End Sub

Private Sub Text1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
   Dim pKeyCode As Integer
   If Not mEnabled Or mLock Then
      KeyCode = 0
      GoTo BEFORE_EXIT
   End If
   pKeyCode = KeyCode
   If mInputStyle = eCurrency Then
      If KeyCode < Asc("0") Or KeyCode > Asc("9") Then
         If KeyCode <> vbKeyBack And KeyCode <> vbKeyReturn And KeyCode <> Asc(".") And KeyCode <> vbKeyDelete Then
            KeyCode = 0
         ElseIf KeyCode = vbKeyDelete Then
            KeyCode = 0
            Text1(mMultiLineIndex).Text = "0.00"
            Text1(mMultiLineIndex).SelStart = 1
            mAfterDot = 0
            mLastKeyAscii = 0
         End If
      End If
   Else
      If KeyCode = vbKeyReturn Then
         If mMultiLine = False Then
            If mTabOnEnter Then
               SendKeys "{TAB}"
               KeyCode = 0
            End If
         End If
      End If
   End If
BEFORE_EXIT:
   RaiseEvent KeyDown(pKeyCode, Shift)
End Sub

Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)
   Dim pKeyAscii  As Integer
   If Not mEnabled Or mLock Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
   pKeyAscii = KeyAscii
   Select Case mInputStyle
      Case eInputStyle.eCurrency
         Dim pCurrency As Double
         Dim BeforeCursor As String
         Dim digit As Long
         Dim currentcursorpos As Long
         Dim dotpos As Long
         Dim exponent As Long
         Dim oldData As String
         Dim TextData As String
         oldData = Text1(mMultiLineIndex).Text
         TextData = Replace(Format(Text1(mMultiLineIndex).Text, "#,##0.00"), ",", "")
         dotpos = InStr(1, TextData, ".")
         If Len(Trim$(TextData)) = 0 Then
            BeforeCursor = 0
            digit = 0
         Else
            BeforeCursor = Left$(TextData, dotpos - 1)
            digit = Format(CLng(Mid$(TextData, dotpos + 1)), "###0.00")
         End If
         If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
            If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyReturn And KeyAscii <> Asc(".") And KeyAscii <> vbKeyDelete Then
               TextData = oldData
               dotpos = InStr(1, TextData, ".")
               If dotpos > 0 Then
                  If mAfterDot < 0 Then
                     Text1(mMultiLineIndex).SelStart = dotpos - mAfterDot
                  Else
                     Text1(mMultiLineIndex).SelStart = dotpos - 1
                  End If
               Else
                  Text1(mMultiLineIndex).SelStart = 0
               End If
               mLastKeyAscii = 0
               mAfterDot = 0
               KeyAscii = 0
               GoTo BEFORE_EXIT
            End If
         End If
         If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyReturn And KeyAscii <> Asc(".") And KeyAscii <> vbKeyDelete Then
            If mLastKeyAscii = Asc(".") Then
               If mAfterDot > -2 Then
                  pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 10) + (CLng(Right$(CStr(digit), 1)) / 100)
                  mAfterDot = mAfterDot - 1
               Else
                  pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 100) + (CLng(Left$(CStr(digit), 1)) / 10)
                  mAfterDot = -2
               End If
            Else
               pCurrency = (CDbl(BeforeCursor) * 10) + CDbl(Chr(KeyAscii)) + (digit / 100)
            End If
         Else
            If KeyAscii = Asc(".") Then
               pCurrency = TextData
               mLastKeyAscii = KeyAscii
               mAfterDot = -1
            ElseIf KeyAscii = vbKeyBack Then
               If mLastKeyAscii = Asc(".") Then
                  If mAfterDot = -2 Then
                     pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10)
                  Else
                     pCurrency = CDbl(BeforeCursor)
                  End If
               Else
                  If Len(BeforeCursor) - 1 = 0 Then
                     pCurrency = 0
                  Else
                     pCurrency = CDbl(Left(BeforeCursor, Len(BeforeCursor) - 1))
                  End If
               End If
               mAfterDot = mAfterDot + 1
               If mAfterDot = 0 Then
                  mLastKeyAscii = 0
               ElseIf mAfterDot > 0 Then
                  mAfterDot = 0
               End If
            Else
               pCurrency = TextData
            End If
         End If
         If mMaxValue < pCurrency Then
            TextData = oldData
            dotpos = InStr(1, TextData, ".")
            If dotpos > 0 Then
               If mAfterDot < 0 Then
                  Text1(mMultiLineIndex).SelStart = dotpos - mAfterDot
               Else
                  Text1(mMultiLineIndex).SelStart = dotpos - 1
               End If
            Else
               Text1(mMultiLineIndex).SelStart = 0
            End If
            mLastKeyAscii = 0
            mAfterDot = 0
            KeyAscii = 0
            GoTo BEFORE_EXIT
         End If
         Text1(mMultiLineIndex).Text = Format(pCurrency, "#,##0.00")
         dotpos = InStr(1, Text1(mMultiLineIndex).Text, ".")
         If dotpos > 0 Then
            If mAfterDot < 0 Then
               Text1(mMultiLineIndex).SelStart = dotpos - mAfterDot
            Else
               Text1(mMultiLineIndex).SelStart = dotpos - 1
            End If
         Else
            Text1(mMultiLineIndex).SelStart = 0
         End If
         KeyAscii = 0
      Case eInputStyle.eNumberOnly
         If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
            If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyReturn Then
               KeyAscii = 0
               GoTo BEFORE_EXIT
            End If
         End If
         RaiseEvent KeyPress(KeyAscii)
      Case eInputStyle.eFloating
         If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
            If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyReturn And KeyAscii <> Asc(".") Then
               KeyAscii = 0
               GoTo BEFORE_EXIT
            End If
         End If
         RaiseEvent KeyPress(KeyAscii)
      Case eInputStyle.eUpperCase
         KeyAscii = Asc(UCase(Chr(KeyAscii)))
         RaiseEvent KeyPress(KeyAscii)
      Case Else
         If mMultiLine = False Then
            If KeyAscii = vbKeyReturn Then
               KeyAscii = 0
               GoTo BEFORE_EXIT
            End If
         End If
   End Select
BEFORE_EXIT:
   RaiseEvent KeyPress(pKeyAscii)
End Sub

Private Sub Text1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
   If Not mEnabled Or mLock Then
      KeyCode = 0
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   RaiseEvent KeyUp(KeyCode, Shift)
End Sub

Private Sub Text1_MouseDown(Index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
   If Not mEnabled Or mLock Then
      If Button = vbRightButton Then
         Shift = -1
      End If
   End If
End Sub

Private Sub UserControl_Initialize()
   mLastKeyAscii = 0
   mAfterDot = 0
   mMouseEnter = False
   Text1(0).Text = ""
   Text1(1).Text = ""
End Sub

Private Sub UserControl_InitProperties()
   mBorderWidth = mInitBorderWidth
   mBorderStyle = eNone
   mBorderColor = vbBlack
   mBackColor = vbWhite
   mEnabled = True
   mDisableBackColor = &HE0E0E0
   mInputStyle = eNormal
   mMultiLine = False
   mTabOnEnter = False
   mForeColor = vbBlack
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
   mBackColor = PropBag.ReadProperty("BackColor", vbWhite)
   mNochange = PropBag.ReadProperty("NoChange", False)
   mBorderWidth = PropBag.ReadProperty("BorderWidth", mInitBorderWidth)
   mBorderStyle = PropBag.ReadProperty("BorderStyle", eBorderStyle.eNone)
   mBorderColor = PropBag.ReadProperty("BorderColor", &HE0E0E0)
   mDisableBackColor = PropBag.ReadProperty("DisableBackColor", &HE0E0E0)
   mDisableForeColor = PropBag.ReadProperty("DisableForeColor", vbWhite)
   mEnabled = PropBag.ReadProperty("Enabled", True)
   mLock = PropBag.ReadProperty("Locked", False)
   mInputStyle = PropBag.ReadProperty("InputStyle", eInputStyle.eNormal)
   mMaxLength = PropBag.ReadProperty("MaxLength", 255)
   mMultiLine = PropBag.ReadProperty("MultiLine", False)
   mMaxValue = PropBag.ReadProperty("MaxValue", 9999999999.99)
   mPasswordChar = PropBag.ReadProperty("PasswordChar", "")
   mScrollBars = PropBag.ReadProperty("ScrollBars", vbSBNone)
   mTabOnEnter = PropBag.ReadProperty("TabOnEnter", False)
   mText = PropBag.ReadProperty("Text", Text1(mMultiLineIndex).Text)
   Set mBorderImage = PropBag.ReadProperty("BorderImage", Nothing)
   mForeColor = PropBag.ReadProperty("ForeColor", vbBlack)
   Set Text1(0).Font = PropBag.ReadProperty("TextFont", Text1(0).Font)
   Set Text1(1).Font = PropBag.ReadProperty("TextFont", Text1(0).Font)
   Text1(0).Alignment = PropBag.ReadProperty("Alignment", vbLeftJustify)
   Text1(1).Alignment = PropBag.ReadProperty("Alignment", vbLeftJustify)
   Call Refresh_UserControl
End Sub

Private Sub UserControl_Show()
   Call Refresh_UserControl
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   Call PropBag.WriteProperty("Alignment", Text1(0).Alignment, vbLeftJustify)
   Call PropBag.WriteProperty("NoChange", mNochange, False)
   Call PropBag.WriteProperty("BackColor", mBackColor, vbWhite)
   Call PropBag.WriteProperty("BorderWidth", mBorderWidth, mInitBorderWidth)
   Call PropBag.WriteProperty("BorderStyle", mBorderStyle)
   Call PropBag.WriteProperty("BorderColor", mBorderColor)
   Call PropBag.WriteProperty("BorderImage", mBorderImage)
   Call PropBag.WriteProperty("DisableBackColor", mDisableBackColor, &HE0E0E0)
   Call PropBag.WriteProperty("DisableForeColor", mDisableForeColor, &H404040)
   Call PropBag.WriteProperty("Enabled", mEnabled, True)
   Call PropBag.WriteProperty("Locked", mLock, False)
   Call PropBag.WriteProperty("InputStyle", mInputStyle, eInputStyle.eNormal)
   Call PropBag.WriteProperty("PasswordChar", Text1(mMultiLineIndex).PasswordChar, "")
   Call PropBag.WriteProperty("MaxValue", MaxValue, 9999999999.99)
   Call PropBag.WriteProperty("MaxLength", Text1(mMultiLineIndex).MaxLength, 255)
   Call PropBag.WriteProperty("MultiLine", mMultiLine, False)
   Call PropBag.WriteProperty("ScrollBars", mScrollBars)
   Call PropBag.WriteProperty("TabOnEnter", mTabOnEnter)
   Call PropBag.WriteProperty("Text", mText)
   Call PropBag.WriteProperty("ForeColor", mForeColor, vbBlack)
   Call PropBag.WriteProperty("TextFont", Text1(mMultiLineIndex).Font, vbWindowText)
   Refresh_UserControl
End Sub

Private Sub Refresh_UserControl()
   If Not mNochange Then
      If Not mMultiLine Then
         UserControl.Height = 315
      End If
   End If
   Picture1.Width = UserControl.Width
   Picture1.Height = UserControl.Height
   Picture1.BorderStyle = mBorderStyle
   Picture1.BackColor = mBorderColor
   Picture1.Picture = mBorderImage
   If mMultiLine Then
      Text1(0).Visible = False
      Text1(1).Visible = True
      mMultiLineIndex = 1
      Select Case mScrollBars
         Case vbVertical
            ShowScrollBar Text1(mMultiLineIndex).hwnd, SB_VERT, True
            ShowScrollBar Text1(mMultiLineIndex).hwnd, SB_HORZ, False
         Case vbHorizontal
            ShowScrollBar Text1(mMultiLineIndex).hwnd, SB_VERT, False
            ShowScrollBar Text1(mMultiLineIndex).hwnd, SB_HORZ, True
         Case vbBoth
            ShowScrollBar Text1(mMultiLineIndex).hwnd, SB_BOTH, True
         Case vbSBNone
            ShowScrollBar Text1(mMultiLineIndex).hwnd, SB_BOTH, False
      End Select
   Else
      ShowScrollBar Text1(mMultiLineIndex).hwnd, SB_BOTH, False
      Text1(0).Visible = True
      Text1(1).Visible = False
      mMultiLineIndex = 0
   End If
   If ((mBorderWidth * mNumOfScale * 2) > Picture1.Width) Or ((mBorderWidth * mNumOfScale * 2) > Picture1.Height) Then
      mBorderWidth = 1
   End If
      
   Text1(mMultiLineIndex).Move mBorderWidth * Screen.TwipsPerPixelX, mBorderWidth * Screen.TwipsPerPixelY, Picture1.Width - ((2 * mBorderWidth * Screen.TwipsPerPixelX)), Picture1.Height - ((2 * mBorderWidth * Screen.TwipsPerPixelY))
   Text1(mMultiLineIndex).MaxLength = mMaxLength
   Text1(mMultiLineIndex).Locked = Not mEnabled
   Text1(mMultiLineIndex).TabStop = mEnabled
   Text1(mMultiLineIndex).PasswordChar = mPasswordChar
   
   If mEnabled Then
      Text1(mMultiLineIndex).ForeColor = mForeColor
      Text1(mMultiLineIndex).BackColor = mBackColor
   Else
      Text1(mMultiLineIndex).ForeColor = mDisableForeColor
      Text1(mMultiLineIndex).BackColor = mDisableBackColor
   End If
   If mInputStyle = eCurrency Then
      Text1(mMultiLineIndex).Alignment = vbRightJustify
      Text1(mMultiLineIndex).MaxLength = Len(Format(mMaxValue, "#,##0.00"))
   Else
      Text1(mMultiLineIndex).Text = mText
   End If
End Sub

Private Sub UserControl_Resize()
   Call Refresh_UserControl
End Sub

