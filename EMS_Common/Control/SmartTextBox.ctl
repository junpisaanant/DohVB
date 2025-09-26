VERSION 5.00
Begin VB.UserControl SmartTextBox 
   AutoRedraw      =   -1  'True
   ClientHeight    =   405
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1470
   ScaleHeight     =   405
   ScaleWidth      =   1470
   ToolboxBitmap   =   "SmartTextBox.ctx":0000
   Begin VB.TextBox Text1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      Height          =   315
      Index           =   1
      Left            =   30
      MultiLine       =   -1  'True
      TabIndex        =   2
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
         Left            =   30
         TabIndex        =   1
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

Private Const MODULE_NAME = "SmartTextBox"

Private Const KEYCODE_DEL As Integer = 46
Private Const KEYASCII_BS As Integer = 8
Private Const KEYASCII_COPY As Integer = 3
Private Const KEYASCII_PASTE As Integer = 22
Private Const KEYASCII_CUT As Integer = 24
Private Const KEYASCII_NEGATIVE As Integer = 45
Private Const KEYASCII_DECIMAL_POINT As Integer = 46
Private Const KEYASCII_NUM0 As Integer = 48
Private Const KEYASCII_NUM1 As Integer = 49
Private Const KEYASCII_NUM2 As Integer = 50
Private Const KEYASCII_NUM3 As Integer = 51
Private Const KEYASCII_NUM4 As Integer = 52
Private Const KEYASCII_NUM5 As Integer = 53
Private Const KEYASCII_NUM6 As Integer = 54
Private Const KEYASCII_NUM7 As Integer = 55
Private Const KEYASCII_NUM8 As Integer = 56
Private Const KEYASCII_NUM9 As Integer = 57

Private Const DEF_MAX_VALUE As Double = 9999999999.99
Private Const MAX_VALUE As Double = 9999999999999.99
Private Const MAX_METER_LEN As Integer = 9

Private Const mNumOfScale = 20
Private mNegative As Boolean
Private Const mInitBorderWidth = 1
Private mHasNegative As Boolean
Private mBorderWidth As Long
Private mBorderStyle As eBorderStyle
Private mBorderColor As OLE_COLOR
Private mBackColor As OLE_COLOR
Private mBorderImage As StdPicture
Private mEnabled As Boolean
Private mLockBorderColor As OLE_COLOR
Private mDisableBackColor As OLE_COLOR
Private mDisableForeColor As OLE_COLOR
Private mInputStyle As eInputStyle
Private mMaxLength As Long
Private mMaxValue As Double
Private mMultiLine As Boolean
Private mPasswordChar As String
Private mScrollBars As ScrollBarConstants
Private mText As String
Private mTagId As String
Private mOldText As String
Private mTabOnEnter As Boolean
Private mForeColor As OLE_COLOR

Private mDisableBorderColor As OLE_COLOR
Private mDisableBorderColorChange As Boolean

Private mLastKeyAscii As Long
Private mAfterDot As Long

Private mMultiLineIndex As Long
Private mMouseEnter As Boolean

Private mLastPosX As Single
Private mLastPosY As Single
Private mLock As Boolean
Private mPreventChangeEvent As Boolean

Event Click()
Event Change()
Event KeyDown(KeyCode As Integer, Shift As Integer)
Event KeyPress(KeyAscii As Integer)
Event MouseEnter()
Event MouseExit()
Event KeyUp(KeyCode As Integer, Shift As Integer)
Private mPrevProc As Long
Private mNochange As Boolean
Private mforceKey As Boolean
Private mFixLength As Long

Private Const EC_LEFTMARGIN As Long = &H1&
Private Const EC_RIGHTMARGIN As Long = &H2&
Private Const EC_USEFONTINFO As Long = &HFFFF&
Private Const EM_SETMARGINS As Long = &HD3&
Private Const EM_GETMARGINS As Long = &HD4&
Private Declare Function SendMessageLong Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long

Public Property Let FixLength(pValue As Boolean)
   mFixLength = pValue
   PropertyChanged "FixLength"
End Property

Public Property Get FixLength() As Boolean
   FixLength = mFixLength
End Property

Public Property Get ForceKey() As Boolean
   ForceKey = mforceKey
End Property

Public Property Let ForceKey(pValue As Boolean)
   mforceKey = pValue
   PropertyChanged "ForceKey"
   Refresh_UserControl
End Property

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

Public Function ValidateInput(pLabel As String, Optional pForceKey As Boolean = False) As Boolean
On Error GoTo ErrHandle
   ValidateInput = False
   If mforceKey Or pForceKey Then
      Select Case mInputStyle
         Case ePetrol, eCurrency, eCurrency3Degit, eFloating, eNumberHasComma
            If Len(Trim$(Text1(mMultiLineIndex).Text)) = 0 Then
               Call MsgBox(GetMsg(Missing_Data, pLabel), vbExclamation, MSG_TITLE_EXCLAMATION)
               If Text1(mMultiLineIndex).Enabled Then
                  Text1(mMultiLineIndex).SetFocus
               End If
               GoTo BEFORE_EXIT
            End If
         Case eNumberOnly
            If Len(Trim$(Text1(mMultiLineIndex).Text)) = 0 Then
               Call MsgBox(GetMsg(Missing_Data, pLabel), vbExclamation, MSG_TITLE_EXCLAMATION)
               If Text1(mMultiLineIndex).Enabled Then
                  Text1(mMultiLineIndex).SetFocus
               End If
               GoTo BEFORE_EXIT
            ElseIf mFixLength Then
               If Len(Trim$(Text1(mMultiLineIndex).Text)) <> mMaxLength Then
                  Call MsgBox(GetMsg(No_Data_Match, pLabel, "ข้อมูล" & pLabel & " ต้องมีความยาว" & mMaxLength & "ตัว เช่น " & String(mMaxLength, "0")), vbExclamation, MSG_TITLE_EXCLAMATION)
                  If Text1(mMultiLineIndex).Enabled Then
                     Text1(mMultiLineIndex).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
            End If
         Case Else
            If Len(Trim$(Text1(mMultiLineIndex).Text)) = 0 Then
               Call MsgBox(GetMsg(Missing_Data, pLabel), vbExclamation, MSG_TITLE_EXCLAMATION)
               If Text1(mMultiLineIndex).Enabled Then
                  Text1(mMultiLineIndex).SetFocus
               End If
               GoTo BEFORE_EXIT
            ElseIf mFixLength Then
               If Len(Trim$(Text1(mMultiLineIndex).Text)) <> mMaxLength Then
                  Call MsgBox(GetMsg(No_Data_Match, pLabel, "ข้อมูล" & pLabel & " ต้องมีความยาว" & mMaxLength & "ตัว เช่น " & String(mMaxLength, "0")), vbExclamation, MSG_TITLE_EXCLAMATION)
                  If Text1(mMultiLineIndex).Enabled Then
                     Text1(mMultiLineIndex).SetFocus
                  End If
                  GoTo BEFORE_EXIT
               End If
            End If
      End Select
   End If
   ValidateInput = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateInput")
   Err.Raise gErrhandler.LastErrNo, "ValidateInput", gErrhandler.LastErrMsg
   Resume
End Function

Public Property Let alignment(pValue As AlignmentConstants)
   
   If InputStyle = eMeter Then pValue = AlignmentConstants.vbRightJustify
  
   Text1(0).alignment = pValue
   Text1(1).alignment = pValue

   PropertyChanged "Alignment"
End Property

Public Property Get alignment() As AlignmentConstants
   alignment = Text1(0).alignment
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
   BorderColor = mBorderColor
End Property

Public Property Let BorderWidth(pValue As Long)
   mBorderWidth = pValue
   PropertyChanged "BorderWidth"
   Refresh_UserControl
End Property

Public Property Get BorderWidth() As Long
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



Public Property Let LockedBorderColor(pValue As OLE_COLOR)
   mLockBorderColor = pValue
   PropertyChanged "LockedBorderColor"
   Refresh_UserControl
End Property

Public Property Get LockedBorderColor() As OLE_COLOR
   LockedBorderColor = mLockBorderColor
End Property



Public Property Let DisableForeColor(pValue As OLE_COLOR)
   mDisableForeColor = pValue
   PropertyChanged "DisableForeColor"
   Refresh_UserControl
End Property

Public Property Get DisableForeColor() As OLE_COLOR
   DisableForeColor = mDisableForeColor
End Property

Public Property Get DisableBorderColor() As OLE_COLOR
   DisableBorderColor = mDisableBorderColor
End Property

Public Property Let DisableBorderColor(pValue As OLE_COLOR)
   If Not pValue = mDisableBorderColor Then
      mDisableBorderColorChange = True
   Else
      mDisableBorderColorChange = False
   End If
   mDisableBorderColor = pValue
   
   PropertyChanged "DisableBorderColor"
   Refresh_UserControl
End Property

Public Property Let InputStyle(pValue As eInputStyle)
   mInputStyle = pValue
   If pValue = eMeter Then
      mMaxLength = MAX_METER_LEN
      Text1(0).alignment = AlignmentConstants.vbRightJustify
      Text1(1).alignment = AlignmentConstants.vbRightJustify
      PropertyChanged "Alignment"
   End If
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
   If pValue > MAX_VALUE Then
      pValue = MAX_VALUE
   End If
   mMaxValue = pValue
   
   If InputStyle = eMeter Then mMaxLength = MAX_METER_LEN
   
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

Public Property Let id(pValue As String)
   mTagId = pValue
   PropertyChanged "Id"
   Refresh_UserControl
End Property

Public Property Get id() As String
   id = mTagId
End Property

Public Property Let Text(pValue As String)
   If mInputStyle = eMeter Then
      mText = pValue
      Call FormatMeterWhileKeying(mText)
   Else
      mText = pValue
   End If
   PropertyChanged "Text"
   Refresh_UserControl
End Property

Public Property Get Text() As String
   If mInputStyle = eMeter Then
      Text = Replace$(mText, ",", "")
   Else
      Text = mText
   End If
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

Public Sub SetTextWithOutChangeEvent(ByVal sText As String)
   On Error Resume Next
   mPreventChangeEvent = True
   Me.Text = sText
   mPreventChangeEvent = False
End Sub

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
   If mInputStyle <> eNormal And mInputStyle <> eUpperCase Then
      If Not IsNumeric(UnFormat_Number(mText)) And Trim$(mText) <> "" Then
         'Call GetResMsg(0, "รูปแบบตัวเลขไม่ถูกต้อง", , vbExclamation, MSG_TITLE_EXCLAMATION)
         'mText = mOldText
         'Text1(Index).Text = mOldText
      End If
   End If
   If mPreventChangeEvent Then
      'Do Nothing
   Else
      RaiseEvent Change
   End If
   mOldText = mText
End Sub

Private Sub Text1_Click(Index As Integer)
   If InputStyle = ePetrol Then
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

Private Sub Text1_GotFocus(Index As Integer)
   Text1(Index).SelStart = 0
   Text1(Index).SelLength = Len(Text1(Index).Text)
End Sub

Private Sub Text1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   Dim pKeyCode As Integer
   Dim pShift As Integer
   If Locked Or Not Enabled Then Exit Sub
   If KeyCode = vbKeyInsert And Shift = 1 Then
      If mInputStyle <> eNormal And mInputStyle <> eUpperCase Then
         If Not IsNumeric(VB.Clipboard.GetText(1)) Then
            KeyCode = 0
            Shift = 0
            GoTo BEFORE_EXIT
         End If
      End If
      GoTo BEFORE_EXIT
   End If
   
   If KeyCode = vbKeyHome Or KeyCode = vbKeyEnd Then
      GoTo BEFORE_EXIT
   End If
   If mInputStyle = ePetrol Then
      If Not mHasNegative Then
         If KeyCode = Asc("-") Then
            KeyCode = 0
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   If KeyCode <> vbKeyLeft And KeyCode <> vbKeyRight And KeyCode <> vbKeyUp And KeyCode <> vbKeyDown Then
      If Not mEnabled Or mLock Then
         KeyCode = 0
         GoTo BEFORE_EXIT
      End If
   End If
   
   pKeyCode = KeyCode
   pShift = Shift
   If mInputStyle = eMeter Or mInputStyle = eCurrency Or mInputStyle = eCurrency3Degit Or mInputStyle = eNumberHasComma Then
      Call HandleKeying(Text1(Index), 0, KeyCode)
      GoTo BEFORE_EXIT
   End If
   
   If mInputStyle = ePetrol Or mInputStyle = eCurrency Or mInputStyle = eCurrency3Degit Then
      If KeyCode = vbKeyReturn Then
         If mMultiLine = False Then
            If mTabOnEnter Then
               SendKeys "{TAB}"
               KeyCode = 0
            End If
         End If
      End If
      If KeyCode < Asc("0") Or KeyCode > Asc("9") Then
         If KeyCode <> vbKeyBack And KeyCode <> vbKeyReturn And KeyCode <> Asc(".") And KeyCode <> Asc("-") And KeyCode <> vbKeyDelete Then
            KeyCode = 0
         ElseIf KeyCode = vbKeyDelete Then
            KeyCode = 0
            
            If mInputStyle = ePetrol Then
               Text1(mMultiLineIndex).Text = ""
               'Text1(mMultiLineIndex).Text = "0.0"
            ElseIf mInputStyle = eCurrency Then
               Text1(mMultiLineIndex).Text = ""
               'Text1(mMultiLineIndex).Text = "0.00"
            ElseIf mInputStyle = eCurrency3Degit Then
               Text1(mMultiLineIndex).Text = ""
               'Text1(mMultiLineIndex).Text = "0.000"
            End If
            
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
   RaiseEvent KeyDown(pKeyCode, pShift)
   Exit Sub
ErrHandle:
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Text1_KeyPress(Index As Integer, KeyAscii As Integer)
   Dim pKeyAscii  As Integer
   Dim pCurrency As Double
   Dim BeforeCursor As String
   Dim AfterCursor As String
   Dim digit As String
   Dim currentcursorpos As Long
   Dim dotpos As Long
   Dim exponent As Long
   Dim oldData As String
   Dim TextData As String
   Dim pDigit As Long
   If Locked Or Not Enabled Then Exit Sub
   
   If KeyAscii = vbKeyTab Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
   If Not mEnabled Or mLock Then
      KeyAscii = 0
      GoTo BEFORE_EXIT
   End If
   
   pKeyAscii = KeyAscii
   If mInputStyle = eMeter Or mInputStyle = eCurrency Or mInputStyle = eCurrency3Degit Or mInputStyle = eNumberHasComma Then
      Call HandleKeying(Text1(Index), KeyAscii, 0)
      GoTo BEFORE_EXIT
   End If
   If mInputStyle = ePetrol Or mInputStyle = eCurrency Or mInputStyle = eCurrency3Degit Then
      If KeyAscii = Asc("-") Then
         If Not mHasNegative Then
            KeyAscii = 0
            GoTo BEFORE_EXIT
         End If
      End If
   End If
   
   ' เชค MaxLength
   If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyReturn And Text1(Index).SelLength = 0 Then
      Select Case mInputStyle
         Case eInputStyle.ePetrol, eInputStyle.eCurrency, eInputStyle.eCurrency3Degit, eInputStyle.eNumberHasComma, eInputStyle.eFloating
                     If UnFormat_Number(mText) > mMaxValue And mMaxValue > 0 Then
                        KeyAscii = 0
                        GoTo BEFORE_EXIT
                     End If
         Case eInputStyle.eUpperCase, eInputStyle.eNumberOnly, eInputStyle.eNormal
                     If Len(mText) >= mMaxLength And mMaxLength > 0 Then
                        KeyAscii = 0
                        GoTo BEFORE_EXIT
                     End If
      End Select
   End If
   
   
   
   Select Case mInputStyle
      Case eInputStyle.ePetrol, eInputStyle.eCurrency, eInputStyle.eCurrency3Degit, eInputStyle.eNumberHasComma
         oldData = Text1(mMultiLineIndex).Text
         
         If mInputStyle = ePetrol Then
            pDigit = -1
            TextData = Replace(Format(Text1(mMultiLineIndex).Text, "#,##0.0"), ",", "")
            TextData = Replace(TextData, "-", "")
         ElseIf mInputStyle = eCurrency Then
            pDigit = -2
            TextData = Replace(Format(Text1(mMultiLineIndex).Text, "#,##0.00"), ",", "")
            TextData = Replace(TextData, "-", "")
         ElseIf mInputStyle = eCurrency3Degit Then
            pDigit = -3
            TextData = Replace(Format(Text1(mMultiLineIndex).Text, "#,##0.000"), ",", "")
            TextData = Replace(TextData, "-", "")
         Else
            pDigit = 0
            TextData = Replace(Format(Text1(mMultiLineIndex).Text, "#,##0"), ",", "")
            TextData = Replace(TextData, "-", "")
         End If
         If val(TextData) = 0 Then
            If KeyAscii = Asc("-") Then
               mNegative = True
            End If
         End If
         dotpos = InStr(1, TextData, ".")
         If Len(Trim$(TextData)) = 0 Then
            BeforeCursor = 0
            digit = 0
         Else
            If dotpos > 0 Then
               BeforeCursor = Left$(TextData, dotpos - 1)
               
               If mInputStyle = ePetrol Then
                  digit = Format(CLng(Mid$(TextData, dotpos + 1)), "0")
               ElseIf mInputStyle = eCurrency Then
                  digit = Format(CLng(Mid$(TextData, dotpos + 1)), "00")
               ElseIf mInputStyle = eCurrency3Degit Then
                  digit = Format(CLng(Mid$(TextData, dotpos + 1)), "000")
               End If
            Else
               BeforeCursor = TextData
            End If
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
               Select Case mAfterDot
                  Case -1
                     If pDigit = -1 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 10)
                     ElseIf pDigit = -2 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 10) + (CLng(Right$(CStr(digit), 1)) / 100)
                     ElseIf pDigit = -3 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 10)
                        If Len(digit) >= 2 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 2, 1)) / 100)
                        End If
                        pCurrency = pCurrency + (CLng(Right$(CStr(digit), 1)) / 1000)
                     ElseIf pDigit = -5 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 10)
                        If Len(digit) >= 2 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 2, 1)) / 100)
                        End If
                        If Len(digit) >= 3 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 3, 1)) / 1000)
                        End If
                        If Len(digit) >= 4 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 4, 1)) / 10000)
                        End If
                        If Len(digit) >= 5 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 5, 1)) / 100000)
                        End If
                     End If
                  Case -2
                     If pDigit = -1 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10)
                     ElseIf pDigit = -2 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 100) + (CLng(Left$(CStr(digit), 1)) / 10)
                     ElseIf pDigit = -3 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 100) + (CLng(Left$(CStr(digit), 1)) / 10) + (CLng(Right$(CStr(digit), 1)) / 1000)
                     ElseIf pDigit = -5 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 100) + (CLng(Left$(CStr(digit), 1)) / 10) + (CLng(Mid$(CStr(digit), 3, 1)) / 1000) + (CLng(Mid$(CStr(digit), 4, 1)) / 10000) + (CLng(Mid$(CStr(digit), 5, 1)) / 100000)
                     End If
                  Case -3
                     If pDigit <> -15 Then
                        pCurrency = CDbl(BeforeCursor) + (CLng(Chr(KeyAscii)) / 1000) + (CLng(Left$(CStr(digit), 1)) / 10)
                        If Len(digit) >= 2 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 2, 1)) / 100)
                        End If
                     Else
                        pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10) + (CLng(Mid$(CStr(digit), 2, 1)) / 100) + (CLng(Chr(KeyAscii)) / 1000) + (CLng(Mid$(CStr(digit), 4, 1)) / 10000) + (CLng(Mid$(CStr(digit), 5, 1)) / 100000)
                     End If
                  Case -4
                     pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10) + (CLng(Mid$(CStr(digit), 2, 1)) / 100) + (CLng(Mid$(CStr(digit), 3, 1)) / 1000) + (CLng(Chr(KeyAscii)) / 10000) + (CLng(Mid$(CStr(digit), 5, 1)) / 100000)
                  Case -5
                     pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10) + (CLng(Mid$(CStr(digit), 2, 1)) / 100) + (CLng(Mid$(CStr(digit), 3, 1)) / 1000) + (CLng(Mid$(CStr(digit), 4, 1)) / 10000) + (CLng(Chr(KeyAscii)) / 100000)
               End Select
               If mAfterDot > pDigit Then
                  mAfterDot = mAfterDot - 1
               Else
                  mAfterDot = pDigit
               End If
            Else
               pCurrency = (CDbl(BeforeCursor) * 10) + CDbl(Chr(KeyAscii)) + (val(digit) / 100)
            End If
         Else
            If KeyAscii = Asc(".") Then
               If mInputStyle = eNumberHasComma Then
                  KeyAscii = 0
                  GoTo BEFORE_EXIT
               End If
               pCurrency = val(TextData)
               mLastKeyAscii = KeyAscii
               mAfterDot = -1
            ElseIf KeyAscii = vbKeyBack Then
               If mLastKeyAscii = Asc(".") Then
                  Select Case mAfterDot
                     Case -1
                        pCurrency = CDbl(BeforeCursor)
                     Case -2
                        pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10)
                     Case -3
                        pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10)
                        If Len(digit) >= 2 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 2, 1)) / 100)
                        End If
                     Case -4
                        pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10)
                        If Len(digit) >= 2 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 2, 1)) / 100)
                        End If
                        If Len(digit) >= 3 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 3, 1)) / 1000)
                        End If
                     Case -5
                        pCurrency = CDbl(BeforeCursor) + (CLng(Left$(CStr(digit), 1)) / 10)
                        If Len(digit) >= 2 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 2, 1)) / 100)
                        End If
                        If Len(digit) >= 3 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 3, 1)) / 1000)
                        End If
                        If Len(digit) >= 4 Then
                           pCurrency = pCurrency + (CLng(Mid$(CStr(digit), 4, 1)) / 10000)
                        End If
                     Case Else
                        pCurrency = CDbl(BeforeCursor)
                  End Select
               Else
                  If Len(BeforeCursor) - 1 = 0 Then
                     pCurrency = 0
                  Else
                     If IsNumeric(UnFormat_Number(BeforeCursor)) Then
                        pCurrency = CDbl(Left(BeforeCursor, Len(BeforeCursor) - 1))
                     End If
                  End If
               End If
               mAfterDot = mAfterDot + 1
               If mAfterDot = 0 Then
                  mLastKeyAscii = 0
               ElseIf mAfterDot > 0 Then
                  mAfterDot = 0
               End If
            Else
               pCurrency = val(TextData)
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
               Text1(mMultiLineIndex).SelStart = Len(Text1(mMultiLineIndex).Text)
            End If
            mLastKeyAscii = 0
            mAfterDot = 0
            KeyAscii = 0
            GoTo BEFORE_EXIT
         End If
         If pCurrency = 0 Then
            If mLastKeyAscii <> Asc("-") Then
               mNegative = False
            End If
         End If
         
         If mInputStyle = ePetrol Then
            Text1(mMultiLineIndex).Text = IIf(mNegative, "-", "") & Format(pCurrency, "#,##0.0")
         ElseIf mInputStyle = eCurrency Then
            Text1(mMultiLineIndex).Text = IIf(mNegative, "-", "") & Format(pCurrency, "#,##0.00")
         ElseIf mInputStyle = eCurrency3Degit Then
            Text1(mMultiLineIndex).Text = IIf(mNegative, "-", "") & Format(pCurrency, "#,##0.000")
         Else
            Text1(mMultiLineIndex).Text = IIf(mNegative, "-", "") & Format(pCurrency, "#,##0")
         End If
         dotpos = InStr(1, Text1(mMultiLineIndex).Text, ".")
         If dotpos > 0 Then
            If mAfterDot < 0 Then
               Text1(mMultiLineIndex).SelStart = dotpos - mAfterDot
            Else
               Text1(mMultiLineIndex).SelStart = dotpos - 1
            End If
         Else
            Text1(mMultiLineIndex).SelStart = Len(Text1(mMultiLineIndex).Text)
         End If
         KeyAscii = 0
      Case eInputStyle.eNumberOnly
         oldData = Text1(Index).Text
         If Text1(Index).SelStart - 1 >= 0 Then
            BeforeCursor = Left$(oldData, Text1(Index).SelStart)
         End If
         If Len(oldData) > 0 Then
            If Text1(Index).SelStart + Text1(Index).SelLength + 1 > 0 Then
               AfterCursor = Mid$(oldData, Text1(Index).SelStart + Text1(Index).SelLength + 1)
            End If
         End If
         If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
            If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyReturn Then
               KeyAscii = 0
               GoTo BEFORE_EXIT
            End If
         End If
         If mMaxValue > 0 Then
            TextData = BeforeCursor & ChrW$(KeyAscii) & AfterCursor
            If val(TextData) > mMaxValue Then
               KeyAscii = 0
               GoTo BEFORE_EXIT
            End If
         End If
         RaiseEvent KeyPress(KeyAscii)
         Exit Sub
      Case eInputStyle.eFloating
         If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
            If KeyAscii <> vbKeyBack And KeyAscii <> vbKeyReturn And KeyAscii <> Asc(".") Then
               KeyAscii = 0
               GoTo BEFORE_EXIT
            End If
         End If
         RaiseEvent KeyPress(KeyAscii)
         Exit Sub
      Case eInputStyle.eUpperCase
         KeyAscii = Asc(UCase(Chr(KeyAscii)))
         RaiseEvent KeyPress(KeyAscii)
         Exit Sub
      Case Else
         If mMultiLine = False Then
            If KeyAscii = vbKeyReturn Then
               KeyAscii = 0
               GoTo BEFORE_EXIT
            End If
         End If
   End Select
BEFORE_EXIT:
   If Not Locked And Enabled Then RaiseEvent KeyPress(pKeyAscii)
End Sub

Private Sub Text1_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
   If Not mEnabled Or mLock Then
      KeyCode = 0
      GoTo BEFORE_EXIT
   End If
BEFORE_EXIT:
   RaiseEvent KeyUp(KeyCode, Shift)
End Sub

Private Sub Text1_LostFocus(Index As Integer)
On Error Resume Next
   Select Case mInputStyle
   Case eInputStyle.eCurrency
      If Len(Text1(Index).Text) > 0 And mText <> "-" Then
         Text1(Index).Text = Format(val(Replace$(Text1(Index).Text, ",", "")), "#,##0.00")
      End If
   Case eInputStyle.eCurrency3Degit
      If Len(Text1(Index).Text) > 0 Then
         Text1(Index).Text = Format(val(Replace$(Text1(Index).Text, ",", "")), "#,##0.000")
      End If
   Case eInputStyle.eNumberHasComma
      If Len(Text1(Index).Text) > 0 Then
         Text1(Index).Text = Format(val(Replace$(Text1(Index).Text, ",", "")), "#,##0")
      End If
   End Select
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
   mMaxValue = DEF_MAX_VALUE
   mLockBorderColor = RGB(150, 150, 150)
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
      
   mBackColor = PropBag.ReadProperty("BackColor", vbWhite)
   mNochange = PropBag.ReadProperty("NoChange", False)
   mBorderWidth = PropBag.ReadProperty("BorderWidth", mInitBorderWidth)
   mBorderStyle = PropBag.ReadProperty("BorderStyle", eBorderStyle.eNone)
   mBorderColor = PropBag.ReadProperty("BorderColor", &HE0E0E0)
   mLockBorderColor = PropBag.ReadProperty("LockedBorderColor", RGB(150, 150, 150))
   mDisableBackColor = PropBag.ReadProperty("DisableBackColor", &HE0E0E0)
   mDisableForeColor = PropBag.ReadProperty("DisableForeColor", vbWhite)
   mEnabled = PropBag.ReadProperty("Enabled", True)
   mLock = PropBag.ReadProperty("Locked", False)
   mInputStyle = PropBag.ReadProperty("InputStyle", eInputStyle.eNormal)
   mMaxLength = PropBag.ReadProperty("MaxLength", 255)
   mMultiLine = PropBag.ReadProperty("MultiLine", False)
   mMaxValue = PropBag.ReadProperty("MaxValue", DEF_MAX_VALUE)
   If mMaxValue > MAX_VALUE Then
      mMaxValue = MAX_VALUE
   End If
   mPasswordChar = PropBag.ReadProperty("PasswordChar", "")
   mScrollBars = PropBag.ReadProperty("ScrollBars", vbSBNone)
   mTabOnEnter = PropBag.ReadProperty("TabOnEnter", False)
   mText = PropBag.ReadProperty("Text", Text1(mMultiLineIndex).Text)
   mTagId = PropBag.ReadProperty("Id", mTagId)
   mFixLength = PropBag.ReadProperty("FixLength", mFixLength)
   Set mBorderImage = PropBag.ReadProperty("BorderImage", Nothing)
   mForeColor = PropBag.ReadProperty("ForeColor", vbBlack)
   mforceKey = PropBag.ReadProperty("ForceKey", False)
   Set Text1(0).Font = PropBag.ReadProperty("TextFont", Text1(0).Font)
   Set Text1(1).Font = PropBag.ReadProperty("TextFont", Text1(0).Font)
   If InputStyle = eMeter Then
      Text1(0).alignment = vbRightJustify
      Text1(1).alignment = vbRightJustify
   Else
      Text1(0).alignment = PropBag.ReadProperty("Alignment", vbLeftJustify)
      Text1(1).alignment = PropBag.ReadProperty("Alignment", vbLeftJustify)
   End If
   
   mDisableBorderColor = PropBag.ReadProperty("DisableBorderColor", RGB(0, 0, 0))
   
   Call Refresh_UserControl
End Sub

Private Sub UserControl_Show()
   'set Left/Right margin, high order byte is right margin, low order byte is left margin (unit in pixel)
   'so &H20001 means right margin=2 pixels, left margin=1 pixel
   Call SendMessageLong(Text1(0).hwnd, EM_SETMARGINS, EC_LEFTMARGIN Or EC_RIGHTMARGIN, &H20001)
   Call SendMessageLong(Text1(1).hwnd, EM_SETMARGINS, EC_LEFTMARGIN Or EC_RIGHTMARGIN, &H20001)

   Call Refresh_UserControl
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   
   
   Call PropBag.WriteProperty("Alignment", Text1(0).alignment, vbLeftJustify)
   Call PropBag.WriteProperty("NoChange", mNochange, False)
   Call PropBag.WriteProperty("BackColor", mBackColor, vbWhite)
   Call PropBag.WriteProperty("BorderWidth", mBorderWidth, mInitBorderWidth)
   Call PropBag.WriteProperty("BorderStyle", mBorderStyle)
   Call PropBag.WriteProperty("BorderColor", mBorderColor)
   Call PropBag.WriteProperty("BorderImage", mBorderImage)
   Call PropBag.WriteProperty("LockedBorderColor", mLockBorderColor, RGB(150, 150, 150))
   Call PropBag.WriteProperty("DisableBackColor", mDisableBackColor, &HE0E0E0)
   Call PropBag.WriteProperty("DisableForeColor", mDisableForeColor, &H404040)
   Call PropBag.WriteProperty("Enabled", mEnabled, True)
   Call PropBag.WriteProperty("Locked", mLock, False)
   Call PropBag.WriteProperty("InputStyle", mInputStyle, eInputStyle.eNormal)
   Call PropBag.WriteProperty("PasswordChar", Text1(mMultiLineIndex).PasswordChar, "")
   Call PropBag.WriteProperty("MaxValue", mMaxValue, 9999999999.99)
   Call PropBag.WriteProperty("MaxLength", Text1(mMultiLineIndex).MaxLength, 255)
   Call PropBag.WriteProperty("MultiLine", mMultiLine, False)
   Call PropBag.WriteProperty("ScrollBars", mScrollBars)
   Call PropBag.WriteProperty("TabOnEnter", mTabOnEnter)
   Call PropBag.WriteProperty("Text", mText)
   Call PropBag.WriteProperty("Id", mTagId)
   Call PropBag.WriteProperty("ForeColor", mForeColor, vbBlack)
   Call PropBag.WriteProperty("ForceKey", mforceKey, False)
   Call PropBag.WriteProperty("FixLength", mFixLength, 50)
   Call PropBag.WriteProperty("TextFont", Text1(mMultiLineIndex).Font, vbWindowText)
   
   Call PropBag.WriteProperty("DisableBorderColor", mDisableBorderColor, RGB(0, 0, 0))
   
   Refresh_UserControl
End Sub

Private Sub Refresh_UserControl()
On Error GoTo ErrHandle
   If Not mNochange Then
      If Not mMultiLine Then
         UserControl.Height = 315
      End If
   End If
   Picture1.Width = UserControl.Width
   Picture1.Height = UserControl.Height
   Picture1.BorderStyle = mBorderStyle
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
   'UserControl.Enabled = mEnabled
   
   
   If Not mEnabled Or mLock Then
      Text1(mMultiLineIndex).Locked = True
      Text1(0).TabStop = False
      Text1(1).TabStop = False
      UserControl.Extender.TabStop = False
   Else
      Text1(mMultiLineIndex).Locked = False
      Text1(0).TabStop = True
      Text1(1).TabStop = True
      UserControl.Extender.TabStop = True
   End If
   Text1(mMultiLineIndex).PasswordChar = mPasswordChar
   'UserControl.Enabled = mEnabled
   
   If mEnabled Then
      Text1(mMultiLineIndex).ForeColor = mForeColor
      Text1(mMultiLineIndex).BackColor = mBackColor
      Picture1.BackColor = mBorderColor
   Else
      If mDisableBorderColorChange Then
         Picture1.BackColor = mDisableBorderColor
      Else
         Picture1.BackColor = mBorderColor
      End If
      Text1(mMultiLineIndex).ForeColor = mDisableForeColor
      Text1(mMultiLineIndex).BackColor = mDisableBackColor
   End If
   
   If mLock And mEnabled Then
'      Text1(mMultiLineIndex).ForeColor = mLockForeColor
      Picture1.BackColor = mLockBorderColor
   End If
   
   If mInputStyle = ePetrol Then
      Text1(mMultiLineIndex).alignment = vbRightJustify
      Text1(mMultiLineIndex).MaxLength = Len(Format(mMaxValue, "#,##0.0"))
   ElseIf mInputStyle = eCurrency Then
      Text1(mMultiLineIndex).alignment = vbRightJustify
      Text1(mMultiLineIndex).MaxLength = Len(Format(mMaxValue, "#,##0.00"))
   ElseIf mInputStyle = eCurrency3Degit Then
      Text1(mMultiLineIndex).alignment = vbRightJustify
      Text1(mMultiLineIndex).MaxLength = Len(Format(mMaxValue, "#,##0.000"))
   ElseIf mInputStyle = eNumberHasComma Then
      Text1(mMultiLineIndex).alignment = vbRightJustify
      Text1(mMultiLineIndex).MaxLength = Len(Format(mMaxValue, "#,##0"))
   End If
   
   If Len(Trim$(mText)) > 0 Then
      Select Case mInputStyle
         Case ePetrol
            Text1(mMultiLineIndex).Text = Format(mText, "#,##0.0")
         Case eCurrency
            Text1(mMultiLineIndex).Text = Format(mText, "#,##0.00")
         Case eCurrency3Degit
            Text1(mMultiLineIndex).Text = Format(mText, "#,##0.000")
         Case eNumberHasComma
            Text1(mMultiLineIndex).Text = Format(mText, "#,##0")
         Case eInputStyle.eUpperCase
            Text1(mMultiLineIndex).Text = UCase(mText)
         Case Else
            Text1(mMultiLineIndex).Text = mText
      End Select
   Else
      Text1(mMultiLineIndex).Text = ""
   End If
   
   If InputStyle = eMeter Then
      mMaxLength = MAX_METER_LEN
   End If
   
'   Text1(mMultiLineIndex).tag = mId
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Err.Raise gErrhandler.LastErrNo, "Refresh_Usercontrol", gErrhandler.LastErrMsg
End Sub

Private Sub UserControl_Resize()
   Call Refresh_UserControl
End Sub







' Meter

Private Function GetTextAfterKeying(ByVal ctlTextBox As textbox, ByVal KeyAscii As Integer, ByVal KeyCode As Integer, ByRef iSelStart As Long) As String
Dim s As String, z As String
Dim s1 As String
Dim s2 As String
Dim k As Integer
   s = ctlTextBox.Text
   iSelStart = ctlTextBox.SelStart
   If Len(s) > 0 Then
      If ctlTextBox.SelStart > 0 Then
         s1 = Left$(s, ctlTextBox.SelStart)
      End If
      If (ctlTextBox.SelStart + ctlTextBox.SelLength + 1) > 0 Then
         s2 = Mid$(s, ctlTextBox.SelStart + ctlTextBox.SelLength + 1)
      End If
   End If
   If KeyCode > 0 Then
      Select Case KeyCode
      Case KEYCODE_DEL
         If ctlTextBox.SelLength > 0 Then
            s = s1 & s2
         Else
            If Len(s2) > 0 Then
               s = s1 & Mid$(s2, 2)
            Else
               s = s1
            End If
         End If
      End Select
   ElseIf KeyAscii > 0 Then
      Select Case KeyAscii
      Case Is >= 32
         s = s1 & Chr$(KeyAscii) & s2
         iSelStart = iSelStart + 1
      Case KEYASCII_BS
         If ctlTextBox.SelLength > 0 Then
            s = s1 & s2
         Else
            If Len(s1) > 0 Then
               s = Left$(s1, Len(s1) - 1) & s2
               iSelStart = iSelStart - 1
            Else
               s = s2
            End If
         End If
      Case KEYASCII_PASTE
         z = Clipboard.GetText
         s = s1 & z & s2
         iSelStart = iSelStart + Len(z)
      Case KEYASCII_CUT
         s = s1 & s2
      End Select
   End If
   GetTextAfterKeying = s
End Function

Private Sub HandleKeying(ByVal ctlTextBox As textbox, ByRef KeyAscii As Integer, ByRef KeyCode As Integer)
Dim sText As String, iSelStart As Long
Dim sTmp As String

   If KeyCode > 0 And KeyCode <> KEYCODE_DEL Then
      Exit Sub
   End If

   sText = GetTextAfterKeying(ctlTextBox, KeyAscii, KeyCode, iSelStart)
   
   If mInputStyle = eCurrency Or mInputStyle = eCurrency3Degit Or mInputStyle = eNumberHasComma Then
      If (ctlTextBox.SelLength > 0 And Len(ctlTextBox.Text) = ctlTextBox.SelLength) Then
         mNegative = False
      End If
      
      If (KeyCode > 0 And KeyCode = KEYCODE_DEL) Or (KeyAscii > 0 And KeyAscii = KEYASCII_BS) Then
         If Len(ctlTextBox.Text) > 1 And InStr(ctlTextBox.Text, Chr(KEYASCII_NEGATIVE)) > 0 Then
            If Len(sText) = 1 And InStr(sText, Chr(KEYASCII_NEGATIVE)) > 0 Then
               mNegative = False
               sText = ""
            End If
         End If
      End If
   End If
   
   KeyAscii = 0
   KeyCode = 0
   
   Select Case mInputStyle
      Case eInputStyle.eMeter
         If FormatMeterWhileKeying(sText, iSelStart) Then
            ctlTextBox.Text = sText
            ctlTextBox.SelStart = iSelStart
            ctlTextBox.SelLength = 0
         End If
      Case eInputStyle.eCurrency
         If FormatCurrencyWhileKeying(sText, iSelStart, 2) Then
            ctlTextBox.Text = sText
            ctlTextBox.SelStart = iSelStart
            ctlTextBox.SelLength = 0
         End If
      Case eInputStyle.eCurrency3Degit
         If FormatCurrencyWhileKeying(sText, iSelStart, 3) Then
            ctlTextBox.Text = sText
            ctlTextBox.SelStart = iSelStart
            ctlTextBox.SelLength = 0
         End If
      Case eInputStyle.eNumberHasComma
         If FormatCurrencyWhileKeying(sText, iSelStart, 0) Then
            If mNegative Then
               ctlTextBox.MaxLength = Len(Format(mMaxValue, "#,##0")) + 1
            Else
               ctlTextBox.MaxLength = Len(Format(mMaxValue, "#,##0"))
            End If
            ctlTextBox.Text = sText
            ctlTextBox.SelStart = iSelStart
            ctlTextBox.SelLength = 0
         End If
   End Select
End Sub

Private Function FormatMeterWhileKeying(ByRef sText As String, Optional ByRef iSelStart As Long = 0) As Boolean
Const CHAR_SEL_START As String = vbNullChar
Const KEYASCII_SEL_START As Integer = 0
Dim sTmp As String, cChar As String
Dim nLen As Long, iLastZero As Long, iFirstNonZero As Long
Dim i As Long, k As Long

   'Insert special character to represent the TextBox caret position
   sText = Left$(sText, iSelStart) & CHAR_SEL_START & Mid$(sText, iSelStart + 1)
   
   'Remove comma character (,)
   sText = Replace$(sText, ",", "")
   
   nLen = Len(sText)
   If nLen > 1 Then
      'Check the string must be digit all character
      For i = 1 To nLen
         Select Case Asc(Mid$(sText, i, 1))
         Case KEYASCII_NUM0
            iLastZero = i
         Case KEYASCII_NUM1 To KEYASCII_NUM9
            If iFirstNonZero = 0 Then
               iFirstNonZero = i
            End If
         Case KEYASCII_SEL_START
            iSelStart = i
         Case Else
            GoTo VALIDATE_FAILED
         End Select
      Next
      
      'Strip leading zero
      If iLastZero > 0 Then
         If iFirstNonZero > 0 Then
            k = 1
            If iSelStart = 1 Then
               k = 2
            End If
            If iFirstNonZero > k Then
               If iSelStart < iFirstNonZero Then
                  sText = CHAR_SEL_START & Mid$(sText, iFirstNonZero)
               Else
                  sText = Mid$(sText, iFirstNonZero)
               End If
            End If
            nLen = Len(sText)
         Else
            If nLen > 2 Then
               GoTo VALIDATE_FAILED
            End If
         End If
      End If
      
      'Check length
      If nLen > (MAX_METER_LEN) Then
         GoTo VALIDATE_FAILED
      End If
      
      'Format
      sTmp = ""
      k = 0
      For i = nLen To 1 Step -1
         cChar = Mid$(sText, i, 1)
         If cChar = CHAR_SEL_START Then
            sTmp = cChar & sTmp
         Else
            If k >= 3 Then
               sTmp = "," & sTmp
               k = 0
            End If
            sTmp = cChar & sTmp
            k = k + 1
         End If
      Next
      sText = sTmp
      nLen = Len(sText)
   End If
   
   'Find CHAR_SEL_START
   For i = 1 To nLen
      If Asc(Mid$(sText, i, 1)) = KEYASCII_SEL_START Then
         iSelStart = i - 1
         Exit For
      End If
   Next
   
   'Remove CHAR_SEL_START
   sText = Replace$(sText, CHAR_SEL_START, "")
   
   FormatMeterWhileKeying = True
VALIDATE_FAILED:
End Function

Private Function FormatCurrencyWhileKeying(ByRef sText As String, Optional ByRef iSelStart As Long = 0, Optional ByVal maxDigit As Long = 2) As Boolean
Const CHAR_SEL_START As String = vbNullChar
Const KEYASCII_SEL_START As Integer = 0
Dim sTmp As String, cChar As String
Dim nLen As Long, iDecimalPoint As Long, iLastZeroBeforeDecimalPoint As Long, iFirstNonZeroBeforeDecimalPoint As Long
Dim i As Long, k As Long, dbl As Double
Dim blnValidateChar As Boolean

   If Len(sText) > 0 Then
      If Asc(Mid$(sText, 1, 1)) = KEYASCII_NEGATIVE Then
         If mHasNegative Then
            mNegative = True
         Else
            If maxDigit > 0 Then
               mNegative = False
            Else
               mNegative = True
            End If
         End If
      Else
         If Len(sText) <> 1 Then
            mNegative = False
         ElseIf iSelStart = 0 Then
            mNegative = False
         End If
      End If
   Else
      mNegative = False
   End If
   'Insert special character to represent the TextBox caret position
   sText = Left$(sText, iSelStart) & CHAR_SEL_START & Mid$(sText, iSelStart + 1)
   
   'Remove comma character (,)
   sText = Replace$(sText, ",", "")
   sText = Replace$(sText, Chr$(KEYASCII_NEGATIVE), "")
   
   nLen = Len(sText)
   If nLen > 1 Then
      'Check the string must have only valid character (digit and dicimal point)
      blnValidateChar = True
      For i = 1 To nLen
         Select Case Asc(Mid$(sText, i, 1))
         Case KEYASCII_NUM0
            If iDecimalPoint = 0 Then
               iLastZeroBeforeDecimalPoint = i
            End If
         Case KEYASCII_NUM1 To KEYASCII_NUM9
            If iDecimalPoint = 0 Then
               If iFirstNonZeroBeforeDecimalPoint = 0 Then
                  iFirstNonZeroBeforeDecimalPoint = i
               End If
            End If
         Case KEYASCII_DECIMAL_POINT
            If maxDigit > 0 Then
               If iDecimalPoint = 0 Then
                  If iFirstNonZeroBeforeDecimalPoint = 0 Then
                     iFirstNonZeroBeforeDecimalPoint = i
                  End If
                  iDecimalPoint = i
               Else
                  GoTo VALIDATE_FAILED
               End If
            Else
               GoTo VALIDATE_FAILED
            End If
         Case KEYASCII_SEL_START
            iSelStart = i
         Case Else
            GoTo VALIDATE_FAILED
         End Select
      Next
      blnValidateChar = False
      
      'Strip leading zero
      If iLastZeroBeforeDecimalPoint > 0 Then
         If iFirstNonZeroBeforeDecimalPoint > 0 Then
            k = 1
            If iSelStart = 1 Then
               k = 2
            End If
            If iFirstNonZeroBeforeDecimalPoint > k Then
               If iSelStart < iFirstNonZeroBeforeDecimalPoint Then
                  sText = CHAR_SEL_START & Mid$(sText, iFirstNonZeroBeforeDecimalPoint)
               Else
                  sText = Mid$(sText, iFirstNonZeroBeforeDecimalPoint)
               End If
            End If
            'Recalculate Length
            nLen = Len(sText)
            If iDecimalPoint > 0 Then
               iDecimalPoint = InStr(sText, ".")
            End If
         Else
            If iDecimalPoint > 0 Then
               If nLen > 2 Then
                  GoTo VALIDATE_FAILED
               End If
            Else
               If iSelStart < iLastZeroBeforeDecimalPoint Then
                  sText = CHAR_SEL_START & Mid$(sText, iLastZeroBeforeDecimalPoint)
               Else
                  sText = Mid$(sText, iLastZeroBeforeDecimalPoint)
               End If
               'Recalculate Length
               nLen = Len(sText)
            End If
         End If
      End If
      
      If iDecimalPoint > 0 Then
         If iDecimalPoint = 1 Then
            sText = "0" & sText
         Else
            cChar = Mid$(sText, iDecimalPoint - 1, 1)
            If cChar = CHAR_SEL_START Then
               If iDecimalPoint - 2 = 0 Then
                  sText = Mid$(sText, 1, iDecimalPoint - 1) & "0" & Mid$(sText, iDecimalPoint)
               End If
            End If
         End If
         nLen = Len(sText)
         If iDecimalPoint > 0 Then
            iDecimalPoint = InStr(sText, ".")
         End If
      End If
      
      'Check decimal point and value
      sTmp = Replace$(sText, CHAR_SEL_START, "")
      If Len(sTmp) > 0 Then
         k = InStr(sTmp, ".")
         If k > 0 Then
            If Len(Mid$(sTmp, k + 1)) > maxDigit Then
               GoTo VALIDATE_FAILED
            End If
         End If
         dbl = val(sTmp)
         If dbl > mMaxValue Then
            GoTo VALIDATE_FAILED
         End If
         If dbl = 0 Then
            mNegative = False
         End If
      End If
      
      'Format
      sTmp = ""
      If iDecimalPoint > 0 Then
         k = 0
         For i = nLen To 1 Step -1
            cChar = Mid$(sText, i, 1)
            If cChar = CHAR_SEL_START Then
               sTmp = cChar & sTmp
            Else
               If i < iDecimalPoint Then
                  If k >= 3 Then
                     sTmp = "," & sTmp
                     k = 0
                  End If
                  sTmp = cChar & sTmp
                  k = k + 1
               Else
                  sTmp = cChar & sTmp
               End If
            End If
         Next
      Else
         k = 0
         For i = nLen To 1 Step -1
            cChar = Mid$(sText, i, 1)
            If cChar = CHAR_SEL_START Then
               sTmp = cChar & sTmp
            Else
               If k >= 3 Then
                  sTmp = "," & sTmp
                  k = 0
               End If
               sTmp = cChar & sTmp
               k = k + 1
            End If
         Next
      End If
      If mNegative And nLen > 0 Then
         sTmp = Chr$(KEYASCII_NEGATIVE) & sTmp
      End If
      sText = sTmp
      nLen = Len(sText)
   End If
   
   'Find CHAR_SEL_START
   For i = 1 To nLen
      If Asc(Mid$(sText, i, 1)) = KEYASCII_SEL_START Then
         iSelStart = i - 1
         Exit For
      End If
   Next
   
   'Remove CHAR_SEL_START
   sText = Replace$(sText, CHAR_SEL_START, "")
   
   FormatCurrencyWhileKeying = True
   Exit Function
VALIDATE_FAILED:
   If blnValidateChar And nLen > 1 Then
      mNegative = False
   End If
End Function


