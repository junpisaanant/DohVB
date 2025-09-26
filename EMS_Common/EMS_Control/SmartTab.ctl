VERSION 5.00
Begin VB.UserControl SmartTab 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   375
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1455
   ControlContainer=   -1  'True
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   222
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   MaskPicture     =   "SmartTab.ctx":0000
   PropertyPages   =   "SmartTab.ctx":0E42
   ScaleHeight     =   375
   ScaleWidth      =   1455
   ToolboxBitmap   =   "SmartTab.ctx":0E56
   Begin VB.PictureBox cmdTab 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      FillStyle       =   0  'Solid
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Index           =   0
      Left            =   0
      Negotiate       =   -1  'True
      ScaleHeight     =   375
      ScaleWidth      =   1455
      TabIndex        =   0
      Top             =   0
      Width           =   1455
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Height          =   195
         Left            =   120
         TabIndex        =   1
         Top             =   120
         Visible         =   0   'False
         Width           =   60
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   100
      Left            =   1860
      Top             =   60
   End
End
Attribute VB_Name = "SmartTab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

Private Const DEF_BACKCOLOR As Long = &HFFFFFF  '&HD37F53

Private Const TAB_NORMAL_TOP_OFFSET = 3

Private mEnabled_Index As Integer
Private mSelectedIndex As Long
Private Const mInitBorderWidth = 1
Private mActiveIndex As Long
Private mMaxWidth As Long
Private mMaxHeight As Long
Public Enum eMenuStyle
   eHorizental = 0
   eVerticle = 1
End Enum

Private mMenuStyle As eMenuStyle

Private mClick As Boolean
Private mBackColor As OLE_COLOR

Private mDisableBackColor As OLE_COLOR
Private mDisableCaptionColor As OLE_COLOR
Private mCaptionColor As OLE_COLOR
Private mFocusLineColor As OLE_COLOR
Private mFocusLineWidth As Long
Private mCaptionFont As Font
Private mEnabled As Boolean
Private mFocusImage As StdPicture
Private mFocus As Boolean
Private mSelectColor As OLE_COLOR

Private mCollection As Collection
Public mDCCollect As Collection

Event Click(index As Integer)
Private Const MODULE_NAME As String = "SmartTab"

Private mHooked As Collection
Private mFixWidth As Boolean
Private mInitWidth As Long
Private mInitHeight As Long
Private mPrevProc As Long
Private mDraw As Boolean

'
'Public Function ctl(pIndex As Long) As Control
'   Set ctl = cmdTab(pIndex)
'End Function
Public Function hwnd(pIndex As Long) As Long
   hwnd = cmdTab(pIndex).hwnd
End Function

Public Property Get MenuCount() As Long
   MenuCount = cmdTab.Count
End Property

Public Property Get PrevProc() As Long
   PrevProc = mPrevProc
End Property

Public Property Let PrevProc(pValue As Long)
   mPrevProc = pValue
End Property

Public Function MenuName(pIndex As Long) As String
   If pIndex <= (mCollection.Count - 1) Then
      MenuName = mCollection.Item(pIndex + 1)
   End If
End Function

Public Property Let Selected(pIndex As Integer, pValue As Boolean)
   mClick = pValue
   If mSelectedIndex <> pIndex Then
      mSelectedIndex = pIndex
   End If

   RaiseEvent Click(pIndex)
   Refresh_UserControl
End Property

Public Property Get Selected(pIndex As Integer) As Boolean
   
   If mSelectedIndex <> pIndex Then
      Selected = False
   Else
      Selected = True
   End If
End Property

Public Property Set FocusImage(pValue As StdPicture)
   Set mFocusImage = pValue
   PropertyChanged "FocusImage"
   Refresh_UserControl
End Property

Public Property Get FocusLineWidth() As Long
   FocusLineWidth = mFocusLineWidth
End Property

Public Property Let FocusLineWidth(pValue As Long)
   mFocusLineWidth = pValue
   PropertyChanged "FocusLineWidth"
   Refresh_UserControl
End Property

Public Property Get FocusImage() As StdPicture
   Set FocusImage = mFocusImage
End Property

Public Property Let Enabled(pValue As Boolean)
   mEnabled = pValue
   PropertyChanged "Enabled"
   Refresh_UserControl
End Property

Public Property Get Enabled() As Boolean
   Enabled = mEnabled
End Property

Public Property Let BackColor(pValue As OLE_COLOR)
   mBackColor = pValue
   PropertyChanged "BackColor"
   Refresh_UserControl
End Property

Public Property Get BackColor() As OLE_COLOR
   BackColor = mBackColor
End Property

Public Property Set CaptionFont(pValue As Font)
   pValue.Bold = True
   Set mCaptionFont = pValue
   PropertyChanged "CaptionFont"
   Refresh_UserControl
End Property

Public Property Get CaptionFont() As Font
      mCaptionFont.Bold = True
    Set CaptionFont = mCaptionFont
    
End Property

Public Property Let CaptionColor(pValue As OLE_COLOR)
   mCaptionColor = pValue
   PropertyChanged "CaptionColor"
   'Refresh_UserControl
End Property

Public Property Get CaptionColor() As OLE_COLOR
   CaptionColor = mCaptionColor
End Property

Public Property Let DisableBackColor(pValue As OLE_COLOR)
   mDisableBackColor = pValue
   PropertyChanged "DisableBackColor"
   Refresh_UserControl
End Property

Public Property Get DisableBackColor() As OLE_COLOR
   DisableBackColor = mDisableBackColor
End Property

Public Property Let DisableCaptionColor(pValue As OLE_COLOR)
   mDisableCaptionColor = pValue
   PropertyChanged "DisableCaptionColor"
   Refresh_UserControl
End Property

Public Property Get DisableCaptionColor() As OLE_COLOR
   DisableCaptionColor = mDisableCaptionColor
End Property

Public Property Let FocusLineColor(pValue As OLE_COLOR)
   mFocusLineColor = pValue
   PropertyChanged "FocusLineColor"
   Refresh_UserControl
End Property

Public Property Get FocusLineColor() As OLE_COLOR
   FocusLineColor = mFocusLineColor
End Property

Public Property Let SelectColor(pValue As OLE_COLOR)
   mSelectColor = pValue
   PropertyChanged "SelectColor"
   Refresh_UserControl
End Property

Public Property Get SelectColor() As OLE_COLOR
   SelectColor = mSelectColor
End Property

Public Property Let FixWidth(pValue As Boolean)
   mFixWidth = pValue
   PropertyChanged "FixWidth"
   Refresh_UserControl
End Property

Public Property Get FixWidth() As Boolean
   FixWidth = mFixWidth
End Property

Public Property Let MenuStyle(pValue As eMenuStyle)
   mMenuStyle = pValue
   PropertyChanged "MenuStyle"
   Refresh_UserControl
End Property

Public Property Get MenuStyle() As eMenuStyle
   MenuStyle = mMenuStyle
End Property

Public Sub Click_Tab(ByVal index As Integer)
On Error GoTo ErrHandle

Call cmdTab_Click(index)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
End Sub

Private Sub cmdTab_Click(index As Integer)
On Error GoTo ErrHandle
   If mSelectedIndex >= 0 Then
      If mSelectedIndex <> index Then
         Call DrawImageSelect(CInt(mSelectedIndex), False)
         Call DrawImageSelect(index, True)
         mSelectedIndex = index
      End If
      RaiseEvent Click(index)
   Else
      Call DrawImageSelect(index, True)
      mSelectedIndex = index
      RaiseEvent Click(index)
   End If
BEFORE_EXIT:
   Exit Sub
ErrHandle:
End Sub

Private Sub cmdTab_GotFocus(index As Integer)
'   Dim r As RECT
'   Call SetRect(r, 1.5 * mFocusLineWidth / (Screen.TwipsPerPixelX), 1.5 * mFocusLineWidth / Screen.TwipsPerPixelY, (cmdTab(Index).Width - (1.5 * mFocusLineWidth)) / Screen.TwipsPerPixelX, (cmdTab(Index).Height - (1.5 * mFocusLineWidth)) / Screen.TwipsPerPixelY)
'   DrawFocusRect mDCCollect(Index + 1), r
End Sub

Private Sub cmdTab_KeyPress(index As Integer, KeyAscii As Integer)
   If KeyAscii = vbKeyReturn Then
      If mSelectedIndex >= 0 Then
         If mSelectedIndex <> index Then
            Call DrawImageSelect(CInt(mSelectedIndex), False)
            Call DrawImageSelect(index, True)
            mSelectedIndex = index
         End If
      Else
         Call DrawImageSelect(index, True)
         mSelectedIndex = index
      End If
      RaiseEvent Click(index)
   End If
End Sub

Private Sub cmdTab_LostFocus(index As Integer)
   Call DrawImageSelect(index, mSelectedIndex = index)
End Sub

Private Sub Timer1_Timer()
   If mDraw Then Exit Sub
   mDraw = True
   Call DrawImage
   mDraw = False
End Sub

Private Sub UserControl_Initialize()

   mSelectedIndex = -1
   Set mHooked = New Collection
   Set mCollection = New Collection
   Set mDCCollect = New Collection
   Set mCaptionFont = Font
   mCaptionFont.Bold = True
   
   Label1.AutoSize = True
End Sub

Private Sub UserControl_InitProperties()
   
   mEnabled = True
   mBackColor = DEF_BACKCOLOR
   mDisableBackColor = 15851725
   mDisableCaptionColor = &H404040
   mCaptionColor = vbBlack
   mFocusLineWidth = 50
   mCaptionColor = &H404040
   mDisableCaptionColor = &HE0E0E0
   mSelectColor = vbBlack
   
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
   mBackColor = DEF_BACKCOLOR
   mDisableBackColor = 15851725
   mDisableCaptionColor = &H404040
   mCaptionColor = vbBlack
   mFocusLineWidth = 50
   mCaptionColor = &H404040
   mDisableCaptionColor = &HE0E0E0
   mSelectColor = vbBlack
   mCaptionFont.Bold = True
      
   Set mCaptionFont = PropBag.ReadProperty("CaptionFont", Label1.Font)
   mEnabled = PropBag.ReadProperty("Enabled", True)
   Set mFocusImage = PropBag.ReadProperty("FocusImage", Nothing)
   mFixWidth = PropBag.ReadProperty("FixWidth", False)
   mMenuStyle = PropBag.ReadProperty("MenuStyle", eHorizental)

   Call Refresh_UserControl
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   mCaptionFont.Bold = True
   Call PropBag.WriteProperty("CaptionColor", mCaptionColor)
   Call PropBag.WriteProperty("BackColor", mBackColor, DEF_BACKCOLOR)
   Call PropBag.WriteProperty("SelectColor", mSelectColor, vbBlack)
   Call PropBag.WriteProperty("CaptionFont", mCaptionFont)
   Call PropBag.WriteProperty("DisableCaptionColor", mDisableCaptionColor, &H404040)
   Call PropBag.WriteProperty("DisableBackColor", mDisableBackColor, 15851725)
   Call PropBag.WriteProperty("FocusLineColor", mFocusLineColor, 15851725)
   Call PropBag.WriteProperty("FocusLineWidth", mFocusLineWidth, 50)
   Call PropBag.WriteProperty("FocusImage", mFocusImage, Nothing)
   Call PropBag.WriteProperty("MenuStyle", mMenuStyle)
   Call PropBag.WriteProperty("FixWidth", mFixWidth)
   Call PropBag.WriteProperty("Enabled", mEnabled, True)
   Refresh_UserControl
End Sub

Public Sub DrawImageHook(Optional pNotall As Boolean = False)
'   #If DEBUG_MODE Then
'      Exit Sub
'   #End If
   Dim i As Integer
   Dim wParam As Long
   Dim lParam As Long
   If pNotall Then
      If gCurHwnd > 0 Then
         For i = 0 To cmdTab.Count - 1
            If gCurHwnd Then
               gCurHwnd = cmdTab(i).hwnd
               If i = mSelectedIndex Then
                  Call DrawImageSelect(i, True)
               Else
                  Call DrawImageSelect(i, False)
               End If
            End If
         Next i
      End If
   Else
      For i = 0 To cmdTab.Count - 1
         If Not mCollection Is Nothing Then
            If mCollection.Count > 0 Then
               If i = mSelectedIndex Then
                  Call DrawImageSelect(i, True)
               Else
                  Call DrawImageSelect(i, False)
               End If
            End If
         End If
      Next i
   End If
End Sub

Public Sub DrawImage()
On Error GoTo ErrHandle
'   #If DEBUG_MODE Then
'      Exit Sub
'   #End If
   Dim i As Integer
   Dim ControlLenght As Long
   Dim pBitmap As IPictureDisp
   Dim pTmpWidth As Long
   Dim pWidth As Long
   Dim pPicDC As Long
   Dim pTmpDC As Long
   Dim pHeight As Long
   Dim currentX As Long
   Dim currentY As Long
   Dim wParam As Long
   Dim lParam As Long
   Dim oldProc As Long
   
   For i = 0 To cmdTab.Count - 1
      If Not mCollection Is Nothing Then
         If mCollection.Count > 0 Then
            If i = mSelectedIndex Then
               Call DrawImageSelect(i, True)
            Else
               Call DrawImageSelect(i, False)
            End If
            If gRuntime Then
               If (i + 1) > mHooked.Count Then
                  Call mHooked.Add(True)
                  If gRuntime Then
                     modSkin.control = Me
                     mPrevProc = SetWindowLong(cmdTab(i).hwnd, GWL_WNDPROC, AddressOf TabWindowProc)
                  End If
               End If
            End If
         End If
      End If
   Next i
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Resume
End Sub

Public Sub DrawImageSelect(pIndex As Integer, pSelect As Boolean)
'   #If DEBUG_MODE Then
'      Exit Sub
'   #End If
On Error GoTo ErrHandle
   Dim i As Integer
   Dim ControlLenght As Long
   Dim pBitmap As IPictureDisp
   Dim pPicDC As Long
   Dim pWidth As Long
   
   Dim pTmpWidth As Long
   Dim pTmpDC As Long
   
   Dim pHeight As Long
   Dim currentX As Long
   Dim currentY As Long
   
   
   Dim SkinDC As Long
   Dim pCompatBmp As Long
   
   Dim pColor As OLE_COLOR
   
   Dim pW1 As Long
   Dim pH1 As Long
   
   Dim BodyWidth As Long
   Dim BodyHeight As Long
   i = pIndex
   SkinDC = CreateCompatibleDC(mDCCollect.Item(i + 1))
   pCompatBmp = CreateCompatibleBitmap(mDCCollect.Item(i + 1), cmdTab(pIndex).Width / Screen.TwipsPerPixelX, cmdTab(pIndex).Height / Screen.TwipsPerPixelY)
   DeleteObject SelectObject(SkinDC, pCompatBmp)
   
   If mMenuStyle = eHorizental Then
      If pSelect Then
         currentY = 0
         
         Set pBitmap = LoadResPicture("TLCN", vbResBitmap)
         
         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
         
         currentX = pWidth
         
         pW1 = pWidth
         pH1 = pHeight
         
         BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
         Do While currentX <= BodyWidth
            Set pBitmap = LoadResPicture("TMN", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
            
            currentX = currentX + pWidth
         Loop
            
         Set pBitmap = LoadResPicture("TRCN", vbResBitmap)
         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
         
         currentX = pWidth
         currentY = pHeight
         
         BodyHeight = (cmdTab(i).Height / Screen.TwipsPerPixelY)
         Do While currentY <= BodyHeight
            Set pBitmap = LoadResPicture("MLN", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
            currentX = pWidth
            pW1 = pWidth
            
            BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
            Do While currentX <= BodyWidth
               Set pBitmap = LoadResPicture("MMN", vbResBitmap)
               pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
               Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
               currentX = currentX + pWidth
            Loop

            Set pBitmap = LoadResPicture("MRN", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
            currentX = pWidth

            currentY = currentY + pHeight
         Loop
         
      Else
         currentY = TAB_NORMAL_TOP_OFFSET
         BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX)
         Call modSkin.FillRectColor(SkinDC, mBackColor, 0, 0, BodyWidth, currentY)
         
         Set pBitmap = LoadResPicture("TLC", vbResBitmap)
         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
         currentX = pWidth
         
         pW1 = pWidth
         pH1 = pHeight
         
         BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
         Do While currentX <= BodyWidth
            Set pBitmap = LoadResPicture("TM", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
            
            currentX = currentX + pWidth
         Loop
            
         Set pBitmap = LoadResPicture("TRC", vbResBitmap)
         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
         
         currentX = pWidth
         currentY = pHeight
         
         BodyHeight = (cmdTab(i).Height / Screen.TwipsPerPixelY)
         Do While currentY <= BodyHeight
            Set pBitmap = LoadResPicture("ML", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
            currentX = pWidth
            pW1 = pWidth
            
            BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
            Do While currentX <= BodyWidth
               Set pBitmap = LoadResPicture("MM", vbResBitmap)
               pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
               Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
               currentX = currentX + pWidth
            Loop

            Set pBitmap = LoadResPicture("MR", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
            currentX = pWidth

            currentY = currentY + pHeight
         Loop
         
      End If
      
      Call modSkin.DrawPicture(mDCCollect.Item(i + 1), SkinDC, 0, 0, cmdTab(i).Width, cmdTab(i).Height)
      mCaptionFont.Bold = True
      If pSelect Then
         pColor = mSelectColor
         Call DrawTxt(mDCCollect.Item(i + 1), cmdTab(i).Width \ Screen.TwipsPerPixelX, cmdTab(i).Height / Screen.TwipsPerPixelY, mCollection(i + 1), mCaptionFont, pColor, vbCenter)
      Else
         pColor = mCaptionColor
         Call DrawTxt(mDCCollect.Item(i + 1), cmdTab(i).Width \ Screen.TwipsPerPixelX, cmdTab(i).Height / Screen.TwipsPerPixelY + 2 * TAB_NORMAL_TOP_OFFSET, mCollection(i + 1), mCaptionFont, pColor, vbCenter)
      End If
      
   Else
      If pSelect Then
         currentY = 0
         
         Set pBitmap = LoadResPicture("TLCN", vbResBitmap)
         
         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
         
         currentX = pWidth
         pW1 = pWidth
         pH1 = pHeight
         
         BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
         Do While currentX <= BodyWidth
            Set pBitmap = LoadResPicture("TMN", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
            
            currentX = currentX + pWidth
         Loop
            
         Set pBitmap = LoadResPicture("TRCN", vbResBitmap)
         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
         
         currentX = pWidth
         currentY = pHeight
         
         BodyHeight = (cmdTab(i).Height / Screen.TwipsPerPixelY) - pH1
         Do While currentY <= BodyHeight
            Set pBitmap = LoadResPicture("MLN", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
            currentX = pWidth
            pW1 = pWidth
            
            BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
            Do While currentX <= BodyWidth
               Set pBitmap = LoadResPicture("MMN", vbResBitmap)
               pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
               Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
               currentX = currentX + pWidth
            Loop
            
            Set pBitmap = LoadResPicture("MRN", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
            currentX = pWidth
            
            currentY = currentY + pHeight
         Loop
         
         Set pBitmap = LoadResPicture("BLCN", vbResBitmap)

         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, 0, BodyHeight, pWidth, pHeight)

         currentX = pWidth
         BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
         Do While currentX <= BodyWidth
            Set pBitmap = LoadResPicture("BMN", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, BodyHeight, pWidth, pHeight)

            currentX = currentX + pWidth
         Loop
         
         Set pBitmap = LoadResPicture("BRCN", vbResBitmap)

         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, BodyHeight, pWidth, pHeight)
         
      Else
         
         currentY = TAB_NORMAL_TOP_OFFSET
         BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX)
         Call modSkin.FillRectColor(SkinDC, mBackColor, 0, 0, BodyWidth, currentY)
         
         Set pBitmap = LoadResPicture("TLC", vbResBitmap)
         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
         
         currentX = pWidth
         pW1 = pWidth
         pH1 = pHeight
         
         BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
         Do While currentX <= BodyWidth
            Set pBitmap = LoadResPicture("TM", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
            
            currentX = currentX + pWidth
         Loop
            
         Set pBitmap = LoadResPicture("TRC", vbResBitmap)
         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
         
         currentX = pWidth
         currentY = pHeight
         
         BodyHeight = (cmdTab(i).Height / Screen.TwipsPerPixelY) - pH1
         Do While currentY <= BodyHeight
            Set pBitmap = LoadResPicture("ML", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, 0, currentY, pWidth, pHeight)
            currentX = pWidth
            pW1 = pWidth
            
            BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
            Do While currentX <= BodyWidth
               Set pBitmap = LoadResPicture("MM", vbResBitmap)
               pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
               Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, currentY, pWidth, pHeight)
               currentX = currentX + pWidth
            Loop
            
            Set pBitmap = LoadResPicture("MR", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, currentY, pWidth, pHeight)
            currentX = pWidth
            
            currentY = currentY + pHeight
         Loop
         
         Set pBitmap = LoadResPicture("BLC", vbResBitmap)

         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, 0, BodyHeight, pWidth, pHeight)

         currentX = pWidth
         BodyWidth = (cmdTab(i).Width / Screen.TwipsPerPixelX) - pW1
         Do While currentX <= BodyWidth
            Set pBitmap = LoadResPicture("BM", vbResBitmap)
            pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
            Call modSkin.DrawPicture(SkinDC, pPicDC, currentX, BodyHeight, pWidth, pHeight)

            currentX = currentX + pWidth
         Loop
         
         Set pBitmap = LoadResPicture("BRC", vbResBitmap)

         pPicDC = modSkin.LoadPicture(mDCCollect.Item(i + 1), pBitmap, pWidth, pHeight)
         Call modSkin.DrawPicture(SkinDC, pPicDC, BodyWidth, BodyHeight, pWidth, pHeight)
      End If
      Call modSkin.DrawPicture(mDCCollect.Item(i + 1), SkinDC, 0, 0, cmdTab(i).Width, cmdTab(i).Height)
      mCaptionFont.Bold = True
      If pSelect Then
         pColor = mSelectColor
         Call DrawTxt(mDCCollect.Item(i + 1), cmdTab(i).Width / Screen.TwipsPerPixelX, cmdTab(i).Height / Screen.TwipsPerPixelY, mCollection(i + 1), mCaptionFont, pColor, vbLeftJustify, mMenuStyle = eVerticle)
      Else
         pColor = mCaptionColor
         Call DrawTxt(mDCCollect.Item(i + 1), cmdTab(i).Width / Screen.TwipsPerPixelX, cmdTab(i).Height / Screen.TwipsPerPixelY + 2 * TAB_NORMAL_TOP_OFFSET, mCollection(i + 1), mCaptionFont, pColor, vbLeftJustify, mMenuStyle = eVerticle)
      End If
      
   End If
   If Not pBitmap Is Nothing Then
      DeleteObject pBitmap
   End If
   DeleteObject pCompatBmp
   DeleteDC SkinDC
    
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Resume
End Sub

Private Sub UserControl_Resize()
   mInitWidth = UserControl.Width
   mInitHeight = UserControl.Height
End Sub

Private Sub UserControl_Terminate()
   Dim i As Long
   For i = 1 To cmdTab.Count
      Call SetWindowLong(cmdTab(i - 1).hwnd, GWL_WNDPROC, mPrevProc)
   Next
   If Not mHooked Is Nothing Then Set mHooked = Nothing
   If Not mDCCollect Is Nothing Then Set mDCCollect = Nothing
   If Not mCollection Is Nothing Then Set mCollection = Nothing
End Sub

Public Sub UsrTabTerminate_EX()
   Dim i As Long
   For i = 1 To cmdTab.Count
      Call SetWindowLong(cmdTab(i - 1).hwnd, GWL_WNDPROC, mPrevProc)
   Next
   If Not mHooked Is Nothing Then Set mHooked = Nothing
   If Not mDCCollect Is Nothing Then Set mDCCollect = Nothing
   If Not mCollection Is Nothing Then Set mCollection = Nothing
End Sub

Public Sub AddMenu(pName As String)
On Error GoTo ErrHandle
   Dim index As Long
   Dim ctl As control
   
   Call mCollection.Add(pName)
   
   mCaptionFont.Bold = True
   Set Label1.Font = mCaptionFont
   
   If mCollection.Count > 1 Then
      index = cmdTab.Count
      Load cmdTab(index)
      If mMenuStyle = eHorizental Then
         cmdTab(index).Left = cmdTab(index - 1).Left + cmdTab(index - 1).Width + FocusLineWidth
      Else
         cmdTab(index).Left = cmdTab(index - 1).Left
      End If
   Else
      index = 0
   End If
   
   Set cmdTab(index).Font = mCaptionFont
   Label1.AutoSize = False
   Label1.Caption = pName
   Label1.AutoSize = True

   If FixWidth Then
      cmdTab(index).Width = mInitWidth
      cmdTab(index).Height = mInitHeight
      mMaxWidth = mInitWidth
      mMaxHeight = mInitHeight
      GoTo ADD_COLLECTION
   Else
      If Label1.Width < 1000 Then
         Label1.Width = 1000
      End If
      
      cmdTab(index).Width = Label1.Width + (3 * FocusLineWidth)
      
   End If
   If mMenuStyle = eVerticle Then
      cmdTab(index).Height = Label1.Height + (2 * FocusLineWidth)
      If mMaxWidth < cmdTab(index).Width Then
         mMaxWidth = cmdTab(index).Width
      End If
      If mMaxHeight < cmdTab(index).Height Then
         mMaxHeight = cmdTab(index).Height
      End If
   End If
ADD_COLLECTION:
   Call mDCCollect.Add(GetDC(cmdTab(index).hwnd))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
End Sub

'Public Sub LockTab(pIndex As Integer)
'On Error GoTo ErrHandle
'
'   If pIndex >= 0 And pIndex <= cmdTab.UBound Then
'      cmdTab(pIndex).Enabled = False
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "LockTab")
'   err.Raise gErrhandler.LastErrNo, "LockTab", gErrhandler.LastErrMsg
'End Sub
'
'Public Sub UnLockTab(pIndex As Integer)
'On Error GoTo ErrHandle
'
'   If pIndex >= 0 And pIndex <= cmdTab.UBound Then
'      cmdTab(pIndex).Enabled = True
'   End If
'
'BEFORE_EXIT:
'   Exit Sub
'ErrHandle:
'   Call gErrhandler.LogError(MODULE_NAME, "UnLockTab")
'   err.Raise gErrhandler.LastErrNo, "UnLockTab", gErrhandler.LastErrMsg
'End Sub


Public Sub ShowMenu()
   Dim i As Long
   Dim ControlLenght As Long
   Dim pBitmap As IPictureDisp
   Dim pPicDC As Long
   Dim pWidth As Long
   Dim pHeight As Long
   Dim currentX As Long
   Dim currentY As Long
   mCaptionFont.Bold = True
   If mMenuStyle = eHorizental Then
      For i = 0 To cmdTab.Count - 1
         ControlLenght = ControlLenght + cmdTab(i).Width + mFocusLineWidth
         cmdTab(i).Visible = True
      Next i
      UserControl.Width = ControlLenght
   Else
      For i = 0 To cmdTab.Count - 1
         cmdTab(i).Width = mMaxWidth
         cmdTab(i).Height = mMaxHeight + (2 * mFocusLineWidth)

         If i > 0 Then
            cmdTab(i).Top = cmdTab(i - 1).Top + cmdTab(0).Height + (2 * mFocusLineWidth)
         Else
            cmdTab(i).Top = 0
         End If
         cmdTab(i).Left = 0
         cmdTab(i).Visible = True
      Next i
      UserControl.Width = mMaxWidth
      UserControl.Height = cmdTab(cmdTab.Count - 1).Top + cmdTab(cmdTab.Count - 1).Height
   End If
End Sub

Private Sub Refresh_UserControl()
   UserControl.Enabled = mEnabled
End Sub
