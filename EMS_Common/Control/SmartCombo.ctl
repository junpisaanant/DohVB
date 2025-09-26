VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.UserControl SmartCombo 
   BackColor       =   &H00FFFFFF&
   BackStyle       =   0  'Transparent
   ClientHeight    =   5505
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4530
   ClipBehavior    =   0  'None
   ClipControls    =   0   'False
   HasDC           =   0   'False
   PaletteMode     =   4  'None
   ScaleHeight     =   5505
   ScaleWidth      =   4530
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "q"
      BeginProperty Font 
         Name            =   "Wingdings"
         Size            =   8.25
         Charset         =   2
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   4200
      TabIndex        =   3
      Top             =   0
      Width           =   285
   End
   Begin EMS.SmartTextBox Text1 
      Height          =   315
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   4185
      _ExtentX        =   7382
      _ExtentY        =   556
      BorderStyle     =   0
      BorderColor     =   13860691
      DisableForeColor=   16777215
      MaxValue        =   0
      MaxLength       =   0
      ScrollBars      =   0
      TabOnEnter      =   0   'False
      Text            =   ""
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
   Begin GridEX20.GridEX GridEX1 
      Height          =   2535
      Left            =   0
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   420
      Width           =   4485
      _ExtentX        =   7911
      _ExtentY        =   4471
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      TabKeyBehavior  =   1
      ColumnAutoResize=   -1  'True
      MethodHoldFields=   -1  'True
      SelectionStyle  =   1
      AllowColumnDrag =   0   'False
      AllowEdit       =   0   'False
      BorderStyle     =   3
      GroupByBoxVisible=   0   'False
      ColumnHeaders   =   0   'False
      DataMode        =   99
      GridLines       =   0
      ColumnHeaderHeight=   285
      FrozenColumns   =   1
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   1
      Column(1)       =   "SmartCombo.ctx":0000
      FormatStylesCount=   6
      FormatStyle(1)  =   "SmartCombo.ctx":00EC
      FormatStyle(2)  =   "SmartCombo.ctx":0248
      FormatStyle(3)  =   "SmartCombo.ctx":02F8
      FormatStyle(4)  =   "SmartCombo.ctx":03AC
      FormatStyle(5)  =   "SmartCombo.ctx":0484
      FormatStyle(6)  =   "SmartCombo.ctx":053C
      ImageCount      =   0
      PrinterProperties=   "SmartCombo.ctx":061C
   End
   Begin VB.TextBox testtext 
      Height          =   645
      Left            =   90
      TabIndex        =   0
      TabStop         =   0   'False
      Text            =   "Text2"
      Top             =   4680
      Visible         =   0   'False
      Width           =   3615
   End
End
Attribute VB_Name = "SmartCombo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit
Private Const mInitBorderWidth = 1

Private mBorderWidth As Long
Private mBorderStyle As eBorderStyle
Private mBorderColor As OLE_COLOR
Private mBackColor As OLE_COLOR
Private mBorderImage As StdPicture
Private mEnabled As Boolean
Private mDisableBackColor As OLE_COLOR
Private mDisableForeColor As OLE_COLOR
Private mMaxLength As Long
Private mText As String
Private mTabOnEnter As Boolean
Private mForeColor As OLE_COLOR

Private mComboIndex As Long
Private PressBrowse As Boolean
Private mSetFromListIndex As Boolean

Private mSetFromBrowseClick As Boolean
Private mInitHeight As Single
Private mGrdEx As CGridEX
Private mGrdA As CgrdArray
Event Click()
Private Const MODULE_NAME As String = "SmartCombo"
Private mLock As clsLockUI
Private mLastKey As Long

Public Sub AddItem(pItem As String, Optional pDataValue As String)
   Dim pData(1) As String
   pData(0) = pItem
   pData(1) = pDataValue
   Call mGrdA.Add(pData())
   mComboIndex = mComboIndex + 1
   mGrdEx.Rebind
End Sub

Public Function List(pIndex As Long) As String
   List = mGrdA.data(pIndex + 1, 0)
End Function

Public Property Get ListCount() As Long
   ListCount = mGrdA.ItemCount
End Property

Public Property Let listindex(pList As Long)
   mComboIndex = pList
   Refresh_UserControl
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

Public Property Let maxLength(pValue As Long)
   mMaxLength = pValue
   PropertyChanged "MaxLength"
   Refresh_UserControl
End Property

Public Property Get maxLength() As Long
   maxLength = mMaxLength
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
   Set Text1.TextFont = pValue
   Set GridEX1.Font = pValue
   PropertyChanged "TextFont"
   Refresh_UserControl
End Property

Public Property Get TextFont() As Font
   Set TextFont = GridEX1.Font
End Property

Private Sub cmdBrowse_LostFocus()
   PressBrowse = False
   UserControl.Height = mInitHeight
   GridEX1.Visible = False
End Sub

Private Sub cmdBrowse_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
   mSetFromBrowseClick = True
   testtext.Font = Text1.TextFont
   If Not PressBrowse Then
      If Not GridEX1.Visible Then
         mSetFromListIndex = True
         PressBrowse = True
         If mComboIndex >= 0 Then
            Call mGrdEx.PromptForEdit(mComboIndex + 1)
         End If
         testtext.Text = "µÙé"
         If mGrdA.ItemCount > 4 Then
            GridEX1.Height = GridEX1.RowHeight * 4
         Else
            GridEX1.Height = GridEX1.RowHeight * mGrdA.ItemCount
         End If
         UserControl.Height = mInitHeight + GridEX1.Height
         GridEX1.Visible = True
         mSetFromListIndex = False
      End If
   Else
      PressBrowse = False
      UserControl.Height = mInitHeight
      GridEX1.Visible = False
      If Text1.Enabled Then
         Text1.SetFocus
      End If
   End If
   mSetFromBrowseClick = False
End Sub

Private Sub GridEX1_Click()
   If Not mSetFromListIndex Then
      If PressBrowse Then
         PressBrowse = False
         mComboIndex = GridEX1.row - 1
         Text1.Text = mGrdA.data(mComboIndex + 1, 0)
         GridEX1.Visible = False
         RaiseEvent Click
      Else
         mComboIndex = GridEX1.row - 1
         Text1.Text = mGrdA.data(GridEX1.row, 0)
      End If
   End If
End Sub

Private Sub GridEX1_LostFocus()
   GridEX1.Visible = False
End Sub

Private Sub GridEX1_MouseMove(Button As Integer, Shift As Integer, x As Single, Y As Single)
   If GridEX1.HitTest(x, Y) = jgexHTCell Then
      Call GridEX1.MoveToRowIndex(GridEX1.RowFromPoint(x, Y))
      GridEX1.HideSelection = jgexHighLightNormal
   End If
End Sub

Private Sub Text1_Click()
   PressBrowse = False
   GridEX1.Visible = False
   RaiseEvent Click
End Sub

Private Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   Dim i As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If
   If KeyCode = vbKeyUp Or KeyCode = vbKeyDown Then
      If mLastKey <> vbKeyDown And mLastKey <> vbKeyUp Then
         For i = 0 To mGrdA.ItemCount - 1
            If InStr(1, mGrdA.data(i + 1, 0), Text1.Text) = 1 Then
               mComboIndex = i
               Text1.Text = mGrdA.data(mComboIndex + 1, 0)
               Text1.SelStart = 0
               Text1.SelLenth = 0
               GoTo BEFORE_EXIT
            End If
         Next i
      End If
      If KeyCode = vbKeyUp Then
         mComboIndex = mComboIndex - 1
      ElseIf KeyCode = vbKeyDown Then
         mComboIndex = mComboIndex + 1
      End If
      If mComboIndex < 0 Then
         mComboIndex = 0
      ElseIf mComboIndex > mGrdA.ItemCount - 1 Then
         mComboIndex = GridEX1.ItemCount - 1
      End If
      Text1.Text = mGrdA.data(mComboIndex + 1, 0)
      Text1.SelStart = 0
      Text1.SelLenth = 0
   End If
BEFORE_EXIT:
   mLastKey = KeyCode
   RaiseEvent Click
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Text1_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub UserControl_ExitFocus()
   PressBrowse = False
   UserControl.Height = mInitHeight
   GridEX1.Visible = False
End Sub

Private Sub UserControl_Initialize()
   Set mGrdEx = New CGridEX
   Set mGrdA = New CgrdArray
   Set mLock = New clsLockUI
   Call mGrdA.init(2)
   Call mGrdEx.InitObject(GridEX1, mGrdA)
   mComboIndex = 0
   PressBrowse = False
End Sub

Private Sub UserControl_InitProperties()
   mBorderWidth = mInitBorderWidth
   mBorderStyle = eNone
   mBorderColor = vbBlack
   mBackColor = vbWhite
   mEnabled = True
   mDisableBackColor = &HE0E0E0
   mDisableForeColor = &H404040
   mTabOnEnter = False
   mForeColor = vbBlack
End Sub

Private Sub UserControl_LostFocus()
   PressBrowse = False
   UserControl.Height = mInitHeight
   GridEX1.Visible = False
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)

   If x < 0 Or Y < 0 Then
      PressBrowse = False
      GridEX1.Visible = False
   End If
   Call Refresh_UserControl
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
   mBackColor = PropBag.ReadProperty("BackColor", vbWhite)
   mBorderWidth = PropBag.ReadProperty("BorderWidth", mInitBorderWidth)
   mBorderStyle = PropBag.ReadProperty("BorderStyle", eNone)
   mBorderColor = PropBag.ReadProperty("BorderColor", vbBlack)
   mDisableBackColor = PropBag.ReadProperty("DisableBackColor", &HE0E0E0)
   mDisableForeColor = PropBag.ReadProperty("DisableForeColor", &H404040)
   mEnabled = PropBag.ReadProperty("Enabled", True)
   mMaxLength = PropBag.ReadProperty("MaxLength", 255)
   mTabOnEnter = PropBag.ReadProperty("TabOnEnter", False)
   mText = PropBag.ReadProperty("Text", "")
   Set mBorderImage = PropBag.ReadProperty("BorderImage", Nothing)
   mForeColor = PropBag.ReadProperty("ForeColor", vbBlack)
   Set Text1.TextFont = PropBag.ReadProperty("TextFont", vbWindowText)
   Set GridEX1.Font = PropBag.ReadProperty("TextFont", vbWindowText)
   Call Refresh_UserControl
End Sub

Private Sub UserControl_Terminate()
   Set mGrdEx = Nothing
   Set mGrdA = Nothing
   Set mLock = Nothing
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
   Call PropBag.WriteProperty("BackColor", mBackColor, vbWhite)
   Call PropBag.WriteProperty("BorderWidth", mBorderWidth, mInitBorderWidth)
   Call PropBag.WriteProperty("BorderStyle", mBorderStyle)
   Call PropBag.WriteProperty("BorderColor", mBorderColor)
   Call PropBag.WriteProperty("BorderImage", mBorderImage)
   Call PropBag.WriteProperty("DisableBackColor", mDisableBackColor, &HE0E0E0)
   Call PropBag.WriteProperty("DisableForeColor", mDisableForeColor, &H404040)
   Call PropBag.WriteProperty("Enabled", mEnabled, True)
   Call PropBag.WriteProperty("MaxLength", Text1.maxLength, 255)
   Call PropBag.WriteProperty("TabOnEnter", mTabOnEnter)
   Call PropBag.WriteProperty("Text", Text1.Text, "")
   Call PropBag.WriteProperty("ForeColor", mForeColor, vbBlack)
   Call PropBag.WriteProperty("TextFont", Text1.TextFont, vbWindowText)
   Refresh_UserControl
End Sub

Private Sub Refresh_UserControl()
   If Not mSetFromBrowseClick Then
      GridEX1.RowHeight = Text1.Height
      GridEX1.Columns(1).Width = UserControl.Width
      mInitHeight = UserControl.Height
   End If
   If PressBrowse Then
      GridEX1.Move 0, Text1.Top + Text1.Height, UserControl.Width
      GridEX1.Visible = True
   Else
      GridEX1.Visible = False
   End If
   Text1.BorderStyle = mBorderStyle
   Text1.BorderColor = mBorderColor
   Set Text1.BorderImage = mBorderImage
   Text1.Enabled = mEnabled
   If Text1.Enabled Then
      Text1.ForeColor = mForeColor
      Text1.BackColor = mBackColor
      If Not PressBrowse Then
         Text1.Move 0, 0, (UserControl.Width - cmdBrowse.Width), UserControl.Height
         cmdBrowse.Move (Text1.Left + Text1.Width), Text1.Top, cmdBrowse.Width, UserControl.Height
      End If
      cmdBrowse.Visible = True
   Else
      Text1.ForeColor = mDisableForeColor
      Text1.BackColor = mDisableBackColor
      
      Text1.Move 0, 0, UserControl.Width, UserControl.Height
      cmdBrowse.Visible = False
   End If
   If mComboIndex > 0 Then
      Text1.Text = mGrdA.data(mComboIndex + 1, 0)
   End If
End Sub

Private Sub UserControl_Resize()
   Call Refresh_UserControl
End Sub
