VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmEMSS393 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   6900
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   ScaleHeight     =   6900
   ScaleWidth      =   11655
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "นำลงไฟล์"
      Height          =   300
      Left            =   1260
      TabIndex        =   24
      Top             =   6600
      Width           =   1100
   End
   Begin VB.CommandButton Command1 
      Caption         =   "พิมพ์"
      Height          =   300
      Left            =   120
      TabIndex        =   23
      Top             =   6600
      Width           =   1100
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1395
      Left            =   60
      TabIndex        =   2
      Top             =   0
      Width           =   11535
      Begin VB.CommandButton cmdClear 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   9960
         TabIndex        =   4
         Top             =   600
         Width           =   1215
      End
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   9960
         TabIndex        =   3
         Top             =   240
         Width           =   1215
      End
      Begin VB.Frame fraCondition 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "Frame2"
         Height          =   1215
         Left            =   1020
         TabIndex        =   5
         Top             =   120
         Width           =   8715
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   5100
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   120
            Width           =   300
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   7080
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   120
            Width           =   300
         End
         Begin VB.CommandButton cmdMachineID 
            Caption         =   "..."
            Height          =   300
            Left            =   2940
            TabIndex        =   14
            Top             =   120
            Width           =   300
         End
         Begin VB.CommandButton cmdOrgTo 
            Caption         =   "..."
            Height          =   300
            Left            =   2100
            TabIndex        =   7
            Top             =   840
            Width           =   300
         End
         Begin VB.CommandButton cmdOrgFr 
            Caption         =   "..."
            Height          =   300
            Left            =   2100
            TabIndex        =   6
            Top             =   480
            Width           =   300
         End
         Begin EMS.SmartTextBox txtOilID 
            Height          =   315
            Left            =   1680
            TabIndex        =   8
            Top             =   840
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox SmartTextBox46 
            Height          =   315
            Left            =   2460
            TabIndex        =   9
            Top             =   840
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin EMS.SmartTextBox SmartTextBox3 
            Height          =   315
            Left            =   1680
            TabIndex        =   10
            Top             =   480
            Width           =   375
            _ExtentX        =   661
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   5
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
            ForeColor       =   -2147483630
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
         Begin EMS.SmartTextBox SmartTextBox4 
            Height          =   315
            Left            =   2460
            TabIndex        =   11
            Top             =   480
            Width           =   2655
            _ExtentX        =   4683
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   14936298
            DisableForeColor=   0
            Enabled         =   0   'False
            MaxValue        =   0
            MaxLength       =   0
            ScrollBars      =   0
            TabOnEnter      =   0   'False
            Text            =   ""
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
         Begin MSMask.MaskEdBox mskMachineID 
            Height          =   300
            Left            =   1680
            TabIndex        =   15
            Top             =   120
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   3840
            TabIndex        =   19
            Top             =   120
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   1
            Left            =   5820
            TabIndex        =   20
            Top             =   120
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่"
            Height          =   255
            Index           =   0
            Left            =   3360
            TabIndex        =   22
            Top             =   120
            Width           =   435
         End
         Begin VB.Label lblDate 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ถึง"
            Height          =   255
            Index           =   1
            Left            =   5520
            TabIndex        =   21
            Top             =   120
            Width           =   255
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   0
            TabIndex        =   16
            Top             =   120
            Width           =   1635
         End
         Begin VB.Label lblOilID 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลผู้รับ"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   60
            TabIndex        =   13
            Top             =   840
            Width           =   1575
         End
         Begin VB.Label Label2 
            Alignment       =   1  'Right Justify
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ศูนย์เครื่องจักรกลผู้โอน"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   0
            TabIndex        =   12
            Top             =   480
            Width           =   1635
         End
      End
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   300
      Left            =   10440
      TabIndex        =   1
      Top             =   6600
      Width           =   1100
   End
   Begin GridEX20.GridEX GridEX1 
      Height          =   5055
      Left            =   120
      TabIndex        =   0
      Top             =   1440
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   8916
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      MethodHoldFields=   -1  'True
      ForeColorInfoText=   255
      BackColorInfoText=   15649962
      GroupByBoxInfoText=   "ลากหัวคอลัมน์มาวางที่นี่ เพื่อจัดแสดงข้อมูลเป็นกลุ่ม"
      GroupByBoxVisible=   0   'False
      BackColorGBBox  =   15649962
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   8
      Column(1)       =   "frmEMSS393.frx":0000
      Column(2)       =   "frmEMSS393.frx":0128
      Column(3)       =   "frmEMSS393.frx":0264
      Column(4)       =   "frmEMSS393.frx":0394
      Column(5)       =   "frmEMSS393.frx":04D8
      Column(6)       =   "frmEMSS393.frx":05E0
      Column(7)       =   "frmEMSS393.frx":0754
      Column(8)       =   "frmEMSS393.frx":0874
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS393.frx":09A0
      FormatStyle(2)  =   "frmEMSS393.frx":0A80
      FormatStyle(3)  =   "frmEMSS393.frx":0BDC
      FormatStyle(4)  =   "frmEMSS393.frx":0C8C
      FormatStyle(5)  =   "frmEMSS393.frx":0D40
      FormatStyle(6)  =   "frmEMSS393.frx":0E18
      ImageCount      =   0
      PrinterProperties=   "frmEMSS393.frx":0ED0
   End
End
Attribute VB_Name = "frmEMSS393"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MODULE_NAME = "frmEMSS393"

Dim mavarData() As Variant
Dim mRowCount As Long
Private mScreenNo As String
Private Const FORM_TITLE = "การสืบค้นประวัติการโอนย้ายเพื่อการซ่อม"

Private Sub cmdMachineID_Click()
   frmEMSS_301.show vbModal
End Sub

Private Sub cmdOrgTo_Click()
   frmEMSS_306.show vbModal
End Sub

Private Sub cmdOrgFr_Click()
   frmEMSS_306.show vbModal
End Sub

Private Sub cmdSearch_Click()
'   If fraCondition.Enabled Then
'      fraCondition.Enabled = False
'      cmdSearch.Caption = "เปลี่ยนเงื่อนไข"
'      GridEX1.ItemCount = mRowCount
'   Else
'      fraCondition.Enabled = True
'      cmdSearch.Caption = "ค้นหา"
'      GridEX1.ItemCount = 0
'End If
      GridEX1.ItemCount = mRowCount
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle

   frmMain.cStatusBar1.FormNo = mScreenNo
   frmMain.lblScreenName.Caption = FORM_TITLE
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
   Me.Hide
   Unload Me
End Sub

Private Sub cmdDate_Click(Index As Integer)
   Call ClickCalendar(mskDate(Index))
End Sub

Private Sub Form_Load()
Dim gimAdd As JSGridImage

   mScreenNo = SCREENNO(MODULE_NAME) & gCurrBudgetEquipType
   Me.tag = mScreenNo

    mRowCount = 4
    ReDim mavarData(1 To 13, 1 To mRowCount)
    'Filling the dataset
    mavarData(1, 1) = 1
    mavarData(2, 1) = "15-1507-91-3"
    mavarData(3, 1) = 0
    mavarData(4, 1) = "330"
    mavarData(5, 1) = "สำนักทางหลวงที่13 (ประจวบคีรีขันธ์)"
    mavarData(6, 1) = "12/12/2456"
    mavarData(7, 1) = "330"
    mavarData(8, 1) = "12/12/2456"
    mavarData(9, 1) = "330"
    mavarData(10, 1) = "330"
    mavarData(11, 1) = 0
    mavarData(12, 1) = ""
    mavarData(1, 2) = 2
    mavarData(2, 2) = "15-1507-91-2"
    mavarData(3, 2) = 0
    mavarData(4, 2) = "330"
    mavarData(5, 2) = "สำนักทางหลวงที่13 (ประจวบคีรีขันธ์)"
    mavarData(6, 2) = "12/12/2456"
    mavarData(7, 2) = "330"
    mavarData(8, 2) = "12/12/2456"
    mavarData(9, 2) = "330"
    mavarData(10, 2) = "330"
    mavarData(11, 2) = 1
    mavarData(12, 2) = "07/01/2547"
    mavarData(1, 3) = 3
    mavarData(2, 3) = "20-1507-91-1"
    mavarData(3, 3) = 0
    mavarData(4, 3) = "330"
    mavarData(5, 3) = "สำนักทางหลวงที่13 (ประจวบคีรีขันธ์)"
    mavarData(6, 3) = "12/12/2456"
    mavarData(7, 3) = "330"
    mavarData(8, 3) = "12/12/2456"
    mavarData(9, 3) = "330"
    mavarData(10, 3) = "330"
    mavarData(11, 3) = 0
    mavarData(12, 3) = ""
    mavarData(1, 4) = 4
    mavarData(2, 4) = "15-1510-91-3"
    mavarData(3, 4) = 0
    mavarData(4, 4) = "330"
    mavarData(5, 4) = "สำนักทางหลวงที่13 (ประจวบคีรีขันธ์)"
    mavarData(6, 4) = "12/12/2456"
    mavarData(7, 4) = "330"
    mavarData(8, 4) = "12/12/2456"
    mavarData(9, 4) = "330"
    mavarData(10, 4) = "330"
    mavarData(11, 4) = 1
    mavarData(12, 4) = "12/10/2547"
    
    GridEX1.ItemCount = 0
    cmdDate(0).Picture = LoadResPicture("CALENDAR", 0)
    cmdDate(1).Picture = LoadResPicture("CALENDAR", 0)
            
End Sub

Private Sub GridEX1_UnboundReadData _
(ByVal RowIndex As Long, ByVal Bookmark As Variant, _
ByVal Values As JSRowData)
Dim i As Integer
    'don't worry if the grid is sorted or if the
    'column positions are changed by the user
     For i = 1 To Values.colCount
        Values(i) = mavarData(i, RowIndex)
    Next
End Sub

Private Sub GridEX1_UnboundUpdate(ByVal RowIndex As Long, ByVal Bookmark As Variant, ByVal Values As GridEX20.JSRowData)
Dim i As Integer

On Error GoTo EH_UnboundUpdate

    'Decrease 1 to row index because the array is zero based
    'RowIndex = RowIndex - 1
    For i = 1 To Values.colCount
        mavarData(i, RowIndex) = Values(i)
    Next
    Exit Sub
    
EH_UnboundUpdate:
    MsgBox err.Description, vbExclamation, "Unbound Sample"
End Sub

Private Sub GridEX1_ColumnHeaderClick_REMARK_(ByVal Column As JSColumn)

Dim intSortOrder As Integer
Dim jgrTemp As JSGroup

    If Column.IsGrouped Then
        'Get the JSGroup object for this column
        
        For Each jgrTemp In GridEX1.Groups
            If jgrTemp.ColIndex = Column.Index Then
                'Make the same as when the group is clicked and exit
                
                GridEX1_GroupByBoxHeaderClick jgrTemp
                Exit Sub
            End If
        Next
    Else
        'get the sort order of the clicked column
        
        intSortOrder = Column.SortOrder
        'remove all sortkeys
        
        GridEX1.SortKeys.Clear
        If intSortOrder = jgexSortAscending Then
            'if the clicked column is sorted in ascending order then
            'sort it in descending order
            
            GridEX1.SortKeys.Add Column.Index, jgexSortDescending
        Else
            'if the clicked column  is not sorted
            'or sorted in descending order then
            'sort it in ascending order
            
            GridEX1.SortKeys.Add Column.Index, jgexSortAscending
        End If
    End If
    
End Sub

Private Sub GridEX1_GroupByBoxHeaderClick(ByVal Group As JSGroup)

    'This changes the group's sort order
    
    Group.SortOrder = -Group.SortOrder
    
    'The previous line has the same effect as the following lines:
    
'    If Group.SortOrder = jgexSortAscending Then
'        Group.SortOrder = jgexSortDescending
'    Else
'        Group.SortOrder = jgexSortAscending
'    End If

End Sub

