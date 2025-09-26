VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS843 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "ค้นหาเลขที่ประกาศ"
   ClientHeight    =   5340
   ClientLeft      =   105
   ClientTop       =   675
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5340
   ScaleWidth      =   8385
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Caption         =   "เงื่อนไขการค้นหา"
      Height          =   1155
      Left            =   60
      TabIndex        =   2
      Top             =   120
      Width           =   8235
      Begin VB.CommandButton cmdSearch 
         Caption         =   "ค้นหา"
         Height          =   300
         Left            =   6780
         TabIndex        =   4
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton cmdCancel 
         Caption         =   "ล้างเงื่อนไข"
         Height          =   300
         Left            =   6780
         TabIndex        =   3
         Top             =   645
         Width           =   1335
      End
      Begin EMS.SmartTextBox SmartTextBox1 
         Height          =   315
         Left            =   5220
         TabIndex        =   7
         Top             =   435
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin EMS.SmartTextBox SmartTextBox2 
         Height          =   315
         Left            =   2025
         TabIndex        =   9
         Top             =   450
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   556
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         MaxValue        =   0
         MaxLength       =   0
         ScrollBars      =   0
         TabOnEnter      =   0   'False
         Text            =   ""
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
      Begin VB.Label Label1 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ประจำปีงบประมาณ :"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   540
         TabIndex        =   8
         Top             =   495
         Width           =   1395
      End
      Begin VB.Label Label2 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "เลขที่บันทึก :"
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   4185
         TabIndex        =   6
         Top             =   480
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdChoose 
      Caption         =   "เลือก"
      Height          =   375
      Left            =   60
      TabIndex        =   1
      Top             =   4860
      Width           =   1230
   End
   Begin VB.CommandButton cmdEnd 
      Caption         =   "ปิด"
      Height          =   375
      Left            =   7080
      TabIndex        =   0
      Top             =   4860
      Width           =   1230
   End
   Begin GridEX20.GridEX GridPolice 
      Height          =   3465
      Left            =   60
      TabIndex        =   5
      Top             =   1335
      Width           =   8205
      _ExtentX        =   14473
      _ExtentY        =   6112
      Version         =   "2.0"
      BoundColumnIndex=   ""
      ReplaceColumnIndex=   ""
      EmptyRows       =   -1  'True
      HideSelection   =   2
      HeaderStyle     =   3
      MethodHoldFields=   -1  'True
      AllowEdit       =   0   'False
      BorderStyle     =   2
      GroupByBoxVisible=   0   'False
      RowHeaders      =   -1  'True
      DataMode        =   99
      ColumnHeaderHeight=   285
      IntProp1        =   0
      IntProp2        =   0
      IntProp7        =   0
      ColumnsCount    =   3
      Column(1)       =   "frmEMSS843.frx":0000
      Column(2)       =   "frmEMSS843.frx":0148
      Column(3)       =   "frmEMSS843.frx":0274
      FormatStylesCount=   6
      FormatStyle(1)  =   "frmEMSS843.frx":03A8
      FormatStyle(2)  =   "frmEMSS843.frx":0504
      FormatStyle(3)  =   "frmEMSS843.frx":05B4
      FormatStyle(4)  =   "frmEMSS843.frx":0668
      FormatStyle(5)  =   "frmEMSS843.frx":0740
      FormatStyle(6)  =   "frmEMSS843.frx":07F8
      ImageCount      =   0
      PrinterProperties=   "frmEMSS843.frx":08D8
   End
End
Attribute VB_Name = "frmEMSS843"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS843"
Private Const TITLE_NAME = "ค้นหาเลขที่บันทึก"
Private Const SCREEN_ID = "EMSS843"

'Private mFrmCaption As String

'Public Property Let FrmCaption(pData As String)
'   mFrmCaption = pData
'End Property

Private Sub cmdCancel_Click()
   
   Call ClearField
   
End Sub

Private Sub cmdChoose_Click()
      
      Unload Me
      
End Sub

Private Sub cmdEnd_Click()
      
      Unload Me
      
End Sub

Private Sub Form_Activate()
   frmEMSS843.Caption = TITLE_NAME & Space(1) & "[" & SCREEN_ID & "]"
End Sub

Private Sub Form_Load()
   'Me.Caption = mFrmCaption '& " [" & SCREEN_ID & "]"

End Sub

Private Sub ClearField()
On Error GoTo ErrHandle
Dim Obj As control
            
   For Each Obj In Me
      If TypeOf Obj Is SmartTextBox Then
         Obj.Text = ""
      End If
   Next

Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub Label3_Click()

End Sub
