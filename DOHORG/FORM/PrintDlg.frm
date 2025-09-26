VERSION 5.00
Begin VB.Form frmPrintDialog 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   " พิมพ์รายงาน"
   ClientHeight    =   1890
   ClientLeft      =   6435
   ClientTop       =   4695
   ClientWidth     =   5325
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   126
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   355
   ShowInTaskbar   =   0   'False
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   1275
      Left            =   180
      TabIndex        =   4
      Top             =   60
      Width           =   3195
      Begin VB.TextBox txtPage 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Microsoft Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   1
         Left            =   2325
         MaxLength       =   4
         TabIndex        =   9
         Top             =   900
         Width           =   615
      End
      Begin VB.TextBox txtPage 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "Microsoft Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   1365
         MaxLength       =   4
         TabIndex        =   8
         Top             =   900
         Width           =   615
      End
      Begin VB.OptionButton optPage 
         BackColor       =   &H80000009&
         Caption         =   "หน้าปัจจุบัน"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   7
         Top             =   540
         Width           =   1635
      End
      Begin VB.OptionButton optPage 
         BackColor       =   &H80000009&
         Caption         =   "ทั้งหมด"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   6
         Top             =   180
         Width           =   1455
      End
      Begin VB.OptionButton optPage 
         BackColor       =   &H80000009&
         Caption         =   "จากหน้า"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   2
         Left            =   240
         TabIndex        =   5
         Top             =   900
         Width           =   1095
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "ถึง"
         BeginProperty Font 
            Name            =   "Microsoft Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1965
         TabIndex        =   10
         Top             =   930
         Width           =   375
      End
   End
   Begin VB.TextBox txtCopy 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1560
      MaxLength       =   4
      TabIndex        =   3
      Text            =   "1"
      Top             =   1440
      Width           =   435
   End
   Begin VB.CommandButton cmdSetup 
      Cancel          =   -1  'True
      Caption         =   "เ&ลือกเครื่องพิมพ์"
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3540
      TabIndex        =   2
      Top             =   1380
      Width           =   1575
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&ยกเลิก"
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3900
      TabIndex        =   1
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&ตกลง"
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3900
      TabIndex        =   0
      Top             =   300
      Width           =   1215
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "จำนวนสำเนา"
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   180
      TabIndex        =   11
      Top             =   1440
      Width           =   1275
   End
End
Attribute VB_Name = "frmPrintDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmPrintDialog"

Private VSPrint As VSPrinter
   
Public Property Set vsPrinterObject(Obj As VSPrinter)
   Set VSPrint = Obj
   
   optPage(0).Caption = "หน้าที่ " & VSPrint.PreviewPage
   optPage(1).Caption = "ทั้งหมด " & VSPrint.PageCount & " หน้า"
   txtPage(0).Text = 1
   txtPage(1).Text = VSPrint.PageCount
   
   optPage(2).Enabled = (VSPrint.PageCount > 1)
End Property

Private Sub cmdCancel_Click()
   Unload Me
End Sub

Private Sub cmdPrint_Click()
   Dim r As Double
   Dim Min As Integer
   Dim max As Integer
   
   If optPage(0).Value Then
      Min = VSPrint.PreviewPage
      max = Min
   ElseIf optPage(1).Value Then
      Min = 1
      max = VSPrint.PageCount
   Else
      Min = val(txtPage(0).Text)
      max = val(txtPage(1).Text)
      If (Min < 1) Or (Min > max) Or (Min > VSPrint.PageCount) Then
         MsgBox "เลขหน้าเริ่มต้นไม่ถูกต้อง.", vbInformation
         txtPage(0).SetFocus
         Exit Sub
      End If
      If (max > VSPrint.PageCount) Then
         MsgBox "เลขหน้าสุดท้ายไม่ถูกต้อง.", vbInformation
         txtPage(1).Text = VSPrint.PageCount
         txtPage(1).SetFocus
         Exit Sub
      End If
   End If
   
   Hide
      
   VSPrint.AbortWindow = True
   VSPrint.PrintDoc False, Min, max
   VSPrint.AbortWindow = False
   
   Unload Me
End Sub

Private Sub cmdSetup_Click()
   VSPrint.PrintDialog pdPrinterSetup
End Sub

Private Sub Form_Load()
   'Set Picture = LoadResPicture(IDB_DIALOGBG, vbResBitmap)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   Set frmPrintDialog = Nothing
End Sub

Private Sub optPage_Click(Index As Integer)
   txtPage(0).Enabled = optPage(2).Value
   txtPage(1).Enabled = optPage(2).Value
   If Index = 2 Then SendKeys "{TAB}"
End Sub

Private Sub optPage_KeyPress(Index As Integer, KeyAscii As Integer)
   If KeyAscii = vbKeyReturn Then
      KeyAscii = 0
      SendKeys "{TAB}"
   End If
End Sub

Private Sub txtPage_GotFocus(Index As Integer)
   'HilightText txtPage(Index)
End Sub

Private Sub txtPage_KeyPress(Index As Integer, KeyAscii As Integer)
   If KeyAscii = vbKeyReturn Then
      KeyAscii = 0
      SendKeys "{TAB}"
   ElseIf KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
      If KeyAscii >= vbKeySpace Then KeyAscii = 0
   End If
End Sub
