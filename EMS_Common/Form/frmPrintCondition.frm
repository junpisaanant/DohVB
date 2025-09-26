VERSION 5.00
Begin VB.Form frmPrintCondition 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   " รูปแบบการพิมพ์"
   ClientHeight    =   1740
   ClientLeft      =   2760
   ClientTop       =   3630
   ClientWidth     =   4080
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1740
   ScaleWidth      =   4080
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Left            =   2370
      TabIndex        =   8
      Top             =   1290
      Width           =   1575
   End
   Begin VB.TextBox txtCopy 
      Alignment       =   1  'Right Justify
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1275
      TabIndex        =   5
      Text            =   "1"
      Top             =   1350
      Width           =   600
   End
   Begin VB.Frame fraSelect 
      BackColor       =   &H00FFFFFF&
      Height          =   1245
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   2205
      Begin VB.OptionButton optAll 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ต้นฉบับพร้อมสำเนา"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   3
         Top             =   810
         Width           =   1830
      End
      Begin VB.OptionButton optTracing 
         BackColor       =   &H00FFFFFF&
         Caption         =   "สำเนา"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   2
         Top             =   480
         Width           =   1230
      End
      Begin VB.OptionButton optScript 
         BackColor       =   &H00FFFFFF&
         Caption         =   "ต้นฉบับ"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   180
         TabIndex        =   1
         Top             =   150
         Width           =   1230
      End
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "&ยกเลิก"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2370
      TabIndex        =   7
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "&ตกลง"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2370
      TabIndex        =   6
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label labCopy 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Caption         =   "จำนวนสำเนา"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   165
      Left            =   120
      TabIndex        =   4
      Top             =   1350
      Width           =   1035
   End
End
Attribute VB_Name = "frmPrintCondition"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const MODULE_NAME = "frmPrintCondition"

Private VSPrint As VSPrinter
Private mPrintFlag As Boolean 'ค่าที่รับมาจากหน้าจอที่เรียก เป็นค่าที่บอกสถานะของรายงานว่าพิมพิ์ต้นฉบับแล้วหรือยัง
Private mPrintScript As String

'/* 16/08/2012
Private frmOwnerForm As Form
Public Event onPrint(ByVal printFlag As String)

Public Property Set SET_OWNER_FORM(val As Form)
   Set frmOwnerForm = val
End Property
'*/

Public Property Let PRINT_FLAG(val As Boolean)
   mPrintFlag = val
End Property

Public Property Get pPrintScript() As String
   pPrintScript = mPrintScript
End Property
   
Public Property Set vsPrinterObject(obj As VSPrinter)
   Set VSPrint = obj
   fraSelect.BackColor = &HFFFFFF
   
   If mPrintFlag = True Then 'พิมพ์ต้นฉบับไปแล้ว
      fraSelect.Visible = False
      labCopy.Top = 150
      txtCopy.Top = 150
   Else
      fraSelect.Visible = True
      labCopy.Top = 1350
      txtCopy.Top = 1350
      optAll.value = True
   End If
   
End Property

Private Sub cmdCancel_Click()
   Unload Me
End Sub

Private Sub cmdPrint_Click()
   Dim r As Double
   Dim Min As Integer
   Dim max As Integer
   Dim iCopy As Integer
   
   If mPrintFlag = False Then
         If optScript.value Then
            Min = 1
            max = Min
         ElseIf optTracing.value Then
            If VSPrint.PageCount < 2 Then
               MsgBox "ไมพบหน้าสำเนา", vbInformation
            End If
            
            Min = 2
            max = 2
         Else
            Min = 1
            max = VSPrint.PageCount
         End If
         
         If Not optScript.value Then
            iCopy = val(txtCopy.Text)
            If iCopy < 1 Then
               MsgBox "จำนวนสำเนาไม่ถูกต้อง.", vbInformation
               Exit Sub
               txtCopy.SetFocus
            End If
         Else
            iCopy = 1
         End If
   Else
         Min = 1
         max = VSPrint.PageCount
            
         iCopy = val(txtCopy.Text)
         If iCopy < 1 Then
            MsgBox "จำนวนสำเนาไม่ถูกต้อง.", vbInformation
            Exit Sub
            txtCopy.SetFocus
         End If
   End If
   
   Hide
      
   If mPrintFlag = False And optAll.value Then
         VSPrint.Copies = 1
         VSPrint.AbortWindow = True
         VSPrint.PrintDoc False, Min, Min
         VSPrint.AbortWindow = False
         
         VSPrint.Copies = iCopy
         VSPrint.AbortWindow = True
         VSPrint.PrintDoc False, 2, max
         VSPrint.AbortWindow = False
   Else
         VSPrint.Copies = iCopy
         VSPrint.AbortWindow = True
         VSPrint.PrintDoc False, Min, max
         VSPrint.AbortWindow = False
   End If
   
   If mPrintFlag = False Then
      If optAll.value Or optScript.value Then
         mPrintScript = "Y"
      Else
         mPrintScript = "N"
      End If
   Else
      mPrintScript = "N"
   End If
   
   Unload Me
End Sub

Private Sub cmdSetup_Click()
   VSPrint.PrintDialog pdPrinterSetup
End Sub

Private Sub Form_Load()
   fraSelect.BackColor = &HFFFFFF
   fraSelect.Visible = True
   optAll.value = True 'Default Print All
   mPrintScript = "N"
   
   '/* 16/08/2012
   If Not frmOwnerForm Is Nothing Then
      If frmOwnerForm.RECEIPT_STATUS = "Y" And frmOwnerForm.PRINT_FLAG = "N" Then
         mPrintFlag = False
      Else
         mPrintFlag = True
      End If
   End If
   '*/
End Sub

Private Sub Form_Unload(Cancel As Integer)
   '/* 16/08/2012
   RaiseEvent onPrint(mPrintScript)
   '*/
   Set frmPrintCondition = Nothing
End Sub

Private Sub optAll_Click()
   txtCopy.Text = "1"
   txtCopy.Enabled = True
End Sub

Private Sub optScript_Click()
   txtCopy.Text = ""
   txtCopy.Enabled = False
End Sub

Private Sub optTracing_Click()
   txtCopy.Text = "1"
   txtCopy.Enabled = True
End Sub

