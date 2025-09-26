VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS209 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   ClientHeight    =   8460
   ClientLeft      =   105
   ClientTop       =   105
   ClientWidth     =   12750
   LinkTopic       =   "Form1"
   ScaleHeight     =   8460
   ScaleWidth      =   12750
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   16
      Top             =   6720
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   8880
      TabIndex        =   15
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   7500
      TabIndex        =   14
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   13
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   12
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   11
      Top             =   6720
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10260
      TabIndex        =   10
      Top             =   6720
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6675
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11595
      Begin VB.Frame fraMain 
         Appearance      =   0  'Flat
         BackColor       =   &H00E8EFE0&
         BorderStyle     =   0  'None
         ForeColor       =   &H00000000&
         Height          =   5055
         Left            =   360
         TabIndex        =   17
         Top             =   720
         Width           =   10935
         Begin VB.Frame fraDoh 
            BackColor       =   &H00E8EFE0&
            Height          =   4875
            Left            =   960
            TabIndex        =   18
            Top             =   120
            Width           =   9945
            Begin VB.CheckBox Check1 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ใช้งาน"
               Height          =   285
               Left            =   1260
               TabIndex        =   37
               Top             =   4440
               Width           =   825
            End
            Begin VB.ComboBox cboType_Rent 
               Height          =   315
               ItemData        =   "frmEMSS209.frx":0000
               Left            =   1260
               List            =   "frmEMSS209.frx":0002
               TabIndex        =   19
               Top             =   3360
               Width           =   1215
            End
            Begin EMS.SmartTextBox SmartTextBox4 
               Height          =   315
               Left            =   1260
               TabIndex        =   20
               Top             =   3720
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox SmartTextBox7 
               Height          =   315
               Left            =   1260
               TabIndex        =   21
               Top             =   4080
               Width           =   7875
               _ExtentX        =   13891
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin GridEX20.GridEX GridDoh 
               Height          =   2895
               Left            =   360
               TabIndex        =   34
               Top             =   360
               Width           =   9255
               _ExtentX        =   16325
               _ExtentY        =   5106
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               PreviewRowLines =   3
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               GroupByBoxVisible=   0   'False
               ColumnHeaderHeight=   285
               IntProp1        =   0
               ColumnsCount    =   5
               Column(1)       =   "frmEMSS209.frx":0004
               Column(2)       =   "frmEMSS209.frx":0128
               Column(3)       =   "frmEMSS209.frx":0248
               Column(4)       =   "frmEMSS209.frx":0394
               Column(5)       =   "frmEMSS209.frx":048C
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS209.frx":05A8
               FormatStyle(2)  =   "frmEMSS209.frx":0688
               FormatStyle(3)  =   "frmEMSS209.frx":07E4
               FormatStyle(4)  =   "frmEMSS209.frx":0894
               FormatStyle(5)  =   "frmEMSS209.frx":0948
               FormatStyle(6)  =   "frmEMSS209.frx":0A20
               FormatStyle(7)  =   "frmEMSS209.frx":0AD8
               ImageCount      =   0
               PrinterProperties=   "frmEMSS209.frx":0AF8
            End
            Begin VB.Label Label1 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "สถานะ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   360
               TabIndex        =   38
               Top             =   4440
               Width           =   735
            End
            Begin VB.Label Label 
               BackColor       =   &H00E8EFE0&
               Caption         =   "รายละเอียด"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   1
               Left            =   360
               TabIndex        =   24
               Top             =   3720
               Width           =   855
            End
            Begin VB.Label Label 
               BackColor       =   &H00E8EFE0&
               Caption         =   "รหัสประเภท"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   0
               Left            =   300
               TabIndex        =   23
               Top             =   3360
               Width           =   855
            End
            Begin VB.Label Label 
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเหตุ"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   2
               Left            =   480
               TabIndex        =   22
               Top             =   4080
               Width           =   735
            End
         End
         Begin VB.Frame fra1 
            BackColor       =   &H00E8EFE0&
            Height          =   4875
            Left            =   960
            TabIndex        =   25
            Top             =   120
            Width           =   10455
            Begin VB.CheckBox chkActive 
               BackColor       =   &H00E8EFE0&
               Caption         =   "ใช้งาน"
               Height          =   285
               Left            =   1260
               TabIndex        =   35
               Top             =   4440
               Width           =   825
            End
            Begin VB.ComboBox cboType_Rent1 
               Height          =   315
               ItemData        =   "frmEMSS209.frx":0CD0
               Left            =   1260
               List            =   "frmEMSS209.frx":0CD2
               TabIndex        =   26
               Top             =   3360
               Width           =   1215
            End
            Begin GridEX20.GridEX GridCompany 
               Height          =   2895
               Left            =   360
               TabIndex        =   27
               Top             =   360
               Width           =   9255
               _ExtentX        =   16325
               _ExtentY        =   5106
               Version         =   "2.0"
               BoundColumnIndex=   ""
               ReplaceColumnIndex=   ""
               EmptyRows       =   -1  'True
               PreviewRowLines =   3
               HeaderStyle     =   2
               MethodHoldFields=   -1  'True
               GroupByBoxVisible=   0   'False
               ColumnHeaderHeight=   285
               IntProp1        =   0
               ColumnsCount    =   5
               Column(1)       =   "frmEMSS209.frx":0CD4
               Column(2)       =   "frmEMSS209.frx":0DF8
               Column(3)       =   "frmEMSS209.frx":0F18
               Column(4)       =   "frmEMSS209.frx":1064
               Column(5)       =   "frmEMSS209.frx":115C
               FormatStylesCount=   7
               FormatStyle(1)  =   "frmEMSS209.frx":1278
               FormatStyle(2)  =   "frmEMSS209.frx":1358
               FormatStyle(3)  =   "frmEMSS209.frx":14B4
               FormatStyle(4)  =   "frmEMSS209.frx":1564
               FormatStyle(5)  =   "frmEMSS209.frx":1618
               FormatStyle(6)  =   "frmEMSS209.frx":16F0
               FormatStyle(7)  =   "frmEMSS209.frx":17A8
               ImageCount      =   0
               PrinterProperties=   "frmEMSS209.frx":17C8
            End
            Begin EMS.SmartTextBox SmartTextBox5 
               Height          =   315
               Left            =   1260
               TabIndex        =   28
               Top             =   3720
               Width           =   1935
               _ExtentX        =   3413
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin EMS.SmartTextBox SmartTextBox6 
               Height          =   315
               Left            =   1260
               TabIndex        =   29
               Top             =   4080
               Width           =   7875
               _ExtentX        =   13891
               _ExtentY        =   556
               BorderStyle     =   0
               BorderColor     =   0
               DisableForeColor=   0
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
            Begin VB.Label Label3 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00E8EFE0&
               Caption         =   "สถานะ"
               ForeColor       =   &H00000000&
               Height          =   255
               Left            =   360
               TabIndex        =   36
               Top             =   4440
               Width           =   735
            End
            Begin VB.Label Label 
               BackColor       =   &H00E8EFE0&
               Caption         =   "หมายเหตุ"
               ForeColor       =   &H00000000&
               Height          =   255
               Index           =   5
               Left            =   480
               TabIndex        =   32
               Top             =   4080
               Width           =   735
            End
            Begin VB.Label Label 
               BackColor       =   &H00E8EFE0&
               Caption         =   "รหัสประเภท"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   4
               Left            =   300
               TabIndex        =   31
               Top             =   3360
               Width           =   855
            End
            Begin VB.Label Label 
               BackColor       =   &H00E8EFE0&
               Caption         =   "รายละเอียด"
               ForeColor       =   &H00FF0000&
               Height          =   255
               Index           =   3
               Left            =   360
               TabIndex        =   30
               Top             =   3720
               Width           =   855
            End
         End
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Caption         =   "ข้อมูลผู้ใช้"
         Height          =   435
         Left            =   300
         TabIndex        =   1
         Top             =   6180
         Width           =   9855
         Begin EMS.SmartTextBox SmartTextBox8 
            Height          =   315
            Index           =   0
            Left            =   600
            TabIndex        =   2
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox SmartTextBox1 
            Height          =   315
            Left            =   3300
            TabIndex        =   3
            Top             =   135
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin EMS.SmartTextBox SmartTextBox2 
            Height          =   315
            Left            =   5400
            TabIndex        =   4
            Top             =   135
            Width           =   1995
            _ExtentX        =   3519
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
            Left            =   8460
            TabIndex        =   5
            Top             =   135
            Width           =   1215
            _ExtentX        =   2143
            _ExtentY        =   556
            BackColor       =   14737632
            BorderWidth     =   0
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Locked          =   -1  'True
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
         Begin VB.Label Label6 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   255
            Left            =   4680
            TabIndex        =   9
            Top             =   180
            Width           =   735
         End
         Begin VB.Label Label5 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   255
            Left            =   7500
            TabIndex        =   8
            Top             =   180
            Width           =   915
         End
         Begin VB.Label Label4 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   255
            Left            =   2640
            TabIndex        =   7
            Top             =   180
            Width           =   855
         End
         Begin VB.Label Label2 
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   255
            Left            =   60
            TabIndex        =   6
            Top             =   180
            Width           =   555
         End
      End
      Begin EMS_Control.SmartTab stbType_Rent 
         Height          =   330
         Left            =   420
         TabIndex        =   33
         Top             =   420
         Width           =   3330
         _ExtentX        =   5874
         _ExtentY        =   582
         CaptionColor    =   4210752
         SelectColor     =   0
         BeginProperty CaptionFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   222
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         DisableCaptionColor=   14737632
         MenuStyle       =   0
         FixWidth        =   0   'False
      End
   End
End
Attribute VB_Name = "frmEMSS209"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS209"
Private Const SCREEN_ID = "EMSS209"
Private Const TITLE_NAME = "ข้อมูลประเภทค่าเช่า"
Private Sub cmdAdd_Click()

   Call SetButton(Add)
   
End Sub

Private Sub cmdCancel_Click()
   Call SetButton(initial)
End Sub

Private Sub cmdEdit_Click()
   Call SetButton(edit)
End Sub

Private Sub cmdExit_Click()
   Unload Me
End Sub

Private Sub Form_Activate()

   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   
   Call SetTabActivate
   
End Sub
Private Sub SetTabActivate()
   
   stbType_Rent.DrawImage
   fraMain.BackColor = &HF1E0CD
   
   fraDoh.BackColor = &HF1E0CD
   fra1.BackColor = &HF1E0CD
   
   fra1.Top = 120
   fra1.Left = 180
   
End Sub

Private Sub Form_Load()
      
   'tab
   Call SetTabLoad
   Call iSetCombo(0)
   Call SetButton(initial)
   
End Sub
Private Function iSetCombo(iTab As Integer)

   Select Case iTab
   
      Case 0 '//*** การคิดค่าเช่าของกรมทางหลวง
         With cboType_Rent
            .Clear
            .AddItem "A" '"รายชั่วโมง"
            .AddItem "D" '"รายวัน"
            .AddItem "H" '"รายปี"
            .AddItem "F" 'ไม่คิดค่าเช่า
         
         End With
         
      Case 1 '//*** การคิดค่าเช่าของเอกชน
          
          With cboType_Rent1
            .Clear
            
            .AddItem "A" '"รายชั่วโมง"
            .AddItem "D" '"รายวัน"
            .AddItem "M" '"รายเดือน"
            .AddItem "H" '"รายปี"
            '.AddItem "F" 'ไม่คิดค่าเช่า

            '   .AddItem "รายชั่วโมง"
            '   .AddItem "รายวัน"
            '   .AddItem "รายเดือน"
            '   .AddItem "รายปี"
            '   .AddItem "ไม่คิดค่าเช่า"
         
         End With
         
   End Select
   
   
   
End Function

Private Sub SetTabLoad()
   
   Call stbType_Rent.AddMenu("ประเภทค่าเช่าของกรมทางหลวง")
   Call stbType_Rent.AddMenu("ประเภทค่าเช่าเอกชน")
   
   stbType_Rent.Selected(1) = True
   stbType_Rent.ShowMenu
   
     
End Sub

Private Sub stbType_Rent_Click(Index As Integer)

    Select Case Index
    
      Case 0 'ข้อมูล
      
         fra1.Visible = False
         fraDoh.Visible = True
         Call iSetCombo(0) 'ข้อมูลลง combo
         
         
      Case 1 'ข้อมูลชื่อที่อยู่ ผู้บริจาค / ตัวแทนจำหน่าย
      
         fraDoh.Visible = False
         fra1.Visible = True
         Call iSetCombo(1)

         
   End Select
End Sub

Private Sub SetButton(p_iActMode As Enum_ScrMode)

   
   With frmEMSS209
   
      .cmdAdd.Top = 6740
      .cmdEdit.Top = 6740
      .cmdDelete.Top = 6740
      .cmdSave.Top = 6740
      .cmdCancel.Top = 6740
      .cmdSearch.Top = 6740
      .cmdSave.Top = 6740
      .cmdExit.Top = 6740
      
               
      Select Case p_iActMode
      
         Case initial
         
            .cmdAdd.Enabled = True
            .cmdEdit.Enabled = True
            .cmdDelete.Enabled = True
            .cmdSave.Enabled = True
            .cmdCancel.Enabled = True
            .cmdSearch.Enabled = True
            
            .cmdAdd.Visible = True
            .cmdEdit.Visible = True
            .cmdDelete.Visible = True
'            .cmdSearch.Visible = True
            .cmdCancel.Visible = False
            .cmdSave.Visible = False
            .cmdExit.Enabled = True
            .cmdExit.Visible = True
            .cmdSave.Left = 8940
            .cmdCancel.Left = 10320
            .cmdExit.Left = 10320
                                                  
         Case Add
         
            .cmdAdd.Enabled = False
            .cmdEdit.Enabled = False
            .cmdDelete.Enabled = False
            .cmdSave.Enabled = True
            .cmdCancel.Enabled = True
            
            
            .cmdAdd.Visible = True
            .cmdEdit.Visible = False
            .cmdDelete.Visible = False
'            .cmdSearch.Visible = False
            .cmdCancel.Visible = True
            .cmdSave.Visible = True
            
            .cmdExit.Enabled = False
            .cmdExit.Visible = False
            .cmdCancel.Left = 10320
            .cmdSave.Left = 8940
           
            
         
         Case edit
         
            .cmdAdd.Enabled = False
            .cmdEdit.Enabled = False
            .cmdDelete.Enabled = False
            .cmdSave.Enabled = True
            .cmdCancel.Enabled = True
            
            .cmdAdd.Visible = False
            .cmdEdit.Visible = True
            .cmdDelete.Visible = False
            .cmdSearch.Visible = False
            .cmdCancel.Visible = True
            .cmdSave.Visible = True
            .cmdExit.Visible = False
            .cmdCancel.Left = 10320
            .cmdSave.Left = 8940
          

      End Select
   End With
   
End Sub
