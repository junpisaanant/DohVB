VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmEMSS107 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11880
   LinkTopic       =   "Form1"
   ScaleHeight     =   7260
   ScaleWidth      =   11880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์"
      Height          =   375
      Left            =   5520
      TabIndex        =   36
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   45
      Top             =   -60
      Width           =   11715
      Begin VB.Frame fraDetail 
         BackColor       =   &H00E8EFE0&
         Height          =   2235
         Left            =   120
         TabIndex        =   50
         Top             =   4500
         Width           =   11460
         Begin VB.CommandButton cmdEdit_Grid 
            Caption         =   "แก้ไขรายการ"
            Height          =   315
            Left            =   10080
            TabIndex        =   16
            Top             =   645
            Width           =   1215
         End
         Begin VB.CommandButton cmdSave_Grid 
            Caption         =   "บันทึกรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   30
            Top             =   650
            Width           =   1215
         End
         Begin VB.CommandButton cmdAdd_Grid 
            Caption         =   "เพิ่มรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   15
            Top             =   300
            Width           =   1215
         End
         Begin VB.CommandButton cmdDel_Grid 
            Caption         =   "ลบรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   17
            Top             =   1005
            Width           =   1215
         End
         Begin VB.CommandButton cmdRent_id 
            Caption         =   "..."
            Height          =   300
            Left            =   4845
            Style           =   1  'Graphical
            TabIndex        =   28
            TabStop         =   0   'False
            Top             =   1380
            Width           =   375
         End
         Begin VB.Frame Frame3 
            BackColor       =   &H00E8EFE0&
            BorderStyle     =   0  'None
            Caption         =   "ข้อมูลผู้ใช้"
            Height          =   315
            Left            =   135
            TabIndex        =   61
            Top             =   1820
            Width           =   11160
            Begin EMS.SmartTextBox txtCreateUser 
               Height          =   315
               Left            =   720
               TabIndex        =   40
               TabStop         =   0   'False
               Top             =   15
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
               MaxLength       =   32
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
            Begin EMS.SmartTextBox txtCreateDate 
               Height          =   315
               Left            =   3525
               TabIndex        =   41
               TabStop         =   0   'False
               Top             =   0
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   556
               Alignment       =   2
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
            Begin EMS.SmartTextBox txtUpdateUser 
               Height          =   315
               Left            =   6285
               TabIndex        =   42
               TabStop         =   0   'False
               Top             =   15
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
               MaxLength       =   32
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
            Begin EMS.SmartTextBox txtUpdateDate 
               Height          =   315
               Left            =   9240
               TabIndex        =   43
               TabStop         =   0   'False
               Top             =   15
               Width           =   1995
               _ExtentX        =   3519
               _ExtentY        =   556
               Alignment       =   2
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
            Begin VB.Label Label2 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้สร้าง"
               Height          =   255
               Left            =   60
               TabIndex        =   65
               Top             =   60
               Width           =   555
            End
            Begin VB.Label Label4 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่สร้าง"
               Height          =   255
               Left            =   2625
               TabIndex        =   64
               Top             =   60
               Width           =   855
            End
            Begin VB.Label Label5 
               Alignment       =   1  'Right Justify
               AutoSize        =   -1  'True
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "วันที่ปรับปรุง"
               Height          =   195
               Left            =   8340
               TabIndex        =   63
               Top             =   45
               Width           =   885
            End
            Begin VB.Label Label6 
               Alignment       =   1  'Right Justify
               BackColor       =   &H00FFFFFF&
               BackStyle       =   0  'Transparent
               Caption         =   "ผู้ปรับปรุง"
               Height          =   255
               Left            =   5520
               TabIndex        =   62
               Top             =   60
               Width           =   735
            End
         End
         Begin VB.CommandButton cmdDoh_id 
            Caption         =   "..."
            Height          =   300
            Left            =   3360
            Style           =   1  'Graphical
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   300
            Width           =   315
         End
         Begin VB.CommandButton cmdCap_id 
            Caption         =   "..."
            Height          =   300
            Left            =   4845
            TabIndex        =   25
            TabStop         =   0   'False
            Top             =   1020
            Width           =   375
         End
         Begin VB.CommandButton cmdEng_id 
            Caption         =   "..."
            Height          =   300
            Left            =   4845
            TabIndex        =   21
            TabStop         =   0   'False
            Top             =   660
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   2
            Left            =   2700
            Style           =   1  'Graphical
            TabIndex        =   24
            TabStop         =   0   'False
            Top             =   1035
            Width           =   375
         End
         Begin MSMask.MaskEdBox mskDoh_id_13 
            Height          =   300
            Left            =   1500
            TabIndex        =   7
            Top             =   300
            Width           =   1815
            _ExtentX        =   3201
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   16
            Mask            =   "##-#####-####-##"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtEng_id 
            Height          =   315
            Left            =   4365
            TabIndex        =   11
            Top             =   660
            Width           =   435
            _ExtentX        =   767
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtEng_name 
            Height          =   315
            Left            =   5265
            TabIndex        =   22
            TabStop         =   0   'False
            Top             =   660
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCap_id 
            Height          =   315
            Left            =   4365
            TabIndex        =   12
            Top             =   1020
            Width           =   435
            _ExtentX        =   767
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   1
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
         Begin EMS.SmartTextBox txtCap_name 
            Height          =   315
            Left            =   5265
            TabIndex        =   26
            TabStop         =   0   'False
            Top             =   1020
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BackColor       =   14737632
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtDeprec_accr 
            Height          =   315
            Left            =   1500
            TabIndex        =   10
            Top             =   1395
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            InputStyle      =   3
            MaxValue        =   0
            MaxLength       =   14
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   2
            Left            =   1500
            TabIndex        =   9
            Top             =   1035
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   16777215
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtPrice 
            Height          =   315
            Left            =   1500
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   660
            Width           =   1155
            _ExtentX        =   2037
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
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
         Begin MSMask.MaskEdBox mskDoh_id_9 
            Height          =   300
            Left            =   5320
            TabIndex        =   19
            TabStop         =   0   'False
            Top             =   285
            Width           =   1305
            _ExtentX        =   2302
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            BackColor       =   14737632
            Enabled         =   0   'False
            MaxLength       =   12
            Mask            =   "##-####-##-#"
            PromptChar      =   "_"
         End
         Begin EMS.SmartTextBox txtRent_name 
            Height          =   315
            Left            =   5265
            TabIndex        =   29
            TabStop         =   0   'False
            Top             =   1380
            Width           =   2415
            _ExtentX        =   4260
            _ExtentY        =   556
            BackColor       =   14737632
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
         Begin EMS.SmartTextBox txtRent_id 
            Height          =   315
            Left            =   4365
            TabIndex        =   13
            Top             =   1380
            Width           =   435
            _ExtentX        =   767
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   2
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
         Begin EMS.SmartTextBox txtTotal_price 
            Height          =   315
            Left            =   8745
            TabIndex        =   20
            TabStop         =   0   'False
            Top             =   300
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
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
         Begin VB.ComboBox cboRent 
            Height          =   315
            ItemData        =   "frmEMSS107.frx":0000
            Left            =   8760
            List            =   "frmEMSS107.frx":0002
            TabIndex        =   14
            Top             =   1395
            Width           =   1230
         End
         Begin EMS.SmartTextBox txtAge 
            Height          =   315
            Left            =   8745
            TabIndex        =   23
            TabStop         =   0   'False
            Top             =   660
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin EMS.SmartTextBox txtAge_use 
            Height          =   315
            Left            =   8745
            TabIndex        =   27
            TabStop         =   0   'False
            Top             =   1020
            Width           =   915
            _ExtentX        =   1614
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   1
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
         Begin VB.CommandButton cmdCancle_Grid 
            Caption         =   "ยกเลิกรายการ"
            Height          =   300
            Left            =   10080
            TabIndex        =   31
            Top             =   1000
            Width           =   1215
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2775
            TabIndex        =   69
            Top             =   1410
            Width           =   285
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   2760
            TabIndex        =   68
            Top             =   660
            Width           =   285
         End
         Begin VB.Label Label17 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "กลุ่มค่าเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3525
            TabIndex        =   67
            Top             =   1440
            Width           =   735
         End
         Begin VB.Label Label41 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเลขรหัสกรม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   225
            TabIndex        =   60
            Top             =   300
            Width           =   1230
         End
         Begin VB.Label Label3 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสสมรรถนะ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3285
            TabIndex        =   59
            Top             =   1065
            Width           =   960
         End
         Begin VB.Label Label10 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "รหัสเครื่องจักร"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3255
            TabIndex        =   58
            Top             =   660
            Width           =   1005
         End
         Begin VB.Label Label1 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ค่าเสื่อมสะสม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   555
            TabIndex        =   57
            Top             =   1395
            Width           =   900
         End
         Begin VB.Label Label11 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่คำนวณค่าเสื่อม"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   75
            TabIndex        =   56
            Top             =   1035
            Width           =   1380
         End
         Begin VB.Label Label13 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ราคาที่ซื้อมา"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   630
            TabIndex        =   54
            Top             =   705
            Width           =   825
         End
         Begin VB.Label Label16 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "หมายเลขเครื่องจักรกล"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   3720
            TabIndex        =   51
            Top             =   300
            Width           =   1560
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ปี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   9735
            TabIndex        =   72
            Top             =   1020
            Width           =   105
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "ปี"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   9735
            TabIndex        =   71
            Top             =   660
            Width           =   105
         End
         Begin VB.Label Label14 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "อายุมาตรฐาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7785
            TabIndex        =   53
            Top             =   705
            Width           =   930
         End
         Begin VB.Label Label15 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "อายุใช้งาน"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7980
            TabIndex        =   52
            Top             =   1050
            Width           =   735
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "บาท"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   9735
            TabIndex        =   70
            Top             =   300
            Width           =   285
         End
         Begin VB.Label Label22 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "การคิดค่าเช่า"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   7800
            TabIndex        =   66
            Top             =   1440
            Width           =   915
         End
         Begin VB.Label Label12 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00E8EFE0&
            Caption         =   "มูลค่าสุทธิ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8055
            TabIndex        =   55
            Top             =   315
            Width           =   660
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Height          =   555
         Left            =   240
         TabIndex        =   46
         Top             =   120
         Width           =   11295
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   1
            Left            =   10680
            Style           =   1  'Graphical
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin VB.CommandButton cmdDate 
            Height          =   300
            Index           =   0
            Left            =   6855
            Style           =   1  'Graphical
            TabIndex        =   3
            TabStop         =   0   'False
            Top             =   180
            Width           =   375
         End
         Begin VB.CommandButton cmdDon_no 
            Caption         =   "..."
            Height          =   300
            Left            =   3840
            Style           =   1  'Graphical
            TabIndex        =   1
            TabStop         =   0   'False
            Top             =   180
            Width           =   315
         End
         Begin EMS.SmartTextBox txtDoc_no 
            Height          =   315
            Left            =   1620
            TabIndex        =   0
            Top             =   180
            Width           =   2175
            _ExtentX        =   3836
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            MaxValue        =   0
            MaxLength       =   20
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
         Begin MSMask.MaskEdBox mskDate 
            Height          =   300
            Index           =   0
            Left            =   5535
            TabIndex        =   2
            Top             =   180
            Width           =   1275
            _ExtentX        =   2249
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
            Left            =   9360
            TabIndex        =   4
            Top             =   180
            Width           =   1275
            _ExtentX        =   2249
            _ExtentY        =   529
            _Version        =   393216
            Appearance      =   0
            MaxLength       =   10
            Mask            =   "##/##/####"
            PromptChar      =   "_"
         End
         Begin VB.Label Label9 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่อนุมัติ"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   8520
            TabIndex        =   49
            Top             =   195
            Width           =   735
         End
         Begin VB.Label Label7 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "ลงวันที่"
            ForeColor       =   &H00FF0000&
            Height          =   195
            Left            =   4995
            TabIndex        =   48
            Top             =   180
            Width           =   480
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "เลขที่หนังสืออนุมัติ"
            ForeColor       =   &H000000FF&
            Height          =   195
            Left            =   240
            TabIndex        =   47
            Top             =   180
            Width           =   1320
         End
      End
      Begin GridEX20.GridEX GridData 
         Height          =   3735
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   11415
         _ExtentX        =   20135
         _ExtentY        =   6588
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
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
         ColumnsCount    =   8
         Column(1)       =   "frmEMSS107.frx":0004
         Column(2)       =   "frmEMSS107.frx":0144
         Column(3)       =   "frmEMSS107.frx":0270
         Column(4)       =   "frmEMSS107.frx":03C8
         Column(5)       =   "frmEMSS107.frx":051C
         Column(6)       =   "frmEMSS107.frx":0640
         Column(7)       =   "frmEMSS107.frx":075C
         Column(8)       =   "frmEMSS107.frx":087C
         FormatStylesCount=   6
         FormatStyle(1)  =   "frmEMSS107.frx":0998
         FormatStyle(2)  =   "frmEMSS107.frx":0AF4
         FormatStyle(3)  =   "frmEMSS107.frx":0BA4
         FormatStyle(4)  =   "frmEMSS107.frx":0C58
         FormatStyle(5)  =   "frmEMSS107.frx":0D30
         FormatStyle(6)  =   "frmEMSS107.frx":0DE8
         ImageCount      =   0
         PrinterProperties=   "frmEMSS107.frx":0EC8
      End
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   35
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10395
      TabIndex        =   39
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9015
      TabIndex        =   38
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   34
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   33
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   32
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   44
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAppr1 
      Caption         =   "อนุมัติโอน"
      Height          =   375
      Left            =   6900
      TabIndex        =   37
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmEMSS107"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmEMSS107"
Private Const SCREEN_ID = "EMSS107"
Private Const TITLE_NAME = "โอนย้ายเครื่องจักรกลนอกเงินทุนฯ เข้างานเงินทุนฯ"
Private mSCREEN_NO As String

Private iMode As Enum_ScrMode
Private CountAct As Long
Private mGridEX As CGridEX
Private mArray As CgrdArray
Private mclsArray As clsReport
Private mCboRent() As String
Private Org_ID As String
Private Org_Center As String
Private BUDGET_EQUIP_TYPE As String
Private mTRANS_ID As String

Private ModeEdit_Detail As Boolean

Private Type GetData
   DOH_ID As String
   DOH_NO As String
   COST As String
   OLD_DEPREC_ACCR As String
End Type

Private mGetData As GetData

Private bFromLoad As Boolean

Private Const CONST_COL_COUNT = 21
Private Const CONST_COUNT = 0
Private Const CONST_BUDGET_DOH_NO = 1 'หมายเลขรหัสกรม
Private Const CONST_FUND_DOH_NO = 2 'หมายเลขเครื่องจักรในเงินทุน
Private Const CONST_COST = 3 'ราคาเครื่องจักรที่ซื้อมา
Private Const CONST_ECO_LIFE_MOF = 4 'อายุมาตรฐานกรมบัญชีกลาง
Private Const CONST_ECO_LIFE_USED = 5 'อายุใช้งานจริง
Private Const CONST_DEPREC_ACCR = 6 'ค่าเสื่อมสะสม ณ. วันที่โอนย้าย
Private Const CONST_COST_EQUIP = 7 'มูลค่าสุทธิ
Private Const CONST_EQ_TYPE_CODE = 8 'รหัสเครื่องจักร
Private Const CONST_EQ_CAP_CODE = 9 'รหัสสมรรถนะ
Private Const CONST_RENT_GROUP_CODE = 10 'กลุ่มค่าเช่า
Private Const CONST_RENT_COND_CODE = 11 'การคิดค่าเช่า
Private Const CONST_DEPREC_CAL_DATE = 12 'วันที่คำนวณค่าเสื่อม
Private Const CONST_TRANS_ID = 13 'รหัสการโอนย้ายเครื่องจักรกล
Private Const CONST_BUDGET_DOH_ID = 14 'รหัสอ้างอิงหมายเลขเครื่องจักรนอกเงินทุน
Private Const CONST_EQ_CHECK_DIGIT = 15 'รหัสตรวจสอบหมายเลขกรม
Private Const CONST_EQ_TYPE_NAME = 16
Private Const CONST_EQ_CAP_NAME = 17
Private Const CONST_RENT_GROUP_NAME = 18
Private Const CONST_OLD_DEPREC_ACCR = 19 'ค่าเสื่อมสะสม ณ. วันที่โอนย้าย
Private Const CONST_RENT_COND_NAME = 20  'การคิดค่าเช่า


Private Const mConstMachineFormat13 = "__-_____-____-__"
Private Const mConstMachineFormat14 = "__-_____-____-__-_"
Private Const mConstMachineMask13 = "##-#####-####-##"
Private Const mConstMachineMask14 = "##-#####-####-##-#"

Private mRENT_GROUP_CODE_OLD As String
Private mEQ_TYPE_CODE_OLD As String
Private mEQ_CAP_CODE_OLD As String
Private mRENT_GROUP_NAME_OLD As String
Private mEQ_TYPE_NAME_OLD As String
Private mEQ_CAP_NAME_OLD As String

Private mRENT_COND_NAME As String
Private mRENT_COND_CODE As String
Private mDOC_NO As String
Private mAPPR_FLAG As String

Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   iMode = Add
   Call ClearField
   Call SetModeButton(Me, iMode)
   Call SetButton(iMode)
   mLock.UnlockUI
   If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
   mskDoh_id_13.enabled = False
   cmdDoh_id.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdAdd_Grid_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call SetModeDetail(Me, "Add")
   Call ClearField_Detail
   Call Check_GridData
   Call SetEnabled_Detail
   mskDoh_id_13.enabled = True
   cmdDoh_id.enabled = True
   mLock.UnlockUI
   If mskDoh_id_13.enabled Then mskDoh_id_13.SetFocus
   GridData.enabled = False
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAdd_Grid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub cmdAppr1_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
'   If Not ApprTransEquip Then GoTo BEFORE_EXIT
'   Call LoadData
'
'   cmdSearch.Visible = False
   If Not MycmdAppr_Click Then GoTo BEFORE_EXIT
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdAppr1_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MycmdAppr_Click() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MycmdAppr_Click = False

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(state_Data_Confirm, cmdAppr1.Caption & " ", sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   If ApprTransEquip Then
      Call LoadData
   Else
      iMode = Ready
   End If

   Screen.MousePointer = vbDefault
   MycmdAppr_Click = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdAppr_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Function

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If (iMode = Add) Then
      Call ClearField
      iMode = Initial
      Call SetButton(iMode)
      Call SetModeButton(Me, iMode)
   Else
      txtDoc_NO.Text = mDOC_NO
      Call LoadData
      mDOC_NO = ""
   End If
   

   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub SaveOld()
On Error GoTo ErrHandle
   mDOC_NO = Trim$(txtDoc_NO.Text)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SaveOld")
   Err.Raise gErrhandler.LastErrNo, "SaveOld", gErrhandler.LastErrMsg
End Sub

Private Sub cmdCancle_Grid_Click()
On Error GoTo ErrHandle
Dim sRow As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   sRow = GridData.row
   Call SetModeDetail(Me, "Ready")
   Call Check_GridData
   If GridData.ItemCount = 0 Then
      Call ClearField_Detail
   Else
      GridData.row = sRow
      Call GridData_RowColChange(GridData.row, 1)
   End If
   mskDoh_id_13.enabled = False
   cmdDoh_id.enabled = False
   GridData.enabled = True
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancle_Grid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdCap_id_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim sData As String
Dim frm As frmEMSS131
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateEng_id Then GoTo BEFORE_EXIT

   Set frm = New frmEMSS131
   frm.gOPTION_STATUS = True
   frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtCap_id.Text = frm.EQ_CAP_CODE
         txtCap_name.Text = frm.EQ_CAP_NAME
      End If
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCap_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateEng_id() As Boolean
On Error GoTo ErrHandle

   ValidateEng_id = False
      
   If txtEng_id.Locked = True Then ValidateEng_id = True: GoTo BEFORE_EXIT
   
   If Trim$(txtEng_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label10.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEng_id.enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtEng_id.Text) Or Len(Trim$(txtEng_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label10.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtEng_id.enabled Then txtEng_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtEng_id.Text) <> Trim$(mEQ_TYPE_CODE_OLD) Then
      If Not LoadDataEng_id Then
         mLock.UnlockUI
         If txtEng_id.enabled Then txtEng_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      txtEng_name.Text = mEQ_TYPE_NAME_OLD
   End If
   ValidateEng_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataEng_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sType As String

LoadDataEng_id = False
   
   sID = Trim$(txtEng_id.Text)

   pSASD = gSaSc.SASDAlloc
   
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipType", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetEquipType" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipType", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   
   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label1.Caption) Then GoTo BEFORE_EXIT
   
   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลรหัสเครื่องจักรกลไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสเครื่องจักรกลเป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      txtEng_name.Text = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME")
   End If
   
   LoadDataEng_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataEng_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataEng_id", gErrhandler.LastErrMsg
End Function
Private Sub cmdDon_no_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim frm As frmEMSS137
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS137
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtDoc_NO.Text = frm.gDOC_NO
      Call LoadData
   End If
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDon_no_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDate_Click(Index As Integer)
On Error GoTo ErrHandle
   Call ClickCalendar(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdDate_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDel_Grid_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Dim sRow As String
   
   If GridData.ItemCount = 0 Then GoTo BEFORE_EXIT
   sRow = GridData.row
   mArray.Remove GridData.RowIndex(GridData.row)
   mGridEX.Rebind
   Call Check_GridData
   If GridData.ItemCount = 0 Then
      Call ClearField_Detail
   Else
      GridData.row = sRow
      Call GridData_RowColChange(GridData.row, 1)
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDel_Grid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdDelete_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not MycmdDelete_Click Then GoTo BEFORE_EXIT

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDelete_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function MycmdDelete_Click() As Boolean
On Error GoTo ErrHandle
Dim sDetail As String

   MycmdDelete_Click = False

   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   Screen.MousePointer = vbHourglass
   If DeleteData Then
      iMode = Initial
      Call ClearField
      mLock.UnlockUI
      If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
   Else
      iMode = Ready
   End If

   Call SetButton(iMode)
   Call SetModeButton(Me, iMode)

   MycmdDelete_Click = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MycmdDelete_Click")
   Err.Raise gErrhandler.LastErrNo, "MycmdDelete_Click", gErrhandler.LastErrMsg
End Function
Private Sub cmdEdit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   iMode = edit
   Call SetModeButton(Me, iMode)
   Call SetButton(iMode)
   Call SaveOld
   mskDoh_id_13.enabled = False
   cmdDoh_id.enabled = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEdit_Grid_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   ModeEdit_Detail = True
   If Not ValidateData_Detail Then GoTo BEFORE_EXIT
   Call Grid_Detail_Edit
   Call Check_GridData
   mskDoh_id_13.enabled = False
   cmdDoh_id.enabled = False
   
BEFORE_EXIT:
   ModeEdit_Detail = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   ModeEdit_Detail = False
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Grid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEng_id_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim frm As frmEMSS129
   If Not mLock.LockUI Then
      Exit Sub
   End If


   Set frm = New frmEMSS129
   frm.gOPTION_STATUS = True
   Load frm
   
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtEng_id.Text = frm.gId
         txtEng_name.Text = frm.gDesc
      End If
   End If
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdEng_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Call DoExit
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdExit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmd_Rent_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS139
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateEng_id Then GoTo BEFORE_EXIT

   Set frm = New frmEMSS139
   frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRent_id.Text = frm.RENT_GROUP_CODE
         txtRent_name.Text = frm.RENT_GROUP_NAME
      End If
   End If
   mLock.UnlockUI
   If txtRent_id.enabled Then txtRent_id.SetFocus
   Unload frm
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmd_Rent_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdId_Eng_Click()
   
End Sub

Private Sub cmdDoh_id_Click()
On Error GoTo ErrHandle
  Dim frm As frmEMSS128
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not Validate_Date(mskDate(1).Text, True, , Label9.Caption, , False) Then
      mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Set frm = New frmEMSS128
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      mskDoh_id_13.Text = frm.EQ_DOH_NO
      If mskDoh_id_13.Text <> mConstMachineFormat13 Then
         If Not LoadData_GetTransEquip Then
            Call ClearField_Detail2
            Call SetEnabled_Detail
         Else
            Call SetEnabled_Detail(False)
         End If
      End If
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdDoh_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
Dim errCode As Long
   If Not mLock.LockUI Then
      Exit Sub
   End If

'#############  Load Form Preview ################
   Load frmPreview
   Set mclsArray = New clsRptEMSF102
   Set mclsArray.VSPrinter = frmPreview.mSVSP
   Set mclsArray.CGridArray = mArray
   
'############# Preview Report ################
   If Not mclsArray.Previews(errCode) Then GoTo BEFORE_EXIT
'############# Show Report ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   
   If Not mLock Is Nothing Then mLock.UnlockUI
   If Not frmPreview Is Nothing Then mLock.UnlockUI
   If Not mclsArray Is Nothing Then mLock.UnlockUI
   
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub



Private Sub cmdRent_id_Click()
On Error GoTo ErrHandle
Dim frm As frmEMSS139
Dim sData As String
   If Not mLock.LockUI Then
      Exit Sub
   End If
   'new by taweewat 21/10/2004
   
   If Not ValidateEng_id Then GoTo BEFORE_EXIT
   '**************************
   Set frm = New frmEMSS139
   frm.EQ_TYPE_CODE = Trim$(txtEng_id.Text)
   frm.gOPTION_STATUS = True
   Load frm
   If Not frm.LoadFormCancel Then
      frm.Show vbModal
      If Not frm.SelectCancel Then
         txtRent_id.Text = frm.RENT_GROUP_CODE
         txtRent_name.Text = frm.RENT_GROUP_NAME
      End If
   End If
   mLock.UnlockUI
   If txtRent_id.enabled Then txtRent_id.SetFocus
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdRent_id_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSave_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If Not ValidateData Then GoTo BEFORE_EXIT
   If Not InsertData Then GoTo BEFORE_EXIT
   Call LoadData
   'cmdSearch.Visible = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub MyCmdSave_Click()
On Error GoTo ErrHandle

   If Not ValidateData Then GoTo BEFORE_EXIT
   If iMode = Add Then
      If Not InsertData Then GoTo BEFORE_EXIT
   End If
   
'   If iMode = Edit Then
'      If Not UpdateData Then GoTo BEFORE_EXIT
'   End If
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "MyCmdSave_Click")
   Err.Raise gErrhandler.LastErrNo, "MyCmdSave_Click", gErrhandler.LastErrMsg
End Sub
Private Sub cmdSave_Grid_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Not ValidateData_Detail Then GoTo BEFORE_EXIT
   Call Grid_Detail_Add
   Call Check_GridData
   Call ClearField_Detail
   mLock.UnlockUI
   If mskDoh_id_13.enabled Then mskDoh_id_13.SetFocus
   
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSave_Grid_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle
Dim errCode As Long
Dim frm As frmEMSS137
   If Not mLock.LockUI Then
      Exit Sub
   End If

   Set frm = New frmEMSS137
   Load frm
   frm.Show vbModal
   If Not frm.SelectCancel Then
      txtDoc_NO.Text = frm.gDOC_NO
      Call LoadData
   End If
   Unload frm

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdSearch_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Activate()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   frmMain.lblScreenName.Caption = TITLE_NAME
   frmMain.cStatusBar1.FormNo = SCREEN_ID
   If bFromLoad Then mLock.UnlockUI: If txtDoc_NO.enabled Then txtDoc_NO.SetFocus: bFromLoad = False
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Activate")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If

   CountAct = 0
   Set mGridEX = New CGridEX
   Set mArray = New CgrdArray
   
   mSCREEN_NO = SCREEN_ID & "-" & gCurrBudgetEquipType
   Me.tag = mSCREEN_NO
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"
   cmdDon_no.tag = "SEARCH"
   cmdPrint.tag = "PRINT"
   cmdAppr1.tag = "APPROVE"
   
   Call InitForm_Style(Me, True, True, True)
   Call initGrid
   'BUDGET_EQUIP_TYPE = gBudgetEquipType.NonGov_Code
   BUDGET_EQUIP_TYPE = gSelectBudget
   Org_ID = gUser.Org_ID
   Org_Center = gUser.Org_Center
   mskDoh_id_13.Mask = mConstMachineMask13
   mskDoh_id_9.Mask = gConstMachineMask9
   bFromLoad = True
   iMode = Initial
   Call SetButton(iMode)
   Call SetModeButton(Me, iMode)
   Call SetCombo
   With cmdDate
      .Item(0).Picture = LoadResPicture("CALENDAR", 0)
      .Item(1).Picture = LoadResPicture("CALENDAR", 0)
      .Item(2).Picture = LoadResPicture("CALENDAR", 0)
   End With


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "Form_Load")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub DoExit()
On Error GoTo ErrHandle

   Unload Me

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "DoExit")
   Err.Raise gErrhandler.LastErrNo, "DoExit", gErrhandler.LastErrMsg
End Sub
Private Sub SetModeButton(pForm As Form, pMode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim ctl As control
   Dim strName As String
   Dim blnPermission As Boolean

   For Each ctl In pForm
      With ctl
         strName = .Name
         blnPermission = cBoolTag(.tag)
         If TypeOf ctl Is CommandButton Then
            If pMode = Initial Then
               Select Case strName
                  Case "cmdAdd"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdEdit"
                     .Visible = False
                     .enabled = False
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False
                  Case "cmdSearch"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False
                  Case "cmdAppr1"
                     .Visible = False
                     .enabled = False
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancel"
                     .Visible = False
                     .enabled = False
                  Case "cmdExit"
                     .Visible = True
                     .enabled = True
                     
                  '***********************Detail***************************
                  Case "cmdAdd_Grid"
                     .Visible = True
                     .enabled = False
                  Case "cmdEdit_Grid"
                     .Visible = True
                     .enabled = False
                  Case "cmdDel_Grid"
                     .Visible = True
                     .enabled = False
                  Case "cmdSave_Grid"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancle_Grid"
                     .Visible = True
                     .enabled = False
               End Select
               
            ElseIf pMode = Add Then
               Select Case strName
                  Case "cmdAdd"
                     .Visible = True
                     .enabled = False
                  Case "cmdEdit"
                     .Visible = False
                     .enabled = False
                  Case "cmdAppr1"
                     .Visible = False
                     .enabled = False
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False
                  Case "cmdSearch"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave"
                     .Visible = True
                     .enabled = True
                  Case "cmdCancel"
                     .Visible = True
                     .enabled = True
                  Case "cmdExit"
                     .Visible = False
                     .enabled = False
                     
                  '***********************Detail***************************
                  Case "cmdAdd_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdEdit_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdDel_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdSave_Grid"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancle_Grid"
                     .Visible = True
                     .enabled = False
                     
               End Select
            ElseIf pMode = edit Then
               Select Case strName
                  Case "cmdAdd"
                     .Visible = False
                     .enabled = False
                  Case "cmdEdit"
                     .Visible = True
                     .enabled = False
                  Case "cmdAppr1"
                     .Visible = False
                     .enabled = False
                  Case "cmdDelete"
                     .Visible = False
                     .enabled = False
                  Case "cmdSearch"
                     .Visible = False
                     .enabled = False
                  Case "cmdPrint"
                     .Visible = False
                     .enabled = False
                  Case "cmdRunResalt"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave"
                     .Visible = True
                     .enabled = True
                  Case "cmdCancel"
                     .Visible = True
                     .enabled = True
                  Case "cmdExit"
                     .Visible = False
                     .enabled = False
                                   '***********************Detail***************************
                  Case "cmdAdd_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdEdit_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdDel_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdSave_Grid"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancle_Grid"
                     .Visible = True
                     .enabled = False
               End Select
            ElseIf pMode = Ready Then
               Select Case strName
                  Case "cmdAdd"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdEdit"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdAppr1"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdDelete"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdSearch"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdPrint"
                     .Visible = True
                     .enabled = True And blnPermission
                  Case "cmdRunResalt"
                     .Visible = True
                     .enabled = True
                  Case "cmdSave"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancel"
                     .Visible = False
                     .enabled = False
                  Case "cmdExit"
                     .Visible = True
                     .enabled = True
                  '***********************Detail***************************
                  Case "cmdAdd_Grid"
                     .Visible = True
                     .enabled = False
                  Case "cmdEdit_Grid"
                     .Visible = True
                     .enabled = False
                  Case "cmdDel_Grid"
                     .Visible = True
                     .enabled = False
                  Case "cmdSave_Grid"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancle_Grid"
                     .Visible = True
                     .enabled = False
               End Select 'Select Case strName
            End If 'If pMode = modeView Then
         End If 'If TypeOf ctl Is CommandButton Then
      End With 'With ctl
   Next ctl

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeButton")
   Err.Raise gErrhandler.LastErrNo, "SetModeButton", gErrhandler.LastErrMsg
End Sub
Private Sub SetButton(p_iActMode As Enum_ScrMode)
On Error GoTo ErrHandle
Dim obj As control

   Select Case p_iActMode
      Case Initial
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = "txtYear" Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is GridEX Then
               obj.enabled = False
            End If
            If TypeOf obj Is CommandButton Then
               If obj.Name = "cmdDoh_id" Or obj.Name = "cmdEng_id" _
                  Or obj.Name = "cmdCap_id" Or obj.Name = "cmdRent_id" Then
                  obj.enabled = False
               End If
            End If
         Next obj
         cmdDon_no.enabled = cBoolTag(cmdDon_no.tag)
         mskDate(0).enabled = False
         mskDate(1).enabled = False
         cmdDate(0).enabled = False
         cmdDate(1).enabled = False
         cmdDate(2).enabled = False
         fraDetail.enabled = False
         
      Case Add
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = "txtYear" Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is GridEX Then
               obj.enabled = True
            End If
            If TypeOf obj Is CommandButton Then
               If obj.Name = "cmdDoh_id" Or obj.Name = "cmdEng_id" _
                  Or obj.Name = "cmdCap_id" Or obj.Name = "cmdRent_id" Then
                  obj.enabled = True
               End If
            End If
         Next obj
         cmdDon_no.enabled = False
         mskDate(0).enabled = True
         mskDate(1).enabled = True
         cmdDate(0).enabled = True
         cmdDate(1).enabled = True
         cmdDate(2).enabled = True
         fraDetail.enabled = True
         Call Check_GridData

      Case edit
         
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = "txtYear" Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is GridEX Then
               obj.enabled = True
            End If
            If TypeOf obj Is CommandButton Then
               If obj.Name = "cmdDoh_id" Or obj.Name = "cmdEng_id" _
                  Or obj.Name = "cmdCap_id" Or obj.Name = "cmdRent_id" Then
                  obj.enabled = True
               End If
            End If
         Next obj
         cmdDon_no.enabled = False
         mskDate(0).enabled = True
         mskDate(1).enabled = True
         cmdDate(0).enabled = True
         cmdDate(1).enabled = True
         cmdDate(2).enabled = True
         fraDetail.enabled = True
         Call Check_GridData

      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox Then
               If obj.Name = "txtYear" Then
                  obj.Locked = False
               End If
            End If
            If TypeOf obj Is GridEX Then
               obj.enabled = False
            End If
            If TypeOf obj Is CommandButton Then
               If obj.Name = "cmdDoh_id" Or obj.Name = "cmdEng_id" _
                  Or obj.Name = "cmdCap_id" Or obj.Name = "cmdRent_id" Then
                  obj.enabled = False
               End If
            End If
         Next obj
         cmdDon_no.enabled = cBoolTag(cmdDon_no.tag)
         mskDate(0).enabled = False
         mskDate(1).enabled = False
         cmdDate(0).enabled = False
         cmdDate(1).enabled = False
         cmdDate(2).enabled = False
         fraDetail.enabled = False

   End Select
   
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton")
   Err.Raise gErrhandler.LastErrNo, "SetButton", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
'   Set frmEMSS128 = Nothing
'   Set frmEMSS129 = Nothing
'   Set frmEMSS131 = Nothing
'   Set frmEMSS139 = Nothing
'   Set frmEMSS137 = Nothing
   Set mGridEX = Nothing
   Set mArray = Nothing
   Set frmEMSS107 = Nothing

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   Err.Raise gErrhandler.LastErrNo, "Form_Unload", gErrhandler.LastErrMsg
End Sub



Private Sub GridData_Click()
On Error GoTo ErrHandle
Dim lRow As Long

   If mArray.ItemCount = 0 Then GoTo BEFORE_EXIT
   Call GridData_RowColChange(GridData.row, 1)
   Call SetEnabled_Detail(False)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "GridData_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub GridData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   
   If Not mArray Is Nothing Then
      If GridData.row < 0 Then GoTo BEFORE_EXIT
      If mArray.ItemCount > 0 Then
      
         mskDoh_id_13.Text = mArray(GridData.RowIndex(GridData.row), CONST_BUDGET_DOH_NO)   'หมายเลขรหัสกรม
         mskDoh_id_9.Text = mArray(GridData.RowIndex(GridData.row), CONST_FUND_DOH_NO) 'หมายเลขเครื่องจักรในเงินทุน
         txtPrice.Text = mArray(GridData.RowIndex(GridData.row), CONST_COST) 'ราคาเครื่องจักรที่ซื้อมา
         txtAge.Text = mArray(GridData.RowIndex(GridData.row), CONST_ECO_LIFE_MOF) 'อายุมาตรฐานกรมบัญชีกลาง
         txtAge_use.Text = mArray(GridData.RowIndex(GridData.row), CONST_ECO_LIFE_USED) 'อายุใช้งานจริง
         txtDeprec_accr.Text = mArray(GridData.RowIndex(GridData.row), CONST_DEPREC_ACCR) 'ค่าเสื่อมสะสม ณ. วันที่โอนย้าย
         mGetData.OLD_DEPREC_ACCR = mArray(GridData.RowIndex(GridData.row), CONST_DEPREC_ACCR)
         txtTotal_price.Text = mArray(GridData.RowIndex(GridData.row), CONST_COST_EQUIP) 'มูลค่าสุทธิ
         
         txtEng_id.Text = mArray(GridData.RowIndex(GridData.row), CONST_EQ_TYPE_CODE) 'รหัสเครื่องจักร
         txtEng_name.Text = mArray(GridData.RowIndex(GridData.row), CONST_EQ_TYPE_NAME)
         mEQ_TYPE_CODE_OLD = txtEng_id.Text
         mEQ_TYPE_NAME_OLD = txtEng_name.Text
         
         txtCap_id.Text = mArray(GridData.RowIndex(GridData.row), CONST_EQ_CAP_CODE) 'รหัสสมรรถนะ
         txtCap_name.Text = mArray(GridData.RowIndex(GridData.row), CONST_EQ_CAP_NAME)
         mEQ_CAP_CODE_OLD = txtCap_id.Text
         mEQ_CAP_NAME_OLD = txtCap_name.Text
         
         txtRent_id.Text = mArray(GridData.RowIndex(GridData.row), CONST_RENT_GROUP_CODE) 'กลุ่มค่าเช่า
         txtRent_name.Text = mArray(GridData.RowIndex(GridData.row), CONST_RENT_GROUP_NAME)
         mRENT_GROUP_CODE_OLD = txtRent_id.Text
         mRENT_GROUP_NAME_OLD = txtRent_name.Text
         
         mRENT_COND_CODE = mArray(GridData.RowIndex(GridData.row), CONST_RENT_COND_CODE) 'การคิดค่าเช่า
         cboRent.Text = mArray(GridData.RowIndex(GridData.row), CONST_RENT_COND_NAME)
         mRENT_COND_NAME = cboRent.Text
         
         mskDate(2).Text = mArray(GridData.RowIndex(GridData.row), CONST_DEPREC_CAL_DATE)  'วันที่คำนวณค่าเสื่อม
      
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "GridData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDate_Change(Index As Integer)
On Error GoTo ErrHandle
   Call SetHighLightMaskEdBox(mskDate(Index))
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDate_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_id_13_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   Call ClearField_Detail2
   Call SetEnabled_Detail

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_13_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_id_13_GotFocus()
On Error GoTo ErrHandle
   
      Call SetHighLightMaskEdBox(mskDoh_id_13)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_13_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub mskDoh_id_13_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = 13 Then
      If mskDate(1).Text = "__/__/____" Then
         Call GetResMsg(0, GetMsg(Missing_Data, Label9.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If mskDate(1).enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Not Validate_Date_MaskEd(mskDate(1), Label9.Caption, True) Then
         mLock.UnlockUI
         If mskDate(1).enabled Then mskDate(1).SetFocus
         GoTo BEFORE_EXIT
      End If
   
      If Not LoadData_GetTransEquip Then
         Call ClearField_Detail2
         Call SetEnabled_Detail
      Else
         Call SetEnabled_Detail(False)
      End If
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "mskDoh_id_13_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtCap_id_Change()
On Error GoTo ErrHandle
   txtCap_name.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtCap_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtCap_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtCap_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtCap_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If KeyCode = 13 Then
      If Trim$(txtCap_id.Text) = "" Then GoTo BEFORE_EXIT
      If Not ValidateEng_id Then txtCap_id.Text = "": GoTo BEFORE_EXIT
      If Not ValidateCap_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtCap_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function ValidateCap_id() As Boolean
On Error GoTo ErrHandle
ValidateCap_id = False


   If txtCap_id.Locked = True Then ValidateCap_id = True: GoTo BEFORE_EXIT

   Select Case Len(Trim$(txtCap_id.Text))
      Case Is = 0
         Call GetResMsg(0, GetMsg(Missing_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCap_id.enabled Then txtCap_id.SetFocus
         GoTo BEFORE_EXIT
      Case Is < 1 Or Not IsNumeric(txtCap_id.Text)
         Call GetResMsg(0, GetMsg(Invalid_Data, "รหัสสมรรถนะ", "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtCap_id.enabled Then txtCap_id.SetFocus
         GoTo BEFORE_EXIT
   End Select
   If Trim$(txtCap_id.Text) <> Trim$(mEQ_CAP_CODE_OLD) Then
      If Not LoadDataCap_id Then
         mLock.UnlockUI
         If txtCap_id.enabled Then txtCap_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      txtCap_name.Text = mEQ_CAP_NAME_OLD
   End If
ValidateCap_id = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateCap_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateCap_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataCap_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sChek As String
Dim sID As String
Dim sCode As String

   LoadDataCap_id = False

   sID = Trim$(txtEng_id.Text)
   sCode = Trim$(txtCap_id.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "EQ_CAP_CODE", sCode) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_GetEquipCap", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetEquipCap", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , "รหัสสมรรถนะ") Then GoTo BEFORE_EXIT

   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลรหัสสมรรถนะไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลรหัสสมรรถนะเป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      txtCap_name.Text = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME")
   End If
   
   LoadDataCap_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataCap_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataCap_id", gErrhandler.LastErrMsg
End Function

Private Sub txtDeprec_accr_GotFocus()
On Error GoTo ErrHandle
Call SetHighLightTextBox(txtDeprec_accr)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDeprec_accr_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtDeprec_accr_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtDeprec_accr.Text) = "" Then GoTo BEFORE_EXIT
   If KeyAscii = 46 Then
      If InStr("1", txtDeprec_accr.Text, ".") <> 0 Then KeyAscii = 0
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDeprec_accr_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDeprec_accr_LostFocus()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If Trim$(txtDeprec_accr.Text) = "" Then GoTo BEFORE_EXIT
   txtDeprec_accr.Text = Format_Number(txtDeprec_accr.Text, 2, True)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDeprec_accr_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_NO_Change()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode <> Ready Then GoTo BEFORE_EXIT
   Call ClearField_NonClearDoc_no
   iMode = Initial
   Call SetButton(iMode)
   Call SetModeButton(Me, iMode)


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_no_GotFocus()
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtDoc_NO)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtDoc_NO_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Or iMode = edit Then GoTo BEFORE_EXIT
   If KeyCode = 13 Then
      If Not CheckKeyDown_Permission(cmdDon_no.tag, KeyCode) Then GoTo BEFORE_EXIT
      Call LoadData
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtDoc_no_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub LoadData()
On Error GoTo ErrHandle

   If Trim$(txtDoc_NO.Text) = "" Then GoTo BEFORE_EXIT
   If Not LoadData_LstTransEquip Then
      Call ClearField_NonClearDoc_no
      iMode = Initial
      mLock.UnlockUI
      If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
      Call SetButton(iMode)
      Call SetModeButton(Me, iMode)
      GoTo BEFORE_EXIT
   Else
      Call GridData_RowColChange(GridData.row, 1)
      If mAPPR_FLAG = "Y" Then    '-สามารปรับสภาพได้ ถ้า  FLAG_EQ_IND= 'N'
         iMode = Initial
         Call SetModeButton(Me, iMode)
         Call SetButton(iMode)
         cmdPrint.enabled = True
         cmdPrint.Visible = True
         GridData.enabled = True
      Else
         iMode = Ready
         Call SetButton(iMode)
         Call SetModeButton(Me, iMode)
         GridData.enabled = True
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Sub
Private Sub txtEng_id_Change()
On Error GoTo ErrHandle

   txtEng_name.Text = ""
   txtCap_id.Text = ""
   txtCap_name.Text = ""
   txtRent_id.Text = ""
   txtRent_name.Text = ""
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_Change")
   Err.Raise gErrhandler.LastErrNo, "txtEng_id_Change", gErrhandler.LastErrMsg
End Sub

Private Sub txtEng_id_GotFocus()
On Error GoTo ErrHandle
   Call SetHighLightTextBox(txtEng_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_GotFocus")
   Err.Raise gErrhandler.LastErrNo, "txtEng_id_GotFocus", gErrhandler.LastErrMsg
End Sub

Private Sub txtEng_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyCode = "13" Then
      If Trim$(txtEng_id.Text) = "" Then
         GoTo BEFORE_EXIT
      End If
      If Not ValidateEng_id Then GoTo BEFORE_EXIT
   End If
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtEng_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRent_id_GotFocus()
On Error GoTo ErrHandle
Call SetHighLightTextBox(txtRent_id)
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_id_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRent_id_KeyDown(KeyCode As Integer, Shift As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
   
   If txtRent_id.Text = "" Then GoTo BEFORE_EXIT
   
   If KeyCode = 13 Then
      If Not ValidateEng_id Then txtRent_id.Text = "": GoTo BEFORE_EXIT
      If Not ValidateRent_id Then GoTo BEFORE_EXIT
   End If


BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_id_KeyDown")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Sub txtRent_id_Change()
On Error GoTo ErrHandle
   txtRent_name.Text = ""
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtRent_id_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Function ValidateRent_id() As Boolean
On Error GoTo ErrHandle

   ValidateRent_id = False

   
   If Trim$(txtRent_id.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label17.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRent_id.enabled Then txtRent_id.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not IsNumeric(txtRent_id.Text) Or Len(Trim$(txtRent_id.Text)) < 2 Then
      Call GetResMsg(0, GetMsg(Invalid_Data, Label17.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtRent_id.enabled Then txtRent_id.SetFocus
      GoTo BEFORE_EXIT
   End If
   If Trim$(txtRent_id.Text) <> Trim$(mRENT_GROUP_CODE_OLD) Then
      If Not LoadDataRent_id Then
         mLock.UnlockUI
         If txtRent_id.enabled Then txtRent_id.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      txtRent_name.Text = mRENT_GROUP_NAME_OLD
   End If
   ValidateRent_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_id", gErrhandler.LastErrMsg
End Function
Private Function LoadDataRent_id() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sEng_id As String
Dim sRent_id As String
Dim sOk As String

   LoadDataRent_id = False

   sEng_id = Trim$(txtEng_id.Text)
   sRent_id = Trim$(txtRent_id.Text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT

   'input Data
   If Not SASDAddVar(gSaSc, pSASD, "EQ_TYPE_CODE", sEng_id) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "RENT_GROUP_CODE", sRent_id) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_GetRentGroup", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E2_GetRentGroup", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

'  Check data
   If Not SASDShow_Return_Get(gSaSc, rcode, , , , Label17.Caption) Then GoTo BEFORE_EXIT

   'Output Data
   If gSaSc.SASDGetValue(rcode, "STATUS") = gSTATUS_CANCEL Then
      Call GetResMsg(0, "ข้อมูลกลุ่มค่าเช่าไม่สามารถใช้งานได้โปรดระบุใหม่", "เนื่องจากข้อมูลกลุ่มค่าเช่าเป็นสถานะยกเลิกใช้งาน" _
                      , vbExclamation, MSG_TITLE_EXCLAMATION)
      GoTo BEFORE_EXIT
   Else
      txtRent_name.Text = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
   End If
   
   LoadDataRent_id = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadDataRent_id")
   Err.Raise gErrhandler.LastErrNo, "LoadDataRent_id", gErrhandler.LastErrMsg
End Function
Private Sub SetModeDetail(pForm As Form, Mode As String)
On Error GoTo ErrHandle

   Dim ctl As control
   Dim strName As String
   Dim blnPermission As Boolean

   For Each ctl In pForm
      
      With ctl
         strName = .Name
         If TypeOf ctl Is CommandButton Then
            If Mode = "Add" Then
               Select Case strName
                  Case "cmdAdd_Grid"
                     .Visible = True
                     .enabled = False
                  Case "cmdEdit_Grid"
                     .Visible = False
                     .enabled = False
                  Case "cmdDel_Grid"
                     .Visible = False
                     .enabled = False
                  Case "cmdSave_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdCancle_Grid"
                     .Visible = True
                     .enabled = True
               End Select
            ElseIf Mode = "Ready" Then
               Select Case strName
                  Case "cmdAdd_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdEdit_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdDel_Grid"
                     .Visible = True
                     .enabled = True
                  Case "cmdSave_Grid"
                     .Visible = False
                     .enabled = False
                  Case "cmdCancle_Grid"
                     .Visible = False
                     .enabled = False
               End Select
            End If 'If pMode = modeView Then
         End If 'If TypeOf ctl Is CommandButton Then
      End With 'With ctl
   Next ctl

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetModeDetail")
   Err.Raise gErrhandler.LastErrNo, "SetModeDetail", gErrhandler.LastErrMsg
End Sub
Private Sub initGrid()
 On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long

   Call Grid_Init_Default(GridData, False, True, True)

   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ลำดับ", 1, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรหัสกรม(นอก)", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "หมายเลขรหัสเครื่องจักรกล", 4, jgexAlignCenter)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ราคาเครื่องจักร", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุมาตรฐาน", 4, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "อายุใช้งาน", 2, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ค่าเสื่อมสะสม", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มูลค่าสุทธิ", 4, jgexAlignRight)
   
   m_TotalWidth = 25

   Call CrateGrid(GridData, m_GXColumns, m_TotalWidth)

   Call mArray.init(CONST_COL_COUNT)
   Call mGridEX.InitObject(GridData, mArray, , False)
   
   mGridEX.ColumnFormat(CONST_COUNT + 1) = cfNone
   mGridEX.ColumnFormat(CONST_BUDGET_DOH_NO + 1) = cfNone
   mGridEX.ColumnFormat(CONST_FUND_DOH_NO + 1) = cfNone
   mGridEX.ColumnFormat(CONST_COST + 1) = cfNone
   mGridEX.ColumnFormat(CONST_ECO_LIFE_MOF + 1) = cfNone
   mGridEX.ColumnFormat(CONST_ECO_LIFE_USED + 1) = cfNone
   mGridEX.ColumnFormat(CONST_DEPREC_ACCR + 1) = cfNone
   mGridEX.ColumnFormat(CONST_COST_EQUIP + 1) = cfNone

   mGridEX.AutoSortColumn = False
   mGridEX.NotColumnResize = True

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitGrid")
   Err.Raise gErrhandler.LastErrNo, "InitGrid", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         obj.Text = ""
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = "mskDoh_id_13" Then
            obj.Text = mConstMachineFormat13
         End If
         If obj.Name = "mskDoh_id_9" Then
            obj.Text = gConstMachineFormat9
         End If
         If obj.Name = "mskDate" Then
            obj.Text = gConstMskDate
         End If
      End If
   Next obj
   mTRANS_ID = ""
   mAPPR_FLAG = ""
   mArray.Clear
   mGridEX.Rebind
   mRENT_GROUP_CODE_OLD = ""
   mEQ_TYPE_CODE_OLD = ""
   mEQ_CAP_CODE_OLD = ""
   mRENT_GROUP_NAME_OLD = ""
   mEQ_TYPE_NAME_OLD = ""
   mEQ_CAP_NAME_OLD = ""
   mRENT_COND_CODE = "": mRENT_COND_NAME = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_NonClearDoc_no()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.Name <> "txtDoc_no" Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = "mskDoh_id_13" Then
            obj.Text = mConstMachineFormat13
         End If
         If obj.Name = "mskDoh_id_9" Then
            obj.Text = gConstMachineFormat9
         End If
         If obj.Name = "mskDate" Then
            obj.Text = gConstMskDate
         End If
      End If
   Next obj
   mTRANS_ID = ""
   mAPPR_FLAG = ""
   mArray.Clear
   mGridEX.Rebind
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClearDoc_no")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClearDoc_no", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_Detail()
On Error GoTo ErrHandle
Dim obj As control

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.Name = "txtPrice" Or obj.Name = "txtDeprec_accr" _
            Or obj.Name = "txtEng_id" Or obj.Name = "txtEng_name" _
            Or obj.Name = "txtCap_id" Or obj.Name = "txtCap_name" _
            Or obj.Name = "txtRent_id" Or obj.Name = "txtRent_name" _
            Or obj.Name = "txtTotal_price" Or obj.Name = "txtAge" _
            Or obj.Name = "txtAge_use" Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = "mskDoh_id_13" Then
            obj.Text = mConstMachineFormat13
         End If
         If obj.Name = "mskDoh_id_9" Then
            obj.Text = gConstMachineFormat9
         End If
      End If
   Next obj
   
   mskDate(2).Text = gConstMskDate
   mGetData.DOH_ID = ""
   mGetData.DOH_NO = ""
   mGetData.COST = ""
   mGetData.OLD_DEPREC_ACCR = ""
   mRENT_GROUP_CODE_OLD = ""
   mEQ_TYPE_CODE_OLD = ""
   mEQ_CAP_CODE_OLD = ""
   mRENT_GROUP_NAME_OLD = ""
   mEQ_TYPE_NAME_OLD = ""
   mEQ_CAP_NAME_OLD = ""
   mRENT_COND_CODE = "": mRENT_COND_NAME = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClearDoc_no")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClearDoc_no", gErrhandler.LastErrMsg
End Sub
Private Sub ClearField_Detail2()
On Error GoTo ErrHandle
Dim obj As control

'************Non Clear MskDoh_id

   For Each obj In Me
      If (TypeOf obj Is SmartTextBox) Then
         If obj.Name = "txtPrice" Or obj.Name = "txtDeprec_accr" _
            Or obj.Name = "txtEng_id" Or obj.Name = "txtEng_name" _
            Or obj.Name = "txtCap_id" Or obj.Name = "txtCap_name" _
            Or obj.Name = "txtRent_id" Or obj.Name = "txtRent_name" _
            Or obj.Name = "txtTotal_price" Or obj.Name = "txtAge" _
            Or obj.Name = "txtAge_use" Then
            obj.Text = ""
         End If
      End If
      If TypeOf obj Is ComboBox Then
         obj.listindex = -1
         obj.Text = ""
      End If
      If TypeOf obj Is MaskEdBox Then
         If obj.Name = "mskDoh_id_9" Then
            obj.Text = gConstMachineFormat9
         End If
      End If
   Next obj
   
   mskDate(2).Text = gConstMskDate
   mGetData.DOH_ID = ""
   mGetData.DOH_NO = ""
   mGetData.COST = ""
   mGetData.OLD_DEPREC_ACCR = ""
   mRENT_GROUP_CODE_OLD = ""
   mEQ_TYPE_CODE_OLD = ""
   mEQ_CAP_CODE_OLD = ""
   mRENT_GROUP_NAME_OLD = ""
   mEQ_TYPE_NAME_OLD = ""
   mEQ_CAP_NAME_OLD = ""
   mRENT_COND_CODE = "": mRENT_COND_NAME = ""
   
Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField_NonClearDoc_no2")
   Err.Raise gErrhandler.LastErrNo, "ClearField_NonClearDoc_no2", gErrhandler.LastErrMsg
End Sub
Private Sub SetEnabled_Detail(Optional bCheck As Boolean = True)
On Error GoTo ErrHandle

   If bCheck Then
      mskDate(2).enabled = False
      cmdDate(2).enabled = False
      txtDeprec_accr.Locked = True
      txtEng_id.Locked = True
      cmdEng_id.enabled = False
      txtCap_id.Locked = True
      cmdCap_id.enabled = False
      txtRent_id.Locked = True
      cmdRent_id.enabled = False
      cboRent.enabled = False
'      If Not ModeEdit_Detail Then
'         mskDoh_id_13.Enabled = False
'         cmdDoh_id.Enabled = False
'      End If
   Else
      mskDate(2).enabled = True
      cmdDate(2).enabled = True
      txtDeprec_accr.Locked = False
      txtEng_id.Locked = False
      cmdEng_id.enabled = True
      txtCap_id.Locked = False
      cmdCap_id.enabled = True
      txtRent_id.Locked = False
      cmdRent_id.enabled = True
      cboRent.enabled = True
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetEnabled_Detail")
   Err.Raise gErrhandler.LastErrNo, "SetEnabled_Detail", gErrhandler.LastErrMsg
End Sub
Private Function LoadData_LstTransEquip() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData() As String
Dim sDOC_NO As String
Dim sDoh_No As String
Dim sDateFrom As String
Dim sDateTo As String
Dim sFormat As String
Dim sAPPR_FLAG As String
Dim i As Long

   LoadData_LstTransEquip = False
   
   sDOC_NO = Trim$(txtDoc_NO.Text)
   mArray.Clear
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
'   rcode = gSASc.CallService("E1_LstTransEquip", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_LstTransEquip" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_LstTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT

   'Output Data
   mTRANS_ID = ""
   mAPPR_FLAG = ""
   
   mAPPR_FLAG = gSaSc.SASDGetValue(rcode, "APPR_FLAG" & "[" & 0 & "]")  ' ผู้สร้าง
   mskDate(0).Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "DOC_DATE" & "[" & 0 & "]"))
   mskDate(1).Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "APPR_DATE" & "[" & 0 & "]"))
   txtCreateUser.Text = gSaSc.SASDGetValue(rcode, "CREATE_USER" & "[" & 0 & "]")   ' ผู้สร้าง
   txtCreateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & 0 & "]"))   ' วันที่สร้าง
   txtUpdateUser.Text = gSaSc.SASDGetValue(rcode, "UPDATE_USER" & "[" & 0 & "]")   ' ผู้ปรับปรุง
   txtUpdateDate.Text = UserDateToThai(gSaSc.SASDGetValue(rcode, "CREATE_DATETIME" & "[" & 0 & "]"))  ' วันที่ปรับปรุง

   sData = gSaSc.SASDGetValue(rcode, "ROWS")

   RowCount = val(sData)

   ReDim pData(CONST_COL_COUNT - 1) As String

   For i = 0 To RowCount - 1
   
      pData(CONST_COUNT) = i + 1
      pData(CONST_BUDGET_DOH_NO) = Format_DohId(gSaSc.SASDGetValue(rcode, "BUDGET_DOH_NO" & "[" & i & "]"))     'หมายเลขรหัสกรม
      pData(CONST_FUND_DOH_NO) = Format_Machine(gSaSc.SASDGetValue(rcode, "FUND_DOH_NO" & "[" & i & "]"), "F")       'หมายเลขเครื่องจักรในเงินทุน
      pData(CONST_COST) = FormatNumber(gSaSc.SASDGetValue(rcode, "COST" & "[" & i & "]"), 2, True) 'ราคาเครื่องจักรที่ซื้อมา
      pData(CONST_ECO_LIFE_MOF) = gSaSc.SASDGetValue(rcode, "ECO_LIFE_MOF" & "[" & i & "]") 'อายุมาตรฐานกรมบัญชีกลาง
      pData(CONST_ECO_LIFE_USED) = gSaSc.SASDGetValue(rcode, "ECO_LIFE_USED" & "[" & i & "]") 'อายุใช้งานจริง
      pData(CONST_DEPREC_ACCR) = FormatNumber(gSaSc.SASDGetValue(rcode, "DEPREC_ACCR" & "[" & i & "]"), 2, True) 'ค่าเสื่อมสะสม ณ. วันที่โอนย้าย
      pData(CONST_OLD_DEPREC_ACCR) = pData(CONST_DEPREC_ACCR)
      pData(CONST_COST_EQUIP) = FormatNumber(gSaSc.SASDGetValue(rcode, "COST_EQUIP" & "[" & i & "]"), 2, True) 'มูลค่าสุทธิ
      pData(CONST_EQ_TYPE_CODE) = gSaSc.SASDGetValue(rcode, "EQ_TYPE_CODE" & "[" & i & "]") 'รหัสเครื่องจักร
      pData(CONST_EQ_CAP_CODE) = gSaSc.SASDGetValue(rcode, "EQ_CAP_CODE" & "[" & i & "]") 'รหัสสมรรถนะ
      pData(CONST_RENT_GROUP_CODE) = gSaSc.SASDGetValue(rcode, "RENT_GROUP_CODE" & "[" & i & "]") 'กลุ่มค่าเช่า
      
      pData(CONST_RENT_COND_CODE) = gSaSc.SASDGetValue(rcode, "RENT_COND_CODE" & "[" & i & "]")     'การคิดค่าเช่า
      pData(CONST_RENT_COND_NAME) = gSaSc.SASDGetValue(rcode, "RENT_COND_NAME" & "[" & i & "]")
      
      pData(CONST_DEPREC_CAL_DATE) = UserDateToThai(gSaSc.SASDGetValue(rcode, "DEPREC_CAL_DATE" & "[" & i & "]"))    'วันที่คำนวณค่าเสื่อม
      pData(CONST_TRANS_ID) = gSaSc.SASDGetValue(rcode, "TRANS_ID" & "[" & i & "]") 'รหัสการโอนย้ายเครื่องจักรกล
      If i = 0 Then
         mTRANS_ID = pData(CONST_TRANS_ID)
      End If
      pData(CONST_BUDGET_DOH_ID) = gSaSc.SASDGetValue(rcode, "BUDGET_DOH_ID" & "[" & i & "]") 'รหัสอ้างอิงหมายเลขเครื่องจักรนอกเงินทุน
      pData(CONST_EQ_CHECK_DIGIT) = gSaSc.SASDGetValue(rcode, "EQ_CHECK_DIGIT" & "[" & i & "]") 'รหัสตรวจสอบหมายเลขกรม
      pData(CONST_EQ_TYPE_NAME) = gSaSc.SASDGetValue(rcode, "EQ_TYPE_NAME" & "[" & i & "]")
      pData(CONST_EQ_CAP_NAME) = gSaSc.SASDGetValue(rcode, "EQ_CAP_NAME" & "[" & i & "]")
      pData(CONST_RENT_GROUP_NAME) = gSaSc.SASDGetValue(rcode, "RENT_GROUP_NAME" & "[" & i & "]")
      mArray.Add pData
   Next i

   mGridEX.Rebind
   
   LoadData_LstTransEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function
Private Function Format_Machine(ByVal pData As String, ByRef pCondition As String, Optional ByVal isIncludeSpace As Boolean = True) As String
On Error GoTo ErrHandle

If pCondition = gBudgetEquipType.NonGov_Code Then  'ในเงินทุน
   If Trim$(pData) <> "" Then
      If isIncludeSpace Then
         Format_Machine = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 4) & "-" & Mid(pData, 7, 2) & "-" & Mid(pData, 9, 1)
      Else
         Format_Machine = Replace(pData, "-", "")
      End If
   Else
      Format_Machine = gConstMachineFormat9
   End If
Else 'นอกเงินทุน
   If Trim$(pData) <> "" Then
      If isIncludeSpace Then
         Format_Machine = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 4) & "-" & Mid(pData, 7, 2)
      Else
         Format_Machine = Replace(pData, "-", "")
      End If
   Else
      Format_Machine = gConstMachineFormat8
   End If
End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_Machine")
   Err.Raise gErrhandler.LastErrNo, "Format_Machine", gErrhandler.LastErrMsg
End Function

Private Function Format_DohId(ByVal pData As String, Optional ByVal isIncludeSpace As Boolean = True) As String
On Error GoTo ErrHandle

   '*******ห้ามมีการแก้ใข เนื่องจากให้เฉพาะหน้านี้เท่านั้น***********
 'นอกเงินทุน
   If pData <> "" Then
      If isIncludeSpace Then
         '"##-#####-####-##"
         Format_DohId = Mid(pData, 1, 2) & "-" & Mid(pData, 3, 5) & "-" & Mid(pData, 8, 4) & "-" & Mid(pData, 12, 2)
      Else
         Format_DohId = Replace(pData, "-", "")
      End If
   Else
      Format_DohId = gConstMachineFormat8
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Format_DohId")
   Err.Raise gErrhandler.LastErrNo, "Format_DohId", gErrhandler.LastErrMsg
End Function
Private Function Validate_MskDoh_id(ByVal MskEd As MaskEdBox, Optional isRequire As Boolean = True, Optional ByVal pCaption1 = "", Optional ByVal pCaption2 = "") As Boolean
On Error GoTo ErrHandle
 Dim sFormat As String
 Dim intLenght As Integer
 
   Validate_MskDoh_id = False
   
   sFormat = mConstMachineFormat13
   intLenght = 13
   
   If Not isRequire Then
      If MskEd.Text = sFormat Then Validate_MskDoh_id = True: GoTo BEFORE_EXIT
   Else
      If MskEd.Text = sFormat Then
        Call GetResMsg(0, GetMsg(Missing_Data, pCaption1), , vbExclamation, MSG_TITLE_EXCLAMATION)
        GoTo BEFORE_EXIT
      End If
   End If
   
   If Len(Replace(Replace(MskEd.Text, "-", ""), "_", "")) < intLenght Then
     Call GetResMsg(0, GetMsg(Invalid_Data, pCaption1, pCaption2), , vbExclamation, MSG_TITLE_EXCLAMATION)
     GoTo BEFORE_EXIT
   Else
     Validate_MskDoh_id = True
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Validate_MskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "Validate_MskDoh_id", gErrhandler.LastErrMsg
End Function
Private Sub cboRent_Change()
On Error GoTo ErrHandle
   cboRent.listindex = -1
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cboRent_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub
Private Function CboRend_intoText(ByRef sData As String, Optional isRequest As Boolean = True) As String
On Error GoTo ErrHandle
Dim i As Long

   If cboRent.ListCount = 0 Then
      GoTo BEFORE_EXIT
   End If
   If isRequest Then
      For i = 0 To UBound(mCboRent)
         If mCboRent(i, 0) = sData Then
            CboRend_intoText = mCboRent(i, 1)
            cboRent.listindex = i
            GoTo BEFORE_EXIT
         End If
      Next i
      CboRend_intoText = sData
      cboRent.listindex = -1
   Else
      CboRend_intoText = mCboRent(sData)
   End If

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "CheckcboMoneyintoText")
   Err.Raise gErrhandler.LastErrNo, "CheckcboMoneyintoText", gErrhandler.LastErrMsg
End Function
Private Function LoadCboRent() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim pData(1) As String
Dim i As Long

   LoadCboRent = False

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E2_LstRentCond", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E2_LstRentCond" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E2_LstRentCond", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   If Not SASDShow_Return_Get(gSaSc, rcode, , , False) Then GoTo BEFORE_EXIT
   sData = gSaSc.SASDGetValue(rcode, "ROWS")
   RowCount = val(sData)
   If RowCount = 0 Then GoTo BEFORE_EXIT
   cboRent.Clear
   Erase mCboRent
   ReDim mCboRent(RowCount - 1, 1) As String
   For i = 0 To RowCount - 1
      mCboRent(i, 0) = SASDGetValue_Array(gSaSc, rcode, "RENT_COND_CODE", i)
      mCboRent(i, 1) = SASDGetValue_Array(gSaSc, rcode, "RENT_COND_NAME", i)
      pData(0) = SASDGetValue_Array(gSaSc, rcode, "RENT_COND_NAME", i)
      Call cboRent.AddItem(pData(0), i)
   Next i
   
   LoadCboRent = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadCboRent")
   Err.Raise gErrhandler.LastErrNo, "LoadCboRent", gErrhandler.LastErrMsg
End Function
Private Function SetCombo() As Boolean
On Error GoTo ErrHandle

   SetCombo = False
   Call LoadCboRent
   SetCombo = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetCombo")
   Err.Raise gErrhandler.LastErrNo, "SetCombo", gErrhandler.LastErrMsg
End Function
Private Sub Grid_Detail_Add()
On Error GoTo ErrHandle
Dim pData() As String

   ReDim pData(CONST_COL_COUNT - 1) As String
      If mArray.ItemCount = 0 Then
         pData(CONST_COUNT) = 1
      Else
         pData(CONST_COUNT) = val(mArray.data(mArray.ItemCount, CONST_COUNT)) + 1
      End If
      
      pData(CONST_BUDGET_DOH_NO) = mskDoh_id_13.Text
      pData(CONST_FUND_DOH_NO) = mskDoh_id_9.Text
      pData(CONST_COST) = txtPrice.Text
      pData(CONST_ECO_LIFE_MOF) = txtAge.Text
      pData(CONST_ECO_LIFE_USED) = txtAge_use.Text
      pData(CONST_DEPREC_ACCR) = txtDeprec_accr.Text
      pData(CONST_OLD_DEPREC_ACCR) = txtDeprec_accr.Text
      pData(CONST_COST_EQUIP) = txtTotal_price.Text
      
      pData(CONST_EQ_TYPE_CODE) = txtEng_id.Text
      pData(CONST_EQ_TYPE_NAME) = txtEng_name.Text
      pData(CONST_EQ_CAP_CODE) = txtCap_id.Text
      pData(CONST_EQ_CAP_NAME) = txtCap_name.Text
      pData(CONST_RENT_GROUP_CODE) = txtRent_id.Text
      pData(CONST_RENT_GROUP_NAME) = txtRent_name.Text
      
      pData(CONST_RENT_COND_CODE) = mCboRent(cboRent.listindex, 0)
      pData(CONST_RENT_COND_NAME) = cboRent.Text
      
      pData(CONST_DEPREC_CAL_DATE) = mskDate(2).Text
      pData(CONST_EQ_TYPE_NAME) = txtEng_name.Text
      pData(CONST_EQ_CAP_NAME) = txtCap_name.Text
      pData(CONST_RENT_GROUP_NAME) = txtRent_name.Text
      
      If iMode = edit Then
         pData(CONST_TRANS_ID) = mTRANS_ID
      Else
         pData(CONST_TRANS_ID) = ""
      End If
      
      pData(CONST_BUDGET_DOH_ID) = mGetData.DOH_ID
      pData(CONST_EQ_CHECK_DIGIT) = ""

      mArray.Add pData
      
   mGridEX.Rebind

'   sRow = mArray.FindItem(1, mArray.Data(, CONST_COUNT))
'   GridData.Row = sRow

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Grid_Detail_Add")
   Err.Raise gErrhandler.LastErrNo, "Grid_Detail_Add", gErrhandler.LastErrMsg
End Sub

Private Sub Grid_Detail_Edit()
On Error GoTo ErrHandle
Dim pData() As String

      mArray(GridData.RowIndex(GridData.row), CONST_BUDGET_DOH_NO) = mskDoh_id_13.Text
      mArray(GridData.RowIndex(GridData.row), CONST_FUND_DOH_NO) = mskDoh_id_9.Text
      mArray(GridData.RowIndex(GridData.row), CONST_COST) = txtPrice.Text
      mArray(GridData.RowIndex(GridData.row), CONST_ECO_LIFE_MOF) = txtAge.Text
      mArray(GridData.RowIndex(GridData.row), CONST_ECO_LIFE_USED) = txtAge_use.Text
      mArray(GridData.RowIndex(GridData.row), CONST_DEPREC_ACCR) = txtDeprec_accr.Text
      mArray(GridData.RowIndex(GridData.row), CONST_COST_EQUIP) = txtTotal_price.Text
      
      mArray(GridData.RowIndex(GridData.row), CONST_EQ_TYPE_CODE) = txtEng_id.Text
      If Trim$(txtEng_id.Text) = Trim$(mEQ_TYPE_CODE_OLD) Then txtEng_name.Text = mEQ_TYPE_NAME_OLD
      mArray(GridData.RowIndex(GridData.row), CONST_EQ_TYPE_NAME) = txtEng_name.Text
      
      mArray(GridData.RowIndex(GridData.row), CONST_EQ_CAP_CODE) = txtCap_id.Text
      If Trim$(txtCap_id.Text) = Trim$(mEQ_CAP_CODE_OLD) Then txtCap_name.Text = mEQ_CAP_NAME_OLD
      mArray(GridData.RowIndex(GridData.row), CONST_EQ_CAP_NAME) = txtCap_name.Text
      
      mArray(GridData.RowIndex(GridData.row), CONST_RENT_GROUP_CODE) = txtRent_id.Text
      If Trim$(txtRent_id.Text) = Trim$(mRENT_GROUP_CODE_OLD) Then txtRent_name.Text = mRENT_GROUP_NAME_OLD
      mArray(GridData.RowIndex(GridData.row), CONST_RENT_GROUP_NAME) = txtRent_name.Text
      
      If cboRent.listindex = -1 Then
         mArray(GridData.RowIndex(GridData.row), CONST_RENT_COND_CODE) = mRENT_COND_CODE
         mArray(GridData.RowIndex(GridData.row), CONST_RENT_COND_NAME) = cboRent.Text
      Else
         mArray(GridData.RowIndex(GridData.row), CONST_RENT_COND_CODE) = mCboRent(cboRent.listindex, 0)
         mArray(GridData.RowIndex(GridData.row), CONST_RENT_COND_NAME) = cboRent.Text
      End If
      
      mArray(GridData.RowIndex(GridData.row), CONST_DEPREC_CAL_DATE) = mskDate(2).Text
'      mArray(GridData.RowIndex(GridData.Row), CONST_TRANS_ID) = ""
'      mArray(GridData.RowIndex(GridData.Row), CONST_BUDGET_DOH_ID) = ""
'      mArray(GridData.RowIndex(GridData.Row), CONST_EQ_CHECK_DIGIT) = ""
      mArray(GridData.RowIndex(GridData.row), CONST_EQ_TYPE_NAME) = txtEng_name.Text
      mArray(GridData.RowIndex(GridData.row), CONST_EQ_CAP_NAME) = txtCap_name.Text
      mArray(GridData.RowIndex(GridData.row), CONST_RENT_GROUP_NAME) = txtRent_name.Text

         
   mGridEX.Rebind

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Grid_Detail_Edit")
   Err.Raise gErrhandler.LastErrNo, "Grid_Detail_Edit", gErrhandler.LastErrMsg
End Sub

Private Sub Check_GridData()
On Error GoTo ErrHandle

   If Not mArray Is Nothing Then
      If mArray.ItemCount > 0 Then
         mskDate(1).enabled = False
         cmdDate(1).enabled = False
         Call SetEnabled_Detail(False)
         mskDoh_id_13.enabled = True
         cmdDoh_id.enabled = True
      Else
         mskDate(1).enabled = True
         cmdDate(1).enabled = True
         cmdEdit_Grid.enabled = False
         cmdDel_Grid.enabled = False
         Call SetEnabled_Detail
         If iMode = Add Then
            mskDoh_id_13.enabled = False
            cmdDoh_id.enabled = False
         End If
      End If
   End If

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Check_GridData")
   Err.Raise gErrhandler.LastErrNo, "Check_GridData", gErrhandler.LastErrMsg
End Sub
Private Function ValidateData_Detail()
On Error GoTo ErrHandle
Dim i As Long
Dim sRow As Long

   ValidateData_Detail = False
      
   If Not ValidateMskDoh_id Then GoTo BEFORE_EXIT
   If Not LoadData_GetTransEquip(False) Then
      mLock.UnlockUI
      If mskDoh_id_13.enabled Then mskDoh_id_13.SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not ModeEdit_Detail Then
      If mArray.ItemCount > 0 Then
         For i = 1 To mArray.ItemCount
            If mArray.data(i, CONST_BUDGET_DOH_NO) = Trim$(mskDoh_id_13.Text) Then
               Call GetResMsg(0, "ข้อมูลหมายเลขรหัสกรมไม่ถูกต้อง เนื่องจากได้มีการบันทึกไปแล้ว", , vbExclamation, MSG_TITLE_EXCLAMATION)
               GridData.row = i
               If GridData.enabled Then GridData.SetFocus
               GoTo BEFORE_EXIT
            End If
         Next
      End If
   End If
   
   If mskDate(2).Text = "__/__/____" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label11.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If mskDate(2).enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date_MaskEd(mskDate(2), Label11.Caption, True) Then
      mLock.UnlockUI
      If mskDate(2).enabled Then mskDate(2).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDeprec_accr.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label1.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDeprec_accr.enabled Then txtDeprec_accr.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Trim$(txtDeprec_accr.Text) <> "" Then
      If Not CheckNumberFloating(txtDeprec_accr.Text, gConstFormat_16Digit) Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label1.Caption, " [ตัวเลขทศนิยม 14,2]"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDeprec_accr.enabled Then txtDeprec_accr.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

'   If Not IsNumeric(txtDeprec_accr.Text) Then
'      Call GetResMsg(0, GetMsg(Invalid_Data, Label1.Caption, , "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      If txtDeprec_accr.Enabled Then txtDeprec_accr.SetFocus
'      GoTo BEFORE_EXIT
'   End If
   
   If Trim$(txtPrice.Text) <> "" And Trim$(txtDeprec_accr.Text) <> "" Then
      If val(Format_Number(Trim$(txtDeprec_accr.Text), 2, False)) > val(Format_Number(Trim$(txtPrice.Text), 2, False)) Then
         Call GetResMsg(0, "ข้อมูลค่าเสื่อมสะสมไม่ถูกต้อง เนื่องจากมากว่าราคาที่ซื้อมา", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDeprec_accr.enabled Then txtDeprec_accr.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   If ModeEdit_Detail Then
      If val(Format_Number(Trim$(txtDeprec_accr.Text), 2, False)) < val(Format_Number(Trim$(mArray.data(GridData.RowIndex(GridData.row), CONST_OLD_DEPREC_ACCR)), 2, False)) Then
         Call GetResMsg(0, "ข้อมูลค่าเสื่อมสะสมไม่ถูกต้อง เนื่องจากต่ำกว่าค่าเสื่อมสะสมเดิม", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDeprec_accr.enabled Then txtDeprec_accr.SetFocus
         GoTo BEFORE_EXIT
      End If
   Else
      If val(Format_Number(Trim$(txtDeprec_accr.Text), 2, False)) < val(Format_Number(Trim$(mGetData.OLD_DEPREC_ACCR), 2, False)) Then
         Call GetResMsg(0, "ข้อมูลค่าเสื่อมสะสมไม่ถูกต้อง เนื่องจากต่ำกว่าค่าเสื่อมสะสมเดิม", , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If txtDeprec_accr.enabled Then txtDeprec_accr.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If
   
   If Not ValidateEng_id Then GoTo BEFORE_EXIT    'รหัสเครื่องจักร
   If Not ValidateCap_id Then GoTo BEFORE_EXIT   'รหัสสมรรถนะ
   If Not ValidateRent_id Then GoTo BEFORE_EXIT   'รหัสสมรรถนะ

   If Trim$(cboRent.listindex) = -1 And Trim$(cboRent.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label22.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cboRent.enabled Then cboRent.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If cboRent.ListCount <> 0 Then
      For i = 0 To UBound(mCboRent)
         If mCboRent(i, 1) = cboRent.Text Then
            cboRent.Text = mCboRent(i, 1)
            cboRent.listindex = i
            Exit For
         End If
      Next i
   End If
   
   If Trim$(cboRent.Text) <> Trim$(mRENT_COND_CODE) Then
      If Trim$(cboRent.listindex) = -1 And Trim$(cboRent.Text) <> "" Then
         Call GetResMsg(0, GetMsg(Invalid_Data, Label22.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
         mLock.UnlockUI
         If cboRent.enabled Then cboRent.SetFocus
         GoTo BEFORE_EXIT
      End If
   End If

   ValidateData_Detail = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData_Detail")
   Err.Raise gErrhandler.LastErrNo, "ValidateData_Detail", gErrhandler.LastErrMsg
End Function
Private Function ValidateMskDoh_id() As Boolean
On Error GoTo ErrHandle

   ValidateMskDoh_id = False
   
   If Not Validate_MskDoh_id(mskDoh_id_13, True, Label41.Caption) Then
      mLock.UnlockUI
      If mskDoh_id_13.enabled Then mskDoh_id_13.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateMskDoh_id = True

BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateMskDoh_id")
   Err.Raise gErrhandler.LastErrNo, "ValidateMskDoh_id", gErrhandler.LastErrMsg
End Function
Private Function ValidateData()
On Error GoTo ErrHandle
Dim i As Long

   ValidateData = False
   
   If Trim$(txtDoc_NO.Text) = "" Then
      Call GetResMsg(0, GetMsg(Missing_Data, Label8.Caption), , vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If txtDoc_NO.enabled Then txtDoc_NO.SetFocus
      GoTo BEFORE_EXIT
   End If
   
   If Not Validate_Date(mskDate(0).Text, True, , Label7.Caption) Then
      mLock.UnlockUI
      If mskDate(0).enabled Then mskDate(0).SetFocus
      GoTo BEFORE_EXIT
   End If

   If Not Validate_Date(mskDate(1).Text, True, , Label9.Caption, , False) Then
     mLock.UnlockUI
      If mskDate(1).enabled Then mskDate(1).SetFocus
      GoTo BEFORE_EXIT
   End If

   If mArray.ItemCount <= 0 Then
      Call MsgBox("กรุณาระบุข้อมูลรายละเอียดการโอนย้ายสังกัดของเครื่องจักรกล อย่างน้อย 1 รายการ", vbExclamation, MSG_TITLE_EXCLAMATION)
      mLock.UnlockUI
      If cmdAdd_Grid.enabled Then cmdAdd_Grid.SetFocus
      GoTo BEFORE_EXIT
   End If
   

   ValidateData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function
Private Function DeleteData() As Boolean
On Error GoTo ErrHandle
Dim sData As String
Dim pSASD As Long
Dim rcode As Long
Dim sTRANS_ID As String

DeleteData = False

   
   sTRANS_ID = Trim$(mTRANS_ID)

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TRANS_ID", sTRANS_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT
   
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
'   rcode = gSASc.CallService("E1_DelTransEquip", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_DELETE_FAIL, , "E1_DelTransEquip" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_DelTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Delete(gSaSc, rcode) Then GoTo BEFORE_EXIT

DeleteData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "DeleteData")
   Err.Raise gErrhandler.LastErrNo, "DeleteData", gErrhandler.LastErrMsg
End Function
Private Function LoadData_GetTransEquip(Optional bLodaData As Boolean = True) As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim RowCount As Long
Dim sData As String
Dim sDoh_No As String: Dim sAPPR_DATE As String: Dim sBUDGET_YEAR As String
Dim pCode As String: Dim pMsg As String: Dim pMsgDetail As String
Dim i As Long

   LoadData_GetTransEquip = False
   sDoh_No = Format_DohId(Trim$(mskDoh_id_13.Text), False)
   sDoh_No = Replace(sDoh_No, Mid(sDoh_No, 3, 5), "")
   sAPPR_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))
   sAPPR_DATE = Mid$(sAPPR_DATE, 1, 4)
   sBUDGET_YEAR = GetBudgetYear(Trim$(mskDate(1).Text))
   
   pSASD = gSaSc.SASDAlloc

   'input Data
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOH_NO", sDoh_No) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_DATE", sAPPR_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT

'   rcode = gSASc.CallService("E1_GetTransEquip", pSASD, 60)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_LOAD_FAIL, , "E1_GetTransEquip" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_GetTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
      pCode = SASDGetValue(gSaSc, rcode, "RET_CODE")
      pMsg = SASDGetValue(gSaSc, rcode, "RET_MSG")
      pMsgDetail = SASDGetValue(gSaSc, rcode, "RET_MSG_TH")
   
      If pCode <> 0 Then
         If pCode = RET_DATA_NOT_FOUND Then
            gDetail = pMsg
            Call MsgBox(GetMsg(No_Data_Found, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION)
         ElseIf pCode = RET_INVALID_PRECONDITION Then ' 1005
            gDetail = pMsg
            Call MsgBox(GetMsg(Load_Data_Fail, pMsgDetail), vbExclamation, MSG_TITLE_EXCLAMATION)
            GoTo BEFORE_EXIT
         Else
            gDetail = pMsg
            Call MsgBox(GetMsg(Load_Data_Fail) + pMsgDetail, vbExclamation, MSG_TITLE_EXCLAMATION)
         End If
         GoTo BEFORE_EXIT
      End If

   'Output Data
   If bLodaData Then
      mGetData.DOH_ID = SASDGetValue(gSaSc, rcode, "DOH_ID")
      mGetData.DOH_NO = SASDGetValue(gSaSc, rcode, "DOH_NO")
   '   mGetData.DOH_ID = SASDGetValue(gSASc, rcode, "B_DOH_NO")
      mskDoh_id_13.Text = Format_DohId(SASDGetValue(gSaSc, rcode, "B_DOH_NO"))
      txtPrice.Text = Format_Number(SASDGetValue(gSaSc, rcode, "COST"), 2, True)
      If SASDGetValue(gSaSc, rcode, "DEPREC_CAL_DATE") <> "" Then
         mskDate(2).Text = UserDateToThai(SASDGetValue(gSaSc, rcode, "DEPREC_CAL_DATE"))
      End If
      txtDeprec_accr.Text = Format_Number(SASDGetValue(gSaSc, rcode, "DEPREC_ACCR"), 2, True)
      mGetData.OLD_DEPREC_ACCR = Format_Number(SASDGetValue(gSaSc, rcode, "DEPREC_ACCR"), 2, True)
      mskDoh_id_9.Text = Format_Machine(SASDGetValue(gSaSc, rcode, "FUND_DOH_NO"), "F")
      txtEng_id.Text = SASDGetValue(gSaSc, rcode, "EQ_TYPE_CODE")
      txtEng_name.Text = SASDGetValue(gSaSc, rcode, "EQ_TYPE_NAME")
      txtCap_id.Text = SASDGetValue(gSaSc, rcode, "EQ_CAP_CODE")
      txtCap_name.Text = SASDGetValue(gSaSc, rcode, "EQ_CAP_NAME")
      txtRent_id.Text = SASDGetValue(gSaSc, rcode, "RENT_GROUP_CODE")
      txtRent_name.Text = SASDGetValue(gSaSc, rcode, "RENT_GROUP_NAME")
      txtTotal_price.Text = Format_Number(SASDGetValue(gSaSc, rcode, "COST_EQUIP"), 2, True)
      txtAge.Text = SASDGetValue(gSaSc, rcode, "ECO_LIFE_MOF")
      'mco = SASDGetValue(gSASc, rcode, "RENT_COND_CODE")
      cboRent.Text = SASDGetValue(gSaSc, rcode, "RENT_COND_NAME")
      txtAge_use.Text = SASDGetValue(gSaSc, rcode, "ECO_LIFE")
   End If
   
   LoadData_GetTransEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData_GetTransEquip")
   Err.Raise gErrhandler.LastErrNo, "LoadData_GetTransEquip", gErrhandler.LastErrMsg
End Function
Private Function InsertData() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

InsertData = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_InsVarData(pSASD) Then GoTo BEFORE_EXIT

   If Not CallService(gSaSc, "E1_InsTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

InsertData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function
Private Function Input_InsVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sROWS As String: Dim sCOLUMNS As String: Dim sDOC_NO As String
Dim sDOC_DATE As String: Dim sAPPR_DATE As String: Dim sTRANS_ID As String
Dim sBUDGET_DOH_ID As String: Dim sFUND_DOH_NO As String: Dim sCOST As String
Dim sECO_LIFE_MOF As String: Dim sECO_LIFE_USED As String: Dim sEQ_TYPE_CODE As String
Dim sEQ_CAP_CODE As String: Dim sRENT_GROUP_CODE As String: Dim sRENT_COND_CODE As String
Dim sDEPREC_ACCR As String: Dim sDEPREC_CAL_DATE As String
Dim k As Long
Dim i As Long

Input_InsVarData = False

   sROWS = 0
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   For i = 1 To mArray.ItemCount
   
      sTRANS_ID = Trim$(mArray.data(i, CONST_TRANS_ID))
      sBUDGET_DOH_ID = Trim$(mArray.data(i, CONST_BUDGET_DOH_ID))
      sFUND_DOH_NO = Format_Machine(Trim$(mArray.data(i, CONST_FUND_DOH_NO)), "F", False)
      sCOST = Format_Number(Trim$(mArray.data(i, CONST_COST)), , False)
      sECO_LIFE_MOF = Trim$(mArray.data(i, CONST_ECO_LIFE_MOF))
      sECO_LIFE_USED = Trim$(mArray.data(i, CONST_ECO_LIFE_USED))
      sEQ_TYPE_CODE = Trim$(mArray.data(i, CONST_EQ_TYPE_CODE))
      sEQ_CAP_CODE = Trim$(mArray.data(i, CONST_EQ_CAP_CODE))
      sRENT_GROUP_CODE = Trim$(mArray.data(i, CONST_RENT_GROUP_CODE))
      
      sRENT_COND_CODE = Trim$(mArray.data(i, CONST_RENT_COND_CODE))

      
      'sRENT_COND_CODE = Trim$(mArray.Data(i, CONST_RENT_COND_CODE))
      sDEPREC_ACCR = Format_Number(Trim$(mArray.data(i, CONST_DEPREC_ACCR)), , False)
      sDEPREC_CAL_DATE = DateDMY2YMD(Trim$(mArray.data(i, CONST_DEPREC_CAL_DATE)))
      
      If Trim$(sTRANS_ID) <> "" Then
         If Not SASDAddVar_Array(gSaSc, pSASD, "TRANS_ID", sTRANS_ID, sROWS) Then GoTo BEFORE_EXIT
      End If
      If Not SASDAddVar_Array(gSaSc, pSASD, "BUDGET_DOH_ID", sBUDGET_DOH_ID, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "FUND_DOH_NO", sFUND_DOH_NO, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "COST", sCOST, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ECO_LIFE_MOF", sECO_LIFE_MOF, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "ECO_LIFE_USED", sECO_LIFE_USED, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_GROUP_CODE", sRENT_GROUP_CODE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "RENT_COND_CODE", sRENT_COND_CODE, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DEPREC_ACCR", sDEPREC_ACCR, sROWS) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "DEPREC_CAL_DATE", sDEPREC_CAL_DATE, sROWS) Then GoTo BEFORE_EXIT

      sROWS = sROWS + 1
      
   Next i

   sDOC_NO = Trim$(txtDoc_NO.Text)
   sDOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
   sAPPR_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))

   If Not SASDAddVar(gSaSc, pSASD, "DOC_NO", sDOC_NO) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "APPR_DATE", sAPPR_DATE) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT", sROWS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT

   Input_InsVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_InsVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_InsVarData", gErrhandler.LastErrMsg
End Function
Private Function ApprTransEquip() As Boolean
On Error GoTo ErrHandle
Dim pSASD As Long
Dim rcode As Long
Dim sData As String

ApprTransEquip = False

   pSASD = gSaSc.SASDAlloc

   'Input Data
   If Not Input_ApprVarData(pSASD) Then GoTo BEFORE_EXIT
   ' ' If Not AddEXtra_Var(gSASc, pSASD) Then GoTo BEFORE_EXIT
   
'   rcode = gSASc.CallService("E1_ApprTransEquip", pSASD, 360)
'
'   If rcode <= 0 Then
'      Call GetResMsg(ERR_CODE_ADD_FAIL, , "E1_ApprTransEquip" & " " & gSASc.GetLastError, vbCritical, MSG_TITLE_CRITICAL)
'      GoTo BEFORE_EXIT
'   End If
   If Not CallService(gSaSc, "E1_ApprTransEquip", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION + 100, Run_Data_Fail) Then GoTo BEFORE_EXIT

   'Check data
   If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT

ApprTransEquip = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "InsertData")
   Err.Raise gErrhandler.LastErrNo, "InsertData", gErrhandler.LastErrMsg
End Function
Private Function Input_ApprVarData(ByVal pSASD As Long) As Boolean
On Error GoTo ErrHandle
Dim sROWS As String: Dim sCOLUMNS As String: Dim sDOC_NO As String
Dim sDOC_DATE As String: Dim sAPPR_DATE As String: Dim sTRANS_ID As String
Dim sBUDGET_DOH_ID As String: Dim sFUND_DOH_NO As String: Dim sCOST As String
Dim sECO_LIFE_MOF As String: Dim sECO_LIFE_USED As String: Dim sEQ_TYPE_CODE As String
Dim sEQ_CAP_CODE As String: Dim sRENT_GROUP_CODE As String: Dim sRENT_COND_CODE As String
Dim sDEPREC_ACCR As String: Dim sDEPREC_CAL_DATE As String
Dim k As Long: Dim sBUDGET_DOH_NO As String: Dim sEQ_CHECK_DIGIT As String
Dim i As Long

Input_ApprVarData = False

   sROWS = 0

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
'   For i = 1 To mArray.ItemCount

'      sTRANS_ID = Trim$(mArray.Data(i, CONST_TRANS_ID))
'      sBUDGET_DOH_ID = Trim$(mArray.Data(i, CONST_BUDGET_DOH_ID))
'      sBUDGET_DOH_NO = Format_DohId(Trim$(mArray.Data(i, CONST_BUDGET_DOH_NO)), False)
'      sFUND_DOH_NO = Format_Machine(Trim$(mArray.Data(i, CONST_FUND_DOH_NO)), "F", False)
'      sEQ_CHECK_DIGIT = Trim$(mArray.Data(i, CONST_EQ_CHECK_DIGIT))
'      'sCOST = Format_Number(Trim$(mArray.Data(i, CONST_COST)), , False)
'      sECO_LIFE_MOF = Trim$(mArray.Data(i, CONST_ECO_LIFE_MOF))
'      sECO_LIFE_USED = Trim$(mArray.Data(i, CONST_ECO_LIFE_USED))
'      sEQ_TYPE_CODE = Trim$(mArray.Data(i, CONST_EQ_TYPE_CODE))
'      sEQ_CAP_CODE = Trim$(mArray.Data(i, CONST_EQ_CAP_CODE))
'      sRENT_GROUP_CODE = Trim$(mArray.Data(i, CONST_RENT_GROUP_CODE))
'
'      For k = 0 To UBound(mCboRent)
'         If mCboRent(k, 1) = Trim$(mArray.Data(i, CONST_RENT_COND_CODE)) Then
'            sRENT_COND_CODE = mCboRent(i, 0)
'            Exit For
'         End If
'      Next k
      
'      sDEPREC_ACCR = Format_Number(Trim$(mArray.Data(i, CONST_DEPREC_ACCR)), , False)
'      sDEPREC_CAL_DATE = DateDMY2YMD(Trim$(mArray.Data(i, CONST_DEPREC_CAL_DATE)))
      
'      If Trim$(sTRANS_ID) <> "" Then
'         If Not SASDAddVar_Array(gSASc, pSASD, "TRANS_ID", sTRANS_ID, sROWS) Then GoTo BEFORE_EXIT
'      End If
'      If Not SASDAddVar_Array(gSASc, pSASD, "BUDGET_DOH_ID", sBUDGET_DOH_ID, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "BUDGET_DOH_NO", sBUDGET_DOH_NO, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "FUND_DOH_NO", sFUND_DOH_NO, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_CHECK_DIGIT", sEQ_CHECK_DIGIT, sROWS) Then GoTo BEFORE_EXIT
'
'      'If Not SASDAddVar_Array(gSASc, pSASD, "COST", sCOST, sROWS) Then GoTo BEFORE_EXIT
'
'      If Not SASDAddVar_Array(gSASc, pSASD, "ECO_LIFE_MOF", sECO_LIFE_MOF, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "ECO_LIFE_USED", sECO_LIFE_USED, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_TYPE_CODE", sEQ_TYPE_CODE, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "EQ_CAP_CODE", sEQ_CAP_CODE, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_GROUP_CODE", sRENT_GROUP_CODE, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "RENT_COND_CODE", sRENT_COND_CODE, sROWS) Then GoTo BEFORE_EXIT

'      If Not SASDAddVar_Array(gSASc, pSASD, "DEPREC_ACCR", sDEPREC_ACCR, sROWS) Then GoTo BEFORE_EXIT
'      If Not SASDAddVar_Array(gSASc, pSASD, "DEPREC_CAL_DATE", sDEPREC_CAL_DATE, sROWS) Then GoTo BEFORE_EXIT

'      sROWS = sROWS + 1
'
'   Next i

'   sDoc_No = Trim$(txtDoc_no.Text)
'   sDOC_DATE = DateDMY2YMD(Trim$(mskDate(0).Text))
'   sAPPR_DATE = DateDMY2YMD(Trim$(mskDate(1).Text))
'   If Not SASDAddVar(gSASc, pSASD, "DOC_NO", sDoc_No) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "DOC_DATE", sDOC_DATE) Then GoTo BEFORE_EXIT
'   If Not SASDAddVar(gSASc, pSASD, "APPR_DATE", sAPPR_DATE) Then GoTo BEFORE_EXIT
   
   sTRANS_ID = Trim$(mTRANS_ID)
   If Trim$(sTRANS_ID) <> "" Then
      If Not SASDAddVar(gSaSc, pSASD, "TRANS_ID", sTRANS_ID) Then GoTo BEFORE_EXIT
   End If
   
   
'   If Not SASDAddVar(gSASc, pSASD, "ROWS", sROWS) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_EQUIP_TYPE", BUDGET_EQUIP_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_ID", Org_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ORG_CENTER", Org_Center) Then GoTo BEFORE_EXIT

   Input_ApprVarData = True
   
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Input_ApprVarData")
   Err.Raise gErrhandler.LastErrNo, "Input_ApprVarData", gErrhandler.LastErrMsg
End Function
Private Sub SetButton_HaveData()
On Error GoTo ErrHandle



BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetButton_HaveData")
   Err.Raise gErrhandler.LastErrNo, "SetButton_HaveData", gErrhandler.LastErrMsg
End Sub
