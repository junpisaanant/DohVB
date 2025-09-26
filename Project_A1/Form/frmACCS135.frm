VERSION 5.00
Object = "{E684D8A3-716C-4E59-AA94-7144C04B0074}#1.1#0"; "GridEX20.ocx"
Begin VB.Form frmACCS135 
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   7275
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11850
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   7275
   ScaleWidth      =   11850
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdDelete 
      Caption         =   "ลบ"
      Height          =   375
      Left            =   2760
      TabIndex        =   63
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdAdd 
      Caption         =   "เพิ่ม"
      Height          =   375
      Left            =   0
      TabIndex        =   26
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdEdit 
      Caption         =   "แก้ไข"
      Height          =   375
      Left            =   1380
      TabIndex        =   25
      Top             =   6740
      Width           =   1335
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00FFFFFF&
      Height          =   6795
      Left            =   0
      TabIndex        =   3
      Top             =   -90
      Width           =   11715
      Begin VB.Frame Frame6 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   0  'None
         Enabled         =   0   'False
         Height          =   435
         Left            =   120
         TabIndex        =   14
         Top             =   6240
         Width           =   11475
         Begin EMS.SmartTextBox txtCreateUser 
            Height          =   315
            Left            =   660
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtCreateDate 
            Height          =   315
            Left            =   3480
            TabIndex        =   16
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateUser 
            Height          =   315
            Left            =   6420
            TabIndex        =   17
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtUpdateDate 
            Height          =   315
            Left            =   9600
            TabIndex        =   18
            TabStop         =   0   'False
            Top             =   60
            Width           =   1875
            _ExtentX        =   3307
            _ExtentY        =   556
            Alignment       =   2
            BorderStyle     =   0
            BorderColor     =   14737632
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้ปรับปรุง"
            Height          =   195
            Left            =   5700
            TabIndex        =   22
            Top             =   60
            Width           =   675
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่ปรับปรุง"
            Height          =   195
            Left            =   8640
            TabIndex        =   21
            Top             =   60
            Width           =   885
         End
         Begin VB.Label Label48 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "วันที่สร้าง"
            Height          =   195
            Left            =   2820
            TabIndex        =   20
            Top             =   60
            Width           =   645
         End
         Begin VB.Label Label49 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ผู้สร้าง"
            Height          =   195
            Left            =   120
            TabIndex        =   19
            Top             =   60
            Width           =   435
         End
      End
      Begin VB.Frame Frame4 
         BackColor       =   &H00FFFFFF&
         Height          =   2565
         Left            =   90
         TabIndex        =   4
         Top             =   3660
         Width           =   11535
         Begin VB.CommandButton cmdEditList 
            Caption         =   "แก้ไขรายการ"
            Height          =   375
            Left            =   9960
            TabIndex        =   33
            Top             =   180
            Width           =   1455
         End
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   4
            Left            =   960
            TabIndex        =   5
            Top             =   960
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   7
            Left            =   960
            TabIndex        =   6
            Top             =   1350
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   10
            Left            =   960
            TabIndex        =   7
            Top             =   1740
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   1
            Left            =   960
            TabIndex        =   28
            Top             =   570
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtList 
            Height          =   315
            Left            =   960
            TabIndex        =   31
            TabStop         =   0   'False
            Top             =   180
            Width           =   7665
            _ExtentX        =   13520
            _ExtentY        =   556
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   5
            Left            =   3960
            TabIndex        =   34
            Top             =   960
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   8
            Left            =   3960
            TabIndex        =   35
            Top             =   1350
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   11
            Left            =   3960
            TabIndex        =   36
            Top             =   1740
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   2
            Left            =   3960
            TabIndex        =   43
            Top             =   570
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   6
            Left            =   6840
            TabIndex        =   46
            Top             =   960
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   9
            Left            =   6840
            TabIndex        =   47
            Top             =   1350
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   12
            Left            =   6840
            TabIndex        =   48
            Top             =   1740
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtMonth 
            Height          =   315
            Index           =   3
            Left            =   6840
            TabIndex        =   55
            Top             =   570
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableBackColor=   16777215
            DisableForeColor=   0
            InputStyle      =   2
            MaxValue        =   9999999999999.99
            MaxLength       =   20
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
         Begin EMS.SmartTextBox txtAmount 
            Height          =   315
            Left            =   6840
            TabIndex        =   60
            TabStop         =   0   'False
            Top             =   2130
            Width           =   1785
            _ExtentX        =   3149
            _ExtentY        =   556
            Alignment       =   1
            BorderStyle     =   0
            BorderColor     =   0
            DisableForeColor=   0
            Enabled         =   0   'False
            InputStyle      =   3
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
         Begin VB.Label lblAmount 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รวม "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   6435
            TabIndex        =   62
            Top             =   2175
            Width           =   330
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   12
            Left            =   8730
            TabIndex        =   61
            Top             =   2175
            Width           =   330
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   2
            Left            =   8730
            TabIndex        =   57
            Top             =   615
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ธ.ค. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   3
            Left            =   6465
            TabIndex        =   56
            Top             =   615
            Width           =   330
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   5
            Left            =   8730
            TabIndex        =   54
            Top             =   1005
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "มี.ค. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   6
            Left            =   6450
            TabIndex        =   53
            Top             =   1005
            Width           =   345
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   8
            Left            =   8730
            TabIndex        =   52
            Top             =   1395
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "มิ.ย. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   9
            Left            =   6450
            TabIndex        =   51
            Top             =   1395
            Width           =   345
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   11
            Left            =   8730
            TabIndex        =   50
            Top             =   1785
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ก.ย. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   12
            Left            =   6450
            TabIndex        =   49
            Top             =   1785
            Width           =   345
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   1
            Left            =   5820
            TabIndex        =   45
            Top             =   615
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "พ.ย. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   2
            Left            =   3555
            TabIndex        =   44
            Top             =   615
            Width           =   360
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   4
            Left            =   5820
            TabIndex        =   42
            Top             =   1005
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ก.พ. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   5
            Left            =   3555
            TabIndex        =   41
            Top             =   1005
            Width           =   360
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   7
            Left            =   5820
            TabIndex        =   40
            Top             =   1395
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "พ.ค. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   8
            Left            =   3555
            TabIndex        =   39
            Top             =   1395
            Width           =   360
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   10
            Left            =   5820
            TabIndex        =   38
            Top             =   1785
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ส.ค. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   11
            Left            =   3585
            TabIndex        =   37
            Top             =   1785
            Width           =   330
         End
         Begin VB.Label lblList 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "รายการ "
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   330
            TabIndex        =   32
            Top             =   225
            Width           =   585
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   0
            Left            =   2820
            TabIndex        =   30
            Top             =   615
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ต.ค. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   1
            Left            =   570
            TabIndex        =   29
            Top             =   615
            Width           =   345
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   3
            Left            =   2820
            TabIndex        =   13
            Top             =   1005
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ม.ค. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   4
            Left            =   570
            TabIndex        =   12
            Top             =   1005
            Width           =   345
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   6
            Left            =   2820
            TabIndex        =   11
            Top             =   1395
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "เม.ย. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   7
            Left            =   495
            TabIndex        =   10
            Top             =   1395
            Width           =   420
         End
         Begin VB.Label lblBath 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "บาท "
            Height          =   195
            Index           =   9
            Left            =   2820
            TabIndex        =   9
            Top             =   1785
            Width           =   330
         End
         Begin VB.Label lblMonth 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            BackStyle       =   0  'Transparent
            Caption         =   "ก.ค. "
            ForeColor       =   &H00000000&
            Height          =   195
            Index           =   10
            Left            =   570
            TabIndex        =   8
            Top             =   1785
            Width           =   345
         End
      End
      Begin EMS.SmartTextBox txtYear 
         Height          =   315
         Left            =   2280
         TabIndex        =   23
         Top             =   180
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   556
         Alignment       =   2
         BorderStyle     =   0
         BorderColor     =   0
         DisableBackColor=   16777215
         DisableForeColor=   0
         InputStyle      =   1
         MaxLength       =   4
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
      Begin GridEX20.GridEX grdData 
         Height          =   2625
         Left            =   90
         TabIndex        =   27
         Top             =   630
         Width           =   11535
         _ExtentX        =   20346
         _ExtentY        =   4630
         Version         =   "2.0"
         BoundColumnIndex=   ""
         ReplaceColumnIndex=   ""
         EmptyRows       =   -1  'True
         HeaderStyle     =   3
         MethodHoldFields=   -1  'True
         AllowEdit       =   0   'False
         BorderStyle     =   3
         GroupByBoxVisible=   0   'False
         RowHeaders      =   -1  'True
         DataMode        =   99
         ColumnHeaderHeight=   285
         IntProp1        =   0
         IntProp2        =   0
         IntProp7        =   0
         FormatStylesCount=   7
         FormatStyle(1)  =   "frmACCS135.frx":0000
         FormatStyle(2)  =   "frmACCS135.frx":015C
         FormatStyle(3)  =   "frmACCS135.frx":020C
         FormatStyle(4)  =   "frmACCS135.frx":02C0
         FormatStyle(5)  =   "frmACCS135.frx":0398
         FormatStyle(6)  =   "frmACCS135.frx":0450
         FormatStyle(7)  =   "frmACCS135.frx":0530
         ImageCount      =   0
         PrinterProperties=   "frmACCS135.frx":0550
      End
      Begin EMS.SmartTextBox txtAmountAll 
         Height          =   315
         Left            =   9030
         TabIndex        =   58
         TabStop         =   0   'False
         Top             =   3345
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         Alignment       =   1
         BorderStyle     =   0
         BorderColor     =   0
         DisableForeColor=   0
         Enabled         =   0   'False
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
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "บาท "
         Height          =   195
         Left            =   11280
         TabIndex        =   64
         Top             =   3390
         Width           =   330
      End
      Begin VB.Label lblAmountAll 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         BackStyle       =   0  'Transparent
         Caption         =   "จำนวนเงินรวม "
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   7890
         TabIndex        =   59
         Top             =   3390
         Width           =   1095
      End
      Begin VB.Label lblYear 
         Alignment       =   1  'Right Justify
         AutoSize        =   -1  'True
         BackColor       =   &H00FFFFFF&
         Caption         =   "ปีงบประมาณ "
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   1230
         TabIndex        =   24
         Top             =   240
         Width           =   915
      End
   End
   Begin VB.CommandButton cmdPrint 
      Caption         =   "พิมพ์รายงานแผนการใช้จ่ายเงิน"
      Height          =   375
      Left            =   5520
      TabIndex        =   1
      Top             =   6740
      Width           =   2655
   End
   Begin VB.CommandButton cmdSearch 
      Caption         =   "ค้นหา"
      Height          =   375
      Left            =   4140
      TabIndex        =   0
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdExit 
      Caption         =   "ออก"
      Height          =   375
      Left            =   10380
      TabIndex        =   2
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdCancel 
      Caption         =   "ยกเลิก"
      Height          =   375
      Left            =   10380
      TabIndex        =   66
      Top             =   6740
      Width           =   1335
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "บันทึก"
      Height          =   375
      Left            =   9000
      TabIndex        =   65
      Top             =   6740
      Width           =   1335
   End
End
Attribute VB_Name = "frmACCS135"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mLock As clsLockUI
Private Const MODULE_NAME = "frmACCS135"
Private Const SCREEN_ID = "ACCS135"
Private Const TITLE_NAME = "จัดทำแผนการใช้จ่ายเงิน"
Private rpt As clsReport
Private mErrCode As Long
Private Const PLAN_TYPE = "E"
Private Const ENTER = "E"
Private Const SEARCH = "S"
Private Const GROUP_TYPE_DAY = "B"

Private mCGridEX As CGridEX
Private mCArray As CgrdArray
Private iMode As Enum_ScrMode

Private mYEARLY_PLAN_ID As String
Private mSERVICE_OPTION As String

Private Enum COL
   C_ACC_GROUP_NAME = 0
   C_MONTH01_AMT
   C_MONTH02_AMT
   C_MONTH03_AMT
   C_MONTH04_AMT
   C_MONTH05_AMT
   C_MONTH06_AMT
   C_MONTH07_AMT
   C_MONTH08_AMT
   C_MONTH09_AMT
   C_MONTH10_AMT
   C_MONTH11_AMT
   C_MONTH12_AMT
   C_AMT
   C_ACC_GROUP_ID
   C_YEARLY_PLAN_D_ID
   C_GROUP_TYPE
   C_COUNT
End Enum


Private Sub cmdAdd_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If


   iMode = Add
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   
   If Not LoadAddData Then
      iMode = Initial
      If Not mLock Is Nothing Then mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
   Else
      iMode = Add
      If Not mLock Is Nothing Then mLock.UnlockUI
      If grdData.Visible And grdData.Enabled Then grdData.SetFocus
   End If

   Call SetLocalMode(iMode)
   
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

Private Sub cmdCancel_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If iMode = Add Then
      Call ClearField
      If grdData.Rowcount > 0 Then
         mCArray.Clear
         mCGridEX.Rebind
      End If
   ElseIf iMode = edit Then
      Call LoadData
   End If
   
   iMode = Ready
   
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdCancel_Click")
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
   
   
   Dim sRow As String
   sRow = grdData.row
   
   Dim sDetail As String
   sDetail = Replace(TITLE_NAME, "ข้อมูล", "")
   
   If MsgBox(GetMsg(Delete_Data_Confirm, sDetail), vbYesNo + vbQuestion + vbDefaultButton2, MSG_TITLE_QUESTION) = vbNo Then GoTo BEFORE_EXIT
   If Not DeleteData Then GoTo BEFORE_EXIT
   
   Call ClearField
   txtYear.text = ""
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   iMode = Initial
   
   Call SetLocalMode(iMode)
   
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

Private Sub cmdEdit_Click()
On Error GoTo ErrHandle

   iMode = edit
   
   Call SetLocalMode(iMode)
   If grdData.Visible And grdData.Enabled Then grdData.SetFocus
      
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEdit_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdEditList_Click()
On Error GoTo ErrHandle

   Dim i As Long
   Dim digit As Integer
   Dim dbl_AmountAll As Double
    
   If mCArray(grdData.row, COL.C_GROUP_TYPE) = GROUP_TYPE_DAY Then
        digit = 0
   Else
        digit = 2
   End If

   mCArray(grdData.row, COL.C_ACC_GROUP_NAME) = txtList.text
   mCArray(grdData.row, COL.C_MONTH01_AMT) = Format_Number(txtMonth(1).text, digit)
   mCArray(grdData.row, COL.C_MONTH02_AMT) = Format_Number(txtMonth(2).text, digit)
   mCArray(grdData.row, COL.C_MONTH03_AMT) = Format_Number(txtMonth(3).text, digit)
   mCArray(grdData.row, COL.C_MONTH04_AMT) = Format_Number(txtMonth(4).text, digit)
   mCArray(grdData.row, COL.C_MONTH05_AMT) = Format_Number(txtMonth(5).text, digit)
   mCArray(grdData.row, COL.C_MONTH06_AMT) = Format_Number(txtMonth(6).text, digit)
   mCArray(grdData.row, COL.C_MONTH07_AMT) = Format_Number(txtMonth(7).text, digit)
   mCArray(grdData.row, COL.C_MONTH08_AMT) = Format_Number(txtMonth(8).text, digit)
   mCArray(grdData.row, COL.C_MONTH09_AMT) = Format_Number(txtMonth(9).text, digit)
   mCArray(grdData.row, COL.C_MONTH10_AMT) = Format_Number(txtMonth(10).text, digit)
   mCArray(grdData.row, COL.C_MONTH11_AMT) = Format_Number(txtMonth(11).text, digit)
   mCArray(grdData.row, COL.C_MONTH12_AMT) = Format_Number(txtMonth(12).text, digit)
   mCArray(grdData.row, COL.C_AMT) = Format_Number(txtAmount.text, digit)
   Call mCGridEX.RefreshRowIndex(grdData.row)
   
   For i = 0 To mCArray.ItemCount - 1
        If mCArray(i + 1, COL.C_GROUP_TYPE) <> GROUP_TYPE_DAY Then
            dbl_AmountAll = dbl_AmountAll + CDbl(mCArray(i + 1, COL.C_AMT))
        End If
   Next i
   
   txtAmountAll.text = Format_Number(str(dbl_AmountAll))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "cmdEditList_Click")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub cmdExit_Click()
On Error GoTo ErrHandle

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


Private Sub cmdPrint_Click()
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If
  
'   If FlagSelectRpt = False Then
'      Call GetResMsg(0, "กรุณาเลือก Report ที่ต้องการ", , vbExclamation, MSG_TITLE_EXCLAMATION)
'      mLock.UnlockUI
'      GoTo BEFORE_EXIT
'   End If
   

'#############  Load Form Preview ################
   
   Set rpt = New clsRptACCR107
   Call rpt.AddParam(txtYear.text, "BUDGET_YEAR")
   
   If Not ModMain.SetFormHeaderReport(rpt) Then
      GoTo BEFORE_EXIT
   End If
   
   If Not ProcessReport Then
      GoTo BEFORE_EXIT
   End If
   
   Load frmPreview
   Set rpt.VSPrinter = frmPreview.mSVSP


'#############  Preview report  ################
   If Not rpt.Previews(mErrCode) Then
      GoTo BEFORE_EXIT
   End If
'############# show report  ################
   Call Openform_Child(frmPreview, frmMain.hwnd, True)

BEFORE_EXIT:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Exit Sub
ErrHandle:
   If Not frmPreview Is Nothing Then Set frmPreview = Nothing
   If Not rpt Is Nothing Then Set rpt = Nothing
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "cmdPrint_Click")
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
   If Not SaveData Then
      If Not mLock Is Nothing Then mLock.UnlockUI
      If txtMonth(1).Visible And txtMonth(1).Enabled Then txtMonth(1).SetFocus
      GoTo BEFORE_EXIT
   End If
   
   Call LoadData
   iMode = Ready
   If Not mLock Is Nothing Then mLock.UnlockUI
   If grdData.Visible And grdData.Enabled Then grdData.SetFocus
   Call SetLocalMode(iMode)
         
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

Private Sub cmdSearch_Click()
On Error GoTo ErrHandle

   Dim frm As frmACCS135s
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Call ClearField
   txtYear.text = ""
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   iMode = Initial
   Set frm = New frmACCS135s
'   frm.gOPTION_STATUS = True
   Load frm
   frm.Show vbModal
   If Not frm.P_SELECT_CANCEL Then
      mYEARLY_PLAN_ID = frm.P_YEARLY_PLAN_ID
      txtYear.text = frm.P_BUDGET_YEAR
      mSERVICE_OPTION = SEARCH
      Call LoadData
      iMode = Ready
   End If
   Unload frm
   
   Call SetLocalMode(iMode)
      
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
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

Private Sub InitCtrlProperty()
On Error GoTo ErrHandle
Dim i As Integer
Dim month As Integer

   Call SetSmartTextBoxProperty(txtYear, i, , eNumberOnly, gMaxLengthBudgetYear, Align_Center)
   Call SetCtrlProperty(grdData, i)
   
   Call SetSmartTextBoxProperty(txtAmountAll, i, True)
   Call SetSmartTextBoxProperty(txtList, i, True)
   
   For month = txtMonth.LBound To txtMonth.UBound
      Call SetSmartTextBoxProperty(txtMonth(month), i, , eCurrency)
   Next month
   
   Call SetSmartTextBoxProperty(txtAmount, i, True)
   Call SetCtrlProperty(cmdEditList, i)
   
   Call SetCtrlProperty(cmdAdd, i)
   Call SetCtrlProperty(cmdEdit, i)
   Call SetCtrlProperty(cmdDelete, i)
   Call SetCtrlProperty(cmdSearch, i)
   Call SetCtrlProperty(cmdPrint, i)
   Call SetCtrlProperty(cmdSave, i)
   Call SetCtrlProperty(cmdCancel, i)
   
   Call SetCtrlProperty(cmdExit, i)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "InitCtrlProperty")
   Err.Raise gErrhandler.LastErrNo, "InitCtrlProperty", gErrhandler.LastErrMsg
End Sub

Private Sub Form_Load()
On Error GoTo ErrHandle
   Set mLock = New clsLockUI
   Call mLock.Init(Me)
   If Not mLock.LockUI Then
      Exit Sub
   End If
   Set mCGridEX = New CGridEX
   Set mCArray = New CgrdArray
   
   Me.tag = SCREEN_ID
   
   cmdAdd.tag = "ADD"
   cmdEdit.tag = "EDIT"
   cmdDelete.tag = "DELETE"
   cmdSearch.tag = "SEARCH"

   Call InitForm_Style(Me, True, True)
   iMode = Initial
   Call initGrid
   'Call SetTabIndex
   Call InitCtrlProperty
   
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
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

Private Sub initGrid()
On Error GoTo ErrHandle
Dim m_ColCount As Long
Dim m_GXColumns() As GXColumn
Dim m_TotalWidth As Long
Set mCGridEX = New CGridEX
Set mCArray = New CgrdArray
   Call Grid_Init_Default(grdData, False, True, True)
   
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รายการ", 7, jgexAlignLeft)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ต.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พ.ย.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ธ.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ม.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ก.พ.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มี.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "เม.ย.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "พ.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "มิ.ย.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ก.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ส.ค.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "ก.ย.", 3, jgexAlignRight)
   Call AddGridColumn(m_GXColumns, m_ColCount, jgexText, jgexEditNone, "รวม", 4, jgexAlignRight)

   m_TotalWidth = 20
   Call CrateGrid(grdData, m_GXColumns, m_TotalWidth, 300)
   Call mCArray.Init(COL.C_COUNT)
   Call mCGridEX.InitObject(grdData, mCArray, , False)
   
   mCGridEX.AutoSortColumn = False
   mCGridEX.NotColumnResize = True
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
      If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
         obj.text = ""
      End If
   Next obj

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ClearField")
   Err.Raise gErrhandler.LastErrNo, "ClearField", gErrhandler.LastErrMsg
End Sub

Private Sub SetTabIndex()
On Error GoTo ErrHandle

   Dim Index As Integer
   
   Index = 0
   txtYear.TabIndex = Index
   Index = Index + 1
   grdData.TabIndex = Index
   Index = Index + 1
   txtMonth(1).TabIndex = Index
   Index = Index + 1
   txtMonth(2).TabIndex = Index
   Index = Index + 1
   txtMonth(3).TabIndex = Index
   Index = Index + 1
   txtMonth(4).TabIndex = Index
   Index = Index + 1
   txtMonth(5).TabIndex = Index
   Index = Index + 1
   txtMonth(6).TabIndex = Index
   Index = Index + 1
   txtMonth(7).TabIndex = Index
   Index = Index + 1
   txtMonth(8).TabIndex = Index
   Index = Index + 1
   txtMonth(9).TabIndex = Index
   Index = Index + 1
   txtMonth(10).TabIndex = Index
   Index = Index + 1
   txtMonth(11).TabIndex = Index
   Index = Index + 1
   txtMonth(12).TabIndex = Index
   Index = Index + 1
   cmdEditList.TabIndex = Index
   Index = Index + 1
   cmdAdd.TabIndex = Index
   Index = Index + 1
   cmdEdit.TabIndex = Index
   Index = Index + 1
   cmdDelete.TabIndex = Index
   Index = Index + 1
   cmdSearch.TabIndex = Index
   Index = Index + 1
   cmdPrint.TabIndex = Index
   Index = Index + 1
   cmdExit.TabIndex = Index
   Index = Index + 1
   cmdSave.TabIndex = Index
   Index = Index + 1
   cmdCancel.TabIndex = Index
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetTabIndex")
   Err.Raise gErrhandler.LastErrNo, "SetTabIndex", gErrhandler.LastErrMsg
End Sub

Private Sub SetLocalMode(Mode As Enum_ScrMode)
On Error GoTo ErrHandle

   Dim obj As control
'------------------------ COMMAND -------------------------
   Select Case Mode
      Case Initial
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdPrint.Visible = False
         cmdPrint.Enabled = False
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdEditList.Visible = False
         cmdEditList.Enabled = False

      Case Add
         cmdAdd.Visible = True
         cmdAdd.Enabled = False
         cmdEdit.Visible = False
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = False
         cmdSearch.Enabled = False
         cmdPrint.Visible = False
         cmdPrint.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdEditList.Visible = True
         cmdEditList.Enabled = True
      
      Case edit
         cmdAdd.Visible = False
         cmdAdd.Enabled = False
         cmdEdit.Visible = True
         cmdEdit.Enabled = False
         cmdDelete.Visible = False
         cmdDelete.Enabled = False
         cmdSearch.Visible = False
         cmdSearch.Enabled = False
         cmdPrint.Visible = False
         cmdPrint.Enabled = False
         cmdExit.Visible = False
         cmdExit.Enabled = False
         cmdSave.Visible = True
         cmdSave.Enabled = True
         cmdCancel.Visible = True
         cmdCancel.Enabled = True
         cmdEditList.Visible = True
         cmdEditList.Enabled = True
      
      Case Ready
         If grdData.Rowcount > 0 Then
            cmdAdd.Visible = False
            cmdAdd.Enabled = False
            cmdEdit.Visible = True
            cmdEdit.Enabled = cBoolTag(cmdEdit.tag)
            cmdDelete.Visible = True
            cmdDelete.Enabled = cBoolTag(cmdDelete.tag)
            cmdPrint.Visible = True
            cmdPrint.Enabled = True
         Else
            cmdAdd.Visible = True
            cmdAdd.Enabled = cBoolTag(cmdAdd.tag)
            cmdEdit.Visible = False
            cmdEdit.Enabled = False
            cmdDelete.Visible = False
            cmdDelete.Enabled = False
            cmdPrint.Visible = False
            cmdPrint.Enabled = False
         End If
         cmdSearch.Visible = True
         cmdSearch.Enabled = cBoolTag(cmdSearch.tag)
         cmdExit.Visible = True
         cmdExit.Enabled = True
         cmdSave.Visible = False
         cmdSave.Enabled = False
         cmdCancel.Visible = False
         cmdCancel.Enabled = False
         cmdEditList.Visible = False
         cmdEditList.Enabled = False
   
   End Select
   
'------------------------------- CONTROL ------------------------------
   Select Case Mode
      Case Initial
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
               obj.Locked = True
            End If
         Next obj
         txtYear.Locked = False
         
      Case Add
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
               obj.Locked = False
            End If
         Next obj
         txtYear.Locked = True
         
      Case edit
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
               obj.Locked = False
            End If
         Next obj
         txtYear.Locked = True
         
      Case Ready
         For Each obj In Me
            If TypeOf obj Is SmartTextBox And obj.name <> "txtYear" Then
               obj.Locked = True
            End If
         Next obj
         txtYear.Locked = False
         
   End Select
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "SetLocalMode")
   Err.Raise gErrhandler.LastErrNo, "SetLocalMode", gErrhandler.LastErrMsg
End Sub

Private Function ValidateData() As Boolean
On Error GoTo ErrHandle
 ValidateData = False
   
   If Len(Trim$(txtYear.text)) <> 4 Then
      If Trim$(txtYear.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
      
   ValidateData = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ValidateData")
   Err.Raise gErrhandler.LastErrNo, "ValidateData", gErrhandler.LastErrMsg
End Function


Private Function LoadData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim dbl_AMT As Double
   Dim cls As clsPipeData
   Dim digit As Integer
   
   LoadData = False

   mCArray.Clear
      
   sBudgetYear = Trim$(txtYear.text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If mSERVICE_OPTION = ENTER Then
      If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   ElseIf mSERVICE_OPTION = SEARCH Then
      If Not SASDAddVar(gSaSc, pSASD, "YEARLY_PLAN_ID", mYEARLY_PLAN_ID) Then GoTo BEFORE_EXIT
   End If
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", mSERVICE_OPTION) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PLAN_TYPE", PLAN_TYPE) Then GoTo BEFORE_EXIT
   

   If Not modUtil.CallService(gSaSc, "A1_GetYearlyPlan", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   txtYear.text = SASDGetValue(gSaSc, rcode, "BUDGET_YEAR")
   mYEARLY_PLAN_ID = SASDGetValue(gSaSc, rcode, "YEARLY_PLAN_ID")
   txtAmountAll.text = Format_Number(SASDGetValue(gSaSc, rcode, "TOTAL_AMT"))
   txtCreateUser.text = SASDGetValue(gSaSc, rcode, "CREATE_USER")
   txtCreateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "CREATE_DATETIME"))
   txtUpdateUser.text = SASDGetValue(gSaSc, rcode, "UPDATE_USER")
   txtUpdateDate.text = ThaiDate(SASDGetValue(gSaSc, rcode, "UPDATE_DATETIME"))
   
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_ACC_GROUP_NAME, "ACC_GROUP_NAME")
   Call cls.SetValue(COL.C_ACC_GROUP_ID, "ACC_GROUP_ID")
   Call cls.SetValue(COL.C_MONTH01_AMT, "MONTH10_AMT")
   Call cls.SetValue(COL.C_MONTH02_AMT, "MONTH11_AMT")
   Call cls.SetValue(COL.C_MONTH03_AMT, "MONTH12_AMT")
   Call cls.SetValue(COL.C_MONTH04_AMT, "MONTH01_AMT")
   Call cls.SetValue(COL.C_MONTH05_AMT, "MONTH02_AMT")
   Call cls.SetValue(COL.C_MONTH06_AMT, "MONTH03_AMT")
   Call cls.SetValue(COL.C_MONTH07_AMT, "MONTH04_AMT")
   Call cls.SetValue(COL.C_MONTH08_AMT, "MONTH05_AMT")
   Call cls.SetValue(COL.C_MONTH09_AMT, "MONTH06_AMT")
   Call cls.SetValue(COL.C_MONTH10_AMT, "MONTH07_AMT")
   Call cls.SetValue(COL.C_MONTH11_AMT, "MONTH08_AMT")
   Call cls.SetValue(COL.C_MONTH12_AMT, "MONTH09_AMT")
   Call cls.SetValue(COL.C_YEARLY_PLAN_D_ID, "YEARLY_PLAN_D_ID")
   Call cls.SetValue(COL.C_GROUP_TYPE, "GROUP_TYPE")
   
   For i = 0 To Rowcount - 1
   
      pData(COL.C_GROUP_TYPE) = cls.GetValue(COL.C_GROUP_TYPE)
      
      If pData(COL.C_GROUP_TYPE) = GROUP_TYPE_DAY Then
            digit = 0
      Else
            digit = 2
      End If
      
      pData(COL.C_ACC_GROUP_NAME) = cls.GetValue(COL.C_ACC_GROUP_NAME)
      pData(COL.C_MONTH01_AMT) = Format_Number(cls.GetValue(COL.C_MONTH01_AMT), digit)
      pData(COL.C_MONTH02_AMT) = Format_Number(cls.GetValue(COL.C_MONTH02_AMT), digit)
      pData(COL.C_MONTH03_AMT) = Format_Number(cls.GetValue(COL.C_MONTH03_AMT), digit)
      pData(COL.C_MONTH04_AMT) = Format_Number(cls.GetValue(COL.C_MONTH04_AMT), digit)
      pData(COL.C_MONTH05_AMT) = Format_Number(cls.GetValue(COL.C_MONTH05_AMT), digit)
      pData(COL.C_MONTH06_AMT) = Format_Number(cls.GetValue(COL.C_MONTH06_AMT), digit)
      pData(COL.C_MONTH07_AMT) = Format_Number(cls.GetValue(COL.C_MONTH07_AMT), digit)
      pData(COL.C_MONTH08_AMT) = Format_Number(cls.GetValue(COL.C_MONTH08_AMT), digit)
      pData(COL.C_MONTH09_AMT) = Format_Number(cls.GetValue(COL.C_MONTH09_AMT), digit)
      pData(COL.C_MONTH10_AMT) = Format_Number(cls.GetValue(COL.C_MONTH10_AMT), digit)
      pData(COL.C_MONTH11_AMT) = Format_Number(cls.GetValue(COL.C_MONTH11_AMT), digit)
      pData(COL.C_MONTH12_AMT) = Format_Number(cls.GetValue(COL.C_MONTH12_AMT), digit)
      pData(COL.C_YEARLY_PLAN_D_ID) = cls.GetValue(COL.C_YEARLY_PLAN_D_ID)
      pData(COL.C_ACC_GROUP_ID) = cls.GetValue(COL.C_ACC_GROUP_ID)
      
      
      
      pData(COL.C_AMT) = Format_Number(CDbl(pData(COL.C_MONTH01_AMT)) + CDbl(pData(COL.C_MONTH02_AMT)) _
                        + CDbl(pData(COL.C_MONTH03_AMT)) + CDbl(pData(COL.C_MONTH04_AMT)) _
                        + CDbl(pData(COL.C_MONTH05_AMT)) + CDbl(pData(COL.C_MONTH06_AMT)) _
                        + CDbl(pData(COL.C_MONTH07_AMT)) + CDbl(pData(COL.C_MONTH08_AMT)) _
                        + CDbl(pData(COL.C_MONTH09_AMT)) + CDbl(pData(COL.C_MONTH10_AMT)) _
                        + CDbl(pData(COL.C_MONTH11_AMT)) + CDbl(pData(COL.C_MONTH12_AMT)), digit)
                 
      mCArray.Add pData
   Next i
      
   LoadData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function LoadAddData() As Boolean
On Error GoTo ErrHandle
   Dim pSASD As Long
   Dim rcode As Long
   Dim Rowcount As Long
   Dim pData(COL.C_COUNT) As String
   Dim i As Long
   Dim sBudgetYear As String
   Dim cls As clsPipeData
   Dim valInit As String
    
   LoadAddData = False

   mCArray.Clear
      
   sBudgetYear = Trim$(txtYear.text)

   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBudgetYear) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "SERVICE_OPTION", PLAN_TYPE) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_LstReportAccGrp", pSASD, rcode, CALL_SERVICE_TIMEOUT, Load_Data_Fail) Then GoTo BEFORE_EXIT
   If Not SASDShow_Return_Get(gSaSc, rcode) Then GoTo BEFORE_EXIT
   
   Rowcount = Val(SASDGetValue(gSaSc, rcode, ROW_COUNT))
   
   txtAmountAll.text = "0.00"
   
   Set cls = New clsPipeData
   Call cls.Init(gSaSc, columnpipe, Rowcount, COL.C_COUNT, rcode)

   Call cls.SetValue(COL.C_ACC_GROUP_NAME, "ACC_GROUP_NAME")
   Call cls.SetValue(COL.C_ACC_GROUP_ID, "ACC_GROUP_ID")
   Call cls.SetValue(COL.C_GROUP_TYPE, "GROUP_TYPE")
   
   For i = 0 To Rowcount - 1
        
      pData(COL.C_GROUP_TYPE) = cls.GetValue(COL.C_GROUP_TYPE)
      
      If pData(COL.C_GROUP_TYPE) = GROUP_TYPE_DAY Then
            valInit = "0"
      Else
            valInit = "0.00"
      End If
   
      pData(COL.C_ACC_GROUP_NAME) = cls.GetValue(COL.C_ACC_GROUP_NAME)
      pData(COL.C_MONTH01_AMT) = valInit
      pData(COL.C_MONTH02_AMT) = valInit
      pData(COL.C_MONTH03_AMT) = valInit
      pData(COL.C_MONTH04_AMT) = valInit
      pData(COL.C_MONTH05_AMT) = valInit
      pData(COL.C_MONTH06_AMT) = valInit
      pData(COL.C_MONTH07_AMT) = valInit
      pData(COL.C_MONTH08_AMT) = valInit
      pData(COL.C_MONTH09_AMT) = valInit
      pData(COL.C_MONTH10_AMT) = valInit
      pData(COL.C_MONTH11_AMT) = valInit
      pData(COL.C_MONTH12_AMT) = valInit
      pData(COL.C_ACC_GROUP_ID) = cls.GetValue(COL.C_ACC_GROUP_ID)
      
      
      pData(COL.C_AMT) = valInit
                 
      mCArray.Add pData
   Next i
      
   LoadAddData = True

BEFORE_EXIT:
   mCGridEX.Rebind
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "LoadAddData")
   Err.Raise gErrhandler.LastErrNo, "LoadData", gErrhandler.LastErrMsg
End Function

Private Function SaveData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long

   Dim i As Long

   Dim sBUDGET_YEAR As String
   Dim sTOTAL_AMT As String
   Dim sROW_COUNT_D As String

   SaveData = False

   sBUDGET_YEAR = Trim$(txtYear.text)
   sTOTAL_AMT = UnFormat_Number(Trim$(txtAmountAll.text))
   sROW_COUNT_D = mCArray.ItemCount
   
   pSASD = gSaSc.SASDAlloc
   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PLAN_TYPE", PLAN_TYPE) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "TOTAL_AMT", sTOTAL_AMT) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "ROW_COUNT_D", sROW_COUNT_D) Then GoTo BEFORE_EXIT
   
   For i = 0 To sROW_COUNT_D - 1
      If Not SASDAddVar_Array(gSaSc, pSASD, "ACC_GROUP_ID", mCArray(i + 1, COL.C_ACC_GROUP_ID), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH10_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH01_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH11_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH02_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH12_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH03_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH01_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH04_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH02_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH05_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH03_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH06_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH04_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH07_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH05_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH08_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH06_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH09_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH07_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH10_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH08_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH11_AMT)), i) Then GoTo BEFORE_EXIT
      If Not SASDAddVar_Array(gSaSc, pSASD, "MONTH09_AMT", UnFormat_Number(mCArray(i + 1, COL.C_MONTH12_AMT)), i) Then GoTo BEFORE_EXIT
   Next i

   If iMode = Add Then
      If Not modUtil.CallService(gSaSc, "A1_InsYearlyPlan", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Add_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Insert(gSaSc, rcode) Then GoTo BEFORE_EXIT
   ElseIf iMode = edit Then
      If Not SASDAddVar(gSaSc, pSASD, "YEARLY_PLAN_ID", mYEARLY_PLAN_ID) Then GoTo BEFORE_EXIT
      If Not modUtil.CallService(gSaSc, "A1_UpdYearlyPlan", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, edit_Data_Fail) Then GoTo BEFORE_EXIT
      If Not SASDShow_Return_Update(gSaSc, rcode) Then GoTo BEFORE_EXIT
   End If

   SaveData = True

BEFORE_EXIT:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Exit Function
ErrHandle:
   Call CallSASDFree(gSaSc, pSASD, rcode)
   Call gErrhandler.LogError(MODULE_NAME, "SaveData")
   Err.Raise gErrhandler.LastErrNo, "SaveData", gErrhandler.LastErrMsg
End Function

Private Function DeleteData() As Boolean
On Error GoTo ErrHandle

   Dim pSASD As Long
   Dim rcode As Long
   Dim sBUDGET_YEAR As String

   DeleteData = False
   
   sBUDGET_YEAR = Trim$(txtYear.text)

   pSASD = gSaSc.SASDAlloc

   If Not SASDClear(gSaSc, pSASD) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "BUDGET_YEAR", sBUDGET_YEAR) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "YEARLY_PLAN_ID", mYEARLY_PLAN_ID) Then GoTo BEFORE_EXIT
   If Not SASDAddVar(gSaSc, pSASD, "PLAN_TYPE", PLAN_TYPE) Then GoTo BEFORE_EXIT

   If Not modUtil.CallService(gSaSc, "A1_DelYearlyPlan", pSASD, rcode, CALL_SERVICE_TIMEOUT_TRANSECTION, Delete_Data_Fail) Then GoTo BEFORE_EXIT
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

Private Sub Form_Unload(Cancel As Integer)
On Error GoTo ErrHandle

   Set mLock = Nothing
   Set mCGridEX = Nothing
   Set mCArray = Nothing
   Set frmACCS135 = Nothing
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "Form_Unload")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub grdData_RowColChange(ByVal LastRow As Long, ByVal LastCol As Integer)
On Error GoTo ErrHandle

   If Not grdData.Rowcount > 0 Then GoTo BEFORE_EXIT
   If Not mCArray.ItemCount > 0 Then GoTo BEFORE_EXIT
   
   Dim i As Integer
   Dim txtType As String
   Dim txtStyle As Integer
   If mCArray(grdData.row, COL.C_GROUP_TYPE) = "B" Then
        txtType = "วัน"
        txtStyle = eNumberHasComma
   Else
        txtType = "บาท"
        txtStyle = eCurrency
   End If
   
   If txtMonth(txtMonth.count).InputStyle <> txtStyle Then
        txtAmount.InputStyle = txtStyle
        lblBath(txtMonth.count) = txtType
        
        For i = 1 To txtMonth.count
            txtMonth(i).InputStyle = txtStyle
            lblBath(i - 1) = txtType
        Next i
   End If
   
   txtList.text = mCArray(grdData.row, COL.C_ACC_GROUP_NAME)
   txtMonth(1).text = mCArray(grdData.row, COL.C_MONTH01_AMT)
   txtMonth(2).text = mCArray(grdData.row, COL.C_MONTH02_AMT)
   txtMonth(3).text = mCArray(grdData.row, COL.C_MONTH03_AMT)
   txtMonth(4).text = mCArray(grdData.row, COL.C_MONTH04_AMT)
   txtMonth(5).text = mCArray(grdData.row, COL.C_MONTH05_AMT)
   txtMonth(6).text = mCArray(grdData.row, COL.C_MONTH06_AMT)
   txtMonth(7).text = mCArray(grdData.row, COL.C_MONTH07_AMT)
   txtMonth(8).text = mCArray(grdData.row, COL.C_MONTH08_AMT)
   txtMonth(9).text = mCArray(grdData.row, COL.C_MONTH09_AMT)
   txtMonth(10).text = mCArray(grdData.row, COL.C_MONTH10_AMT)
   txtMonth(11).text = mCArray(grdData.row, COL.C_MONTH11_AMT)
   txtMonth(12).text = mCArray(grdData.row, COL.C_MONTH12_AMT)
   txtAmount.text = mCArray(grdData.row, COL.C_AMT)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "grdData_RowColChange")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMonth_Change(Index As Integer)
On Error GoTo ErrHandle
   
   Dim i As Long
   Dim dbl_AMT As Double
      
   For i = 1 To txtMonth.count
      If txtMonth(i).text <> "" Then
         dbl_AMT = dbl_AMT + CDbl(txtMonth(i).text)
      End If
   Next i
   
   txtAmount.text = Format_Number(str(dbl_AMT))

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMonth_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Sub txtMonth_GotFocus(Index As Integer)
On Error GoTo ErrHandle

   Call SetHighLightTextBox(txtMonth(Index))
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMonth_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtMonth_LostFocus(Index As Integer)
On Error GoTo ErrHandle

   If iMode = Ready Or iMode = Initial Then
      GoTo BEFORE_EXIT
   End If
   
   txtMonth(Index).text = Format_Number(txtMonth(Index).text)

BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtMonth_LostFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_Change()
On Error GoTo ErrHandle
   
   iMode = Initial
   Call ClearField
   If grdData.Rowcount > 0 Then
      mCArray.Clear
      mCGridEX.Rebind
   End If
   Call SetLocalMode(iMode)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_Change")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_GotFocus()
On Error GoTo ErrHandle
   
   Call SetHighLightTextBox(txtYear)
   
BEFORE_EXIT:
   Exit Sub
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_GotFocus")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
On Error GoTo ErrHandle
   If Not mLock.LockUI Then
      Exit Sub
   End If

   If KeyAscii <> 13 Then GoTo BEFORE_EXIT
   If Len(Trim$(txtYear.text)) <> 4 Then
      If Trim$(txtYear.text) = "" Then
         Call GetResMsg(0, GetMsg(Missing_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      Else
         Call GetResMsg(0, GetMsg(Invalid_Data, lblYear.Caption, "โปรดระบุใหม่"), , vbExclamation, MSG_TITLE_EXCLAMATION)
      End If
      mLock.UnlockUI
      If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
      GoTo BEFORE_EXIT
   End If
   mSERVICE_OPTION = ENTER
   Call LoadData
   iMode = Ready

   Call SetLocalMode(iMode)

BEFORE_EXIT:
   If Not mLock Is Nothing Then mLock.UnlockUI
   If txtYear.Visible And txtYear.Enabled Then txtYear.SetFocus
   Exit Sub
ErrHandle:
   If Not mLock Is Nothing Then mLock.UnlockUI
   Call gErrhandler.LogError(MODULE_NAME, "txtYear_KeyPress")
   MsgBox gErrhandler.LastErrMsg
   If Not gErrhandler.WriteErrorStackTrace() Then
      MsgBox gErrhandler.ErrorStack
   End If
End Sub


Private Function ProcessReport() As Boolean
On Error GoTo ErrHandle
Dim i As Long
   ProcessReport = False
   Load frmPreview
         
   ProcessReport = True
BEFORE_EXIT:
   Exit Function
ErrHandle:
   Call gErrhandler.LogError(MODULE_NAME, "ProcessReport")
   Err.Raise gErrhandler.LastErrNo, "ProcessReport", gErrhandler.LastErrMsg
End Function
