VERSION 5.00
Begin VB.UserControl Calendar 
   Appearance      =   0  'Flat
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   3585
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5655
   ScaleHeight     =   3585
   ScaleWidth      =   5655
   Begin VB.CommandButton cmdLast 
      Height          =   195
      Left            =   2490
      Picture         =   "cCalendar.ctx":0000
      Style           =   1  'Graphical
      TabIndex        =   61
      Top             =   720
      Width           =   195
   End
   Begin VB.CommandButton cmdNext 
      Height          =   195
      Left            =   2490
      Picture         =   "cCalendar.ctx":0182
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   540
      Width           =   195
   End
   Begin VB.CommandButton cmdClear 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ลบวันที่"
      Height          =   315
      Left            =   4080
      Style           =   1  'Graphical
      TabIndex        =   59
      Top             =   3120
      Width           =   1095
   End
   Begin VB.CommandButton cmdCancel 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ยกเลิก"
      Height          =   315
      Left            =   2940
      Style           =   1  'Graphical
      TabIndex        =   58
      Top             =   3120
      Width           =   1095
   End
   Begin VB.CommandButton cmdOk 
      BackColor       =   &H00FFFFFF&
      Caption         =   "ตกลง"
      Height          =   315
      Left            =   1800
      Style           =   1  'Graphical
      TabIndex        =   57
      Top             =   3120
      Width           =   1095
   End
   Begin VB.CommandButton cmdClose 
      Caption         =   "x"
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
      Left            =   5220
      TabIndex        =   56
      Top             =   0
      Width           =   255
   End
   Begin VB.ComboBox cboMonth 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C80B&
      Height          =   360
      IntegralHeight  =   0   'False
      Left            =   3420
      TabIndex        =   53
      Top             =   540
      Width           =   1695
   End
   Begin VB.TextBox txtYear 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0000C80B&
      Height          =   375
      Left            =   1800
      MaxLength       =   4
      TabIndex        =   52
      Text            =   "2002"
      Top             =   540
      Width           =   675
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   4
      Index           =   2
      X1              =   5220
      X2              =   6100
      Y1              =   1260
      Y2              =   1260
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   4
      Index           =   1
      X1              =   -60
      X2              =   970
      Y1              =   2820
      Y2              =   2820
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00E0E0E0&
      BorderWidth     =   4
      Index           =   0
      X1              =   -60
      X2              =   970
      Y1              =   1500
      Y2              =   1500
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "เดือน"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   14.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   360
      Left            =   2775
      TabIndex        =   55
      Top             =   555
      Width           =   570
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "พ.ศ."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   14.25
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   1215
      TabIndex        =   54
      Top             =   540
      Width           =   495
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   19
      Left            =   3990
      TabIndex        =   51
      Top             =   1845
      Width           =   540
   End
   Begin VB.Label lblDayFocus 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFF80&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   50
      Top             =   1620
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Label lblToday 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "10/2002"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Index           =   1
      Left            =   60
      TabIndex        =   49
      Top             =   120
      Width           =   930
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   41
      Left            =   4575
      TabIndex        =   48
      Top             =   2745
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   40
      Left            =   3990
      TabIndex        =   47
      Top             =   2745
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   39
      Left            =   3435
      TabIndex        =   46
      Top             =   2745
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   38
      Left            =   2850
      TabIndex        =   45
      Top             =   2745
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   37
      Left            =   2280
      TabIndex        =   44
      Top             =   2745
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   36
      Left            =   1680
      TabIndex        =   43
      Top             =   2745
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   35
      Left            =   1110
      TabIndex        =   42
      Top             =   2745
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   34
      Left            =   4575
      TabIndex        =   41
      Top             =   2445
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   33
      Left            =   3990
      TabIndex        =   40
      Top             =   2445
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   32
      Left            =   3435
      TabIndex        =   39
      Top             =   2445
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   31
      Left            =   2850
      TabIndex        =   38
      Top             =   2445
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   30
      Left            =   2280
      TabIndex        =   37
      Top             =   2445
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   29
      Left            =   1680
      TabIndex        =   36
      Top             =   2445
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   28
      Left            =   1110
      TabIndex        =   35
      Top             =   2445
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   27
      Left            =   4575
      TabIndex        =   34
      Top             =   2145
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   26
      Left            =   3990
      TabIndex        =   33
      Top             =   2145
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   25
      Left            =   3435
      TabIndex        =   32
      Top             =   2145
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   24
      Left            =   2850
      TabIndex        =   31
      Top             =   2145
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   23
      Left            =   2280
      TabIndex        =   30
      Top             =   2145
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   22
      Left            =   1680
      TabIndex        =   29
      Top             =   2145
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   21
      Left            =   1110
      TabIndex        =   28
      Top             =   2145
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   20
      Left            =   4575
      TabIndex        =   27
      Top             =   1860
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   18
      Left            =   3435
      TabIndex        =   26
      Top             =   1845
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   17
      Left            =   2850
      TabIndex        =   25
      Top             =   1845
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   16
      Left            =   2280
      TabIndex        =   24
      Top             =   1845
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   15
      Left            =   1680
      TabIndex        =   23
      Top             =   1845
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   13
      Left            =   4575
      TabIndex        =   21
      Top             =   1560
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   12
      Left            =   3990
      TabIndex        =   20
      Top             =   1560
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   11
      Left            =   3435
      TabIndex        =   19
      Top             =   1560
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   10
      Left            =   2850
      TabIndex        =   18
      Top             =   1560
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   9
      Left            =   2280
      TabIndex        =   17
      Top             =   1560
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   8
      Left            =   1680
      TabIndex        =   16
      Top             =   1560
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   6
      Left            =   4575
      TabIndex        =   14
      Top             =   1260
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   5
      Left            =   3990
      TabIndex        =   13
      Top             =   1260
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   4
      Left            =   3435
      TabIndex        =   12
      Top             =   1260
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   3
      Left            =   2850
      TabIndex        =   11
      Top             =   1260
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   2
      Left            =   2280
      TabIndex        =   10
      Top             =   1260
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Index           =   1
      Left            =   1680
      TabIndex        =   9
      Top             =   1260
      Width           =   540
   End
   Begin VB.Label lblDayName 
      Alignment       =   2  'Center
      BackColor       =   &H00112213&
      Caption         =   "SAT"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   6
      Left            =   4575
      TabIndex        =   8
      Top             =   945
      Width           =   540
   End
   Begin VB.Label lblDayName 
      Alignment       =   2  'Center
      BackColor       =   &H00112213&
      Caption         =   "FRI"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   5
      Left            =   3990
      TabIndex        =   7
      Top             =   945
      Width           =   540
   End
   Begin VB.Label lblDayName 
      Alignment       =   2  'Center
      BackColor       =   &H00112213&
      Caption         =   "THU"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   4
      Left            =   3405
      TabIndex        =   6
      Top             =   945
      Width           =   540
   End
   Begin VB.Label lblDayName 
      Alignment       =   2  'Center
      BackColor       =   &H00112213&
      Caption         =   "WED"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   3
      Left            =   2820
      TabIndex        =   5
      Top             =   945
      Width           =   540
   End
   Begin VB.Label lblDayName 
      Alignment       =   2  'Center
      BackColor       =   &H00112213&
      Caption         =   "TUE"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   2250
      TabIndex        =   4
      Top             =   945
      Width           =   540
   End
   Begin VB.Label lblDayName 
      Alignment       =   2  'Center
      BackColor       =   &H00112213&
      Caption         =   "MON"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   1
      Left            =   1680
      TabIndex        =   3
      Top             =   945
      Width           =   540
   End
   Begin VB.Label lblToday 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFC0&
      Caption         =   "31"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   36
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   735
      Index           =   0
      Left            =   90
      TabIndex        =   1
      Top             =   390
      Width           =   900
   End
   Begin VB.Shape Shape1 
      FillColor       =   &H00C0FFC0&
      FillStyle       =   0  'Solid
      Height          =   1200
      Left            =   0
      Shape           =   4  'Rounded Rectangle
      Top             =   60
      Width           =   1050
   End
   Begin VB.Shape Shape2 
      FillStyle       =   0  'Solid
      Height          =   1185
      Left            =   30
      Shape           =   4  'Rounded Rectangle
      Top             =   120
      Width           =   1065
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   14
      Left            =   1110
      TabIndex        =   22
      Top             =   1845
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   7
      Left            =   1110
      TabIndex        =   15
      Top             =   1560
      Width           =   540
   End
   Begin VB.Label lblDay 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "1"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Index           =   0
      Left            =   1110
      TabIndex        =   0
      Top             =   1260
      Width           =   540
   End
   Begin VB.Label lblDayName 
      Alignment       =   2  'Center
      BackColor       =   &H00112213&
      Caption         =   "SUN"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   222
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   1110
      TabIndex        =   2
      Top             =   945
      Width           =   540
   End
   Begin VB.Image Image1 
      Height          =   2640
      Left            =   1005
      Picture         =   "cCalendar.ctx":0304
      Top             =   465
      Width           =   4200
   End
End
Attribute VB_Name = "Calendar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private m_day As Integer
Private m_month As Integer
Private m_Year As Integer
Private m_date As String
Private m_monthName(1 To 2, 1 To 12) As String
Private m_lbldayActive As Integer
Private m_dayCount As Integer
Private m_StartIndex As Integer
Private Const C_IS_THAI_DATE = True
Enum acBackStyleConst
    TRANSPARENT = 0
    OPAQUE = 1
End Enum

Private m_dayBackStyle As Integer
Private m_ActivedayStyle As Integer
Private m_ActivedayBackColor As OLE_COLOR
Private m_ActivedayForeColor As OLE_COLOR
Private m_monthYearColor As OLE_COLOR
Event daySelected()
Event dayChanged()
Event monthChanged()
Event YearChanged()
Event MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
Public Property Get selectDate() As String
    selectDate = m_date
End Property
Public Property Get ActivedayStyle() As acBackStyleConst
    ActivedayStyle = m_ActivedayStyle
End Property
Public Property Let ActivedayStyle(NewStyle As acBackStyleConst)
    m_ActivedayStyle = NewStyle
    If NewStyle = OPAQUE Then
        lblDayFocus.Visible = True
    Else
        lblDayFocus.Visible = False
    End If
End Property
Public Property Get ActivedayBackColor() As OLE_COLOR
    ActivedayBackColor = m_ActivedayBackColor
End Property
Public Property Let ActivedayBackColor(newColor As OLE_COLOR)
    m_ActivedayBackColor = newColor
    lblDayFocus.BackColor = newColor
    PropertyChanged "ActivedayBackColor"
End Property

Public Property Get monthYearColor() As OLE_COLOR
    monthYearColor = m_monthYearColor
End Property
Public Property Let monthYearColor(newColor As OLE_COLOR)
    m_monthYearColor = newColor
    lblToday(2).ForeColor = newColor
    lblToday(3).ForeColor = newColor
    lblToday(4).ForeColor = newColor
    PropertyChanged "monthYearColor"
End Property
Private Sub cbomonth_Click()
   m_month = cboMonth.listindex + 1
   RaiseEvent monthChanged
   DisplayDate
End Sub

Private Sub cbomonth_KeyPress(KeyAscii As Integer)
   KeyAscii = 0
End Sub


Private Sub cmdCancel_Click()
   m_date = ""
   RaiseEvent daySelected
End Sub

Private Sub cmdClear_Click()
   m_date = "CR"
   RaiseEvent daySelected
End Sub

Private Sub cmdClose_Click()
   m_date = ""
   RaiseEvent daySelected
End Sub

Private Sub cmdExit_Click()

End Sub

Private Sub cmdLast_Click()
   txtYear.Text = val(txtYear.Text) - 1
   If C_IS_THAI_DATE Then
      m_Year = CInt(val(txtYear.Text)) - 543
   Else
      m_Year = CInt(val(txtYear.Text))
   End If
   If m_Year < 544 Then
      m_Year = 544
   End If
   RaiseEvent YearChanged
   DisplayDate
End Sub

Private Sub cmdNext_Click()
   txtYear.Text = val(txtYear.Text) + 1
   If C_IS_THAI_DATE Then
      m_Year = CInt(val(txtYear.Text)) - 543
   Else
      m_Year = CInt(val(txtYear.Text))
   End If
   If m_Year < 544 Then
      m_Year = 544
   End If
   RaiseEvent YearChanged
   DisplayDate
End Sub

Private Sub cmdOK_Click()
'   If C_IS_THAI_DATE Then
'      m_date = Format(m_Year + 543, "0000") & "-" & Format(m_month, "00") & "-" & Format(m_day, "00") & " 00:00:00"
'   Else
      m_date = Format(m_Year, "0000") & "-" & Format(m_month, "00") & "-" & Format(m_day, "00") & " 00:00:00"
'   End If
   RaiseEvent daySelected
End Sub

Private Sub lblday_DblClick(index As Integer)
'   If C_IS_THAI_DATE Then
'      m_date = Format(m_Year + 543, "0000") & "-" & Format(m_month, "00") & "-" & Format(m_day, "00") & " 00:00:00"
'   Else
      m_date = Format(m_Year, "0000") & "-" & Format(m_month, "00") & "-" & Format(m_day, "00") & " 00:00:00"
'   End If
   RaiseEvent daySelected
End Sub
Public Property Get ActivedayForeColor() As OLE_COLOR
    ActivedayForeColor = m_ActivedayForeColor
End Property
Public Property Let ActivedayForeColor(newColor As OLE_COLOR)
    m_ActivedayForeColor = newColor
    lblDayFocus.ForeColor = newColor
    PropertyChanged "ActivedayForeColor"
End Property
Public Property Get dayBackStyle() As acBackStyleConst
    dayBackStyle = m_dayBackStyle
End Property
Public Property Let dayBackStyle(NewBackStyle As acBackStyleConst)
    Dim i As Integer
    m_dayBackStyle = NewBackStyle
    PropertyChanged "dayBackStyle"
    For i = 0 To lblDay.count - 1
        lblDay(i).BackStyle = m_dayBackStyle
    Next i
    DisplayDate
End Property
Public Property Get FocusRectColor() As OLE_COLOR
    'FocusRectColor = shFocus.BorderColor
End Property
Public Property Let FocusRectColor(newColor As OLE_COLOR)
    'shFocus.BorderColor = newColor
End Property
Public Property Set Picture(ByVal New_Picture As Picture)
    Set UserControl.Picture = New_Picture
    PropertyChanged "Picture"
End Property
Public Property Get Picture() As Picture
    Set Picture = UserControl.Picture
End Property
Property Get BackColor() As OLE_COLOR
    BackColor = UserControl.BackColor
End Property
Property Let BackColor(ByVal newColor As OLE_COLOR)
    UserControl.BackColor = newColor
    PropertyChanged "BackColor"
End Property
Property Get dayOfWeek() As Integer
    Dim d As Date
    d = DateSerial(m_Year, m_month, m_day)
    dayOfWeek = Weekday(d)
End Property
Property Get day() As Integer
    day = m_day
End Property
Property Let day(ByVal nday As Integer)
    If nday > 0 And nday <= m_dayCount And m_day <> nday Then
        m_day = nday
        lblday_Click m_StartIndex + nday - 1
        PropertyChanged "day"
    End If
End Property
Property Get month() As Integer
    month = m_month
End Property
Property Let month(ByVal nmonth As Integer)
    If nmonth > 0 And nmonth < 13 And nmonth <> m_month Then
        m_month = nmonth
        PropertyChanged "month"
        lblday_Click m_lbldayActive
        DisplayDate
        RaiseEvent monthChanged
    End If
End Property
Property Get year() As Integer
      year = m_Year
End Property
Property Let year(ByVal nYear As Integer)
'    If C_IS_THAI_DATE Then
'      nYear = nYear - 543
'    End If
    If nYear > 0 And nYear < 3000 And nYear <> m_Year Then
        m_Year = nYear
        PropertyChanged "Year"
        lblday_Click m_lbldayActive
        DisplayDate
        RaiseEvent YearChanged
    End If
End Property
Private Sub lblday_Click(index As Integer)
   Dim i As Long
    If lblDay(index).Caption <> "" Then
        
        lblToday(0).Caption = lblDay(index).Caption
        If C_IS_THAI_DATE Then
           lblToday(1).Caption = m_month & "/" & m_Year + 543
           txtYear.Text = m_Year + 543
        Else
           lblToday(1).Caption = m_month & "/" & m_Year
           txtYear.Text = m_Year
        End If
        
        cboMonth.listindex = m_month - 1
        
        If index = m_lbldayActive Then
            Exit Sub
        End If
        lblDay(m_lbldayActive).BackColor = lblDay(41).BackColor
        lblDay(m_lbldayActive).BackStyle = lblDay(41).BackStyle
        lblDay(m_lbldayActive).ForeColor = lblDay(m_lbldayActive).tag
        lblDay(m_lbldayActive).Font.Bold = False
        
        m_lbldayActive = index
        m_day = val(lblDay(m_lbldayActive).Caption)
        lblDay(m_lbldayActive).BackColor = m_ActivedayBackColor
        lblDay(m_lbldayActive).BackStyle = 1 'Opaque
        lblDay(m_lbldayActive).ForeColor = m_ActivedayForeColor
        lblDay(m_lbldayActive).Font.Bold = True
        If m_ActivedayStyle = 1 Then
            lblDayFocus.Move lblDay(m_lbldayActive).Left, lblDay(m_lbldayActive).Top
            lblDayFocus.Caption = lblDay(m_lbldayActive).Caption
        End If
        
        RaiseEvent dayChanged
    End If
End Sub
Private Sub NewYear(i As Integer)
    m_Year = m_Year + i
    RaiseEvent YearChanged
    DisplayDate
End Sub
Private Sub Newmonth(i As Integer)
    If i > 0 Then
        m_month = m_month + 1
        If m_month > 12 Then
            m_Year = m_Year + 1
            m_month = 1
        End If
    Else
        m_month = m_month - 1
        If month < 1 Then
            m_Year = m_Year - 1
            m_month = 12
        End If
    End If
    RaiseEvent monthChanged
    DisplayDate
End Sub


Private Sub lblToday_MouseDown(index As Integer, Button As Integer, Shift As Integer, X As Single, Y As Single)
    Dim diff As Integer
    
    diff = 1
    If Shift = 1 Then
      diff = 5
    End If
    Select Case index
         Case 2
            If Button = 1 Then
                NewYear diff
            ElseIf Button = 2 Then
                NewYear -diff
            End If
         Case 3, 4
            If Button = 1 Then
                Newmonth diff
            ElseIf Button = 2 Then
                Newmonth -diff
            End If
    End Select
End Sub

Private Sub txtYear_KeyPress(KeyAscii As Integer)
   If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
      If KeyAscii <> 13 And KeyAscii <> 8 Then
         KeyAscii = 0
      Else
         If KeyAscii = 13 Then
            If C_IS_THAI_DATE Then
               m_Year = CInt(val(txtYear.Text)) - 543
            Else
               m_Year = CInt(val(txtYear.Text))
            End If
            If m_Year < 544 Then
               m_Year = 544
            End If
            RaiseEvent YearChanged
            DisplayDate
         End If
      End If
   End If
End Sub

Private Sub UserControl_GotFocus()
    'shFocus.BorderWidth = 6
End Sub

Private Sub UserControl_Initialize()
   Dim i As Integer
   Dim j As Integer
 
   m_monthName(1, 1) = "January"
   m_monthName(1, 2) = "February"
   m_monthName(1, 3) = "March"
   m_monthName(1, 4) = "April"
   m_monthName(1, 5) = "May"
   m_monthName(1, 6) = "June"
   m_monthName(1, 7) = "July"
   m_monthName(1, 8) = "August"
   m_monthName(1, 9) = "September"
   m_monthName(1, 10) = "October"
   m_monthName(1, 11) = "November"
   m_monthName(1, 12) = "December"

   m_monthName(2, 1) = "มกราคม"
   m_monthName(2, 2) = "กุมภาพันธ์"
   m_monthName(2, 3) = "มีนาคม"
   m_monthName(2, 4) = "เมษายน"
   m_monthName(2, 5) = "พฤษภาคม"
   m_monthName(2, 6) = "มิถุนายน"
   m_monthName(2, 7) = "กรกฏาคม"
   m_monthName(2, 8) = "สิงหาคม"
   m_monthName(2, 9) = "กันยายน"
   m_monthName(2, 10) = "ตุลาคม"
   m_monthName(2, 11) = "พฤศจิกายน"
   m_monthName(2, 12) = "ธันวาคม"
 
   m_day = 1
   m_month = 1
   m_Year = 1
   m_dayCount = GetdayCount()
    
   For i = 0 To lblDay.count - 1
      lblDay(i).tag = lblDay(i).ForeColor
   Next i
   If C_IS_THAI_DATE Then
      j = 2
   Else
      j = 1
   End If
   For i = 1 To 12
      cboMonth.AddItem m_monthName(j, i)
   Next i
End Sub

Private Sub UserControl_InitProperties()
    m_dayBackStyle = 1
    m_ActivedayBackColor = 0
    m_ActivedayForeColor = &HFFFFFF
    UserControl.BackColor = &HFFFFFF
    
    m_day = VBA.day((Now))
    If m_day < 1 Then
        day = 1
    End If
    m_month = VBA.month(Now)
    If m_month < 1 Then
        month = 1
    End If
    m_Year = VBA.year(Now)
    If m_Year < 1 Then
        year = 1999
    End If
    Call DisplayDate
End Sub

Private Sub UserControl_KeyUp(KeyCode As Integer, Shift As Integer)
    Dim i As Integer
    Select Case KeyCode
        Case vbKeyDown
            i = m_lbldayActive + 7
            If i <= m_StartIndex + m_dayCount - 1 Then
                Call lblday_Click(i)
            End If
        Case vbKeyUp
            i = m_lbldayActive - 7
            If i >= m_StartIndex Then
                Call lblday_Click(i)
            End If
        Case vbKeyLeft
            If m_lbldayActive > m_StartIndex Then
                Call lblday_Click(m_lbldayActive - 1)
            End If
        Case vbKeyRight
            If m_lbldayActive < m_StartIndex + m_dayCount - 1 Then
                Call lblday_Click(m_lbldayActive + 1)
            End If
        Case vbKeyPageUp
            If Shift = 2 Then
                Call NewYear(-1)
            Else
                Call Newmonth(-1)
            End If
        Case vbKeyPageDown
            If Shift = 2 Then
                Call NewYear(1)
            Else
                Call Newmonth(1)
            End If
    End Select
End Sub

Private Sub UserControl_LostFocus()
    'shFocus.BorderWidth = 2
End Sub

Private Sub UserControl_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
   RaiseEvent MouseDown(Button, Shift, X, Y)
End Sub

Private Sub UserControl_ReadProperties(PropBag As PropertyBag)
    Set Picture = PropBag.ReadProperty("Picture", Nothing)
    m_dayBackStyle = PropBag.ReadProperty("dayBackStyle", 1)
    m_ActivedayBackColor = PropBag.ReadProperty("ActivedayBackColor", 0)
    m_ActivedayForeColor = PropBag.ReadProperty("ActivedayForeColor", &HFFFFFF)
    m_monthYearColor = PropBag.ReadProperty("monthYearColor ", vbYellow)
    'shFocus.BorderColor = PropBag.ReadProperty("FocusRectColor", &H80FF&)
    UserControl.BackColor = PropBag.ReadProperty("BackColor", &HFFFFFF)
    m_day = CInt(mID(Date2Str(Now), 9, 2))
    If m_day < 1 Then
        day = 1
    End If
    m_month = CInt(mID(Date2Str(Now), 6, 2))
    If m_month < 1 Then
        month = 1
    End If
    m_Year = CInt(Left$(Date2Str(Now), 4))
    If m_Year < 1 Then
        year = 1999
    End If
    Call DisplayDate
End Sub

Private Sub UserControl_Show()
    UserControl.Refresh
End Sub

Private Sub UserControl_WriteProperties(PropBag As PropertyBag)
    PropBag.WriteProperty "Picture", Picture, Nothing
    PropBag.WriteProperty "ActivedayBackColor", m_ActivedayBackColor, 0
    PropBag.WriteProperty "ActivedayForeColor", m_ActivedayForeColor, &HFFFFFF
    'PropBag.WriteProperty "FocusRectColor", shFocus.BorderColor, &H80FF&
    PropBag.WriteProperty "dayBackStyle", m_dayBackStyle, 1
    PropBag.WriteProperty "BackColor", UserControl.BackColor, &HFFFFFF
    'PropBag.WriteProperty "monthYearColor", lblToday(2).ForeColor, vbYellow
    PropBag.WriteProperty "day", m_day, 1
    PropBag.WriteProperty "month", m_month, 1
    PropBag.WriteProperty "Year", m_Year, 1999
End Sub
Private Function GetdayCount() As Integer
    Select Case m_month
        Case 1, 3, 5, 7, 8, 10, 12
            GetdayCount = 31
        Case 2
            If m_Year Mod 4 = 0 Or m_Year Mod 100 = 0 Then
                GetdayCount = 29
            Else
                GetdayCount = 28
            End If
        Case 4, 6, 9, 11
            GetdayCount = 30
    End Select
End Function
Private Sub DisplayDate()
    Dim d As Date
    Dim s As String
    Dim W As Integer
    Dim c As Integer
    Dim j As Integer
    Dim i As Integer

    
    'Find the max day in month
    s = Format$(m_Year, "0000") & "/" & Format$(m_month, "00") & "/01"
    d = DateSerial(m_Year, m_month, 1)
    W = Weekday(d, vbSunday)
    m_dayCount = GetdayCount()
    If m_day > m_dayCount Then
        m_day = m_dayCount
    End If
    
    s = Format$(m_Year, "0000") & "/" & Format$(m_month, "00") & "/" & Format(m_day, "00")
    d = DateSerial(m_Year, m_month, m_day)
           
    For i = W - 2 To 0 Step -1
        lblDay(i).Caption = ""
    Next i
    i = W - 1
    m_StartIndex = i
    For j = 1 To m_dayCount
        lblDay(i).Caption = j
        If j = m_day Then
            c = i
        Else
            lblDay(i).ForeColor = lblDay(i).tag
            lblDay(i).Font.Bold = False
        End If
        i = i + 1
    Next j
    Do While i < lblDay.count
        lblDay(i).Caption = ""
        i = i + 1
    Loop
    
    lblday_Click c
    m_lbldayActive = c
End Sub


