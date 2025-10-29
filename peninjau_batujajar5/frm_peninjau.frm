VERSION 5.00
Object = "{648A5603-2C6E-101B-82B6-000000000014}#1.1#0"; "MSCOMM32.OCX"
Begin VB.Form Form1 
   Appearance      =   0  'Flat
   BackColor       =   &H00C0C0C0&
   ClientHeight    =   9840
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15120
   Icon            =   "frm_peninjau.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   9840
   ScaleWidth      =   15120
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fra_tkrr 
      Appearance      =   0  'Flat
      BackColor       =   &H00004000&
      BorderStyle     =   0  'None
      Caption         =   "Frame2"
      ForeColor       =   &H80000008&
      Height          =   8450
      Left            =   0
      TabIndex        =   16
      Top             =   1360
      Visible         =   0   'False
      Width           =   8415
      Begin VB.TextBox txt_beritatkrr 
         Height          =   855
         Left            =   1680
         MaxLength       =   150
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   72
         Top             =   840
         Width           =   6495
      End
      Begin VB.CommandButton cmd_kirimtkrr 
         Height          =   735
         Left            =   2865
         MouseIcon       =   "frm_peninjau.frx":2EA5A
         MousePointer    =   99  'Custom
         Picture         =   "frm_peninjau.frx":2ED64
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   2280
         Width           =   2670
      End
      Begin VB.TextBox txt_tkrr 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   2
         Left            =   600
         MaxLength       =   4
         TabIndex        =   21
         Top             =   1340
         Width           =   855
      End
      Begin VB.TextBox txt_tkrr 
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Index           =   1
         Left            =   600
         MaxLength       =   4
         TabIndex        =   20
         Top             =   840
         Width           =   855
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   ".:: Berita ::."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4485
         TabIndex        =   73
         Top             =   600
         Width           =   1110
      End
      Begin VB.Label Label2 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "S T :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   300
         Left            =   120
         TabIndex        =   19
         Top             =   1370
         Width           =   390
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "S P :"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   300
         Left            =   120
         TabIndex        =   18
         Top             =   855
         Width           =   390
      End
      Begin VB.Image img_bgtkrr 
         Appearance      =   0  'Flat
         Height          =   8460
         Left            =   0
         Picture         =   "frm_peninjau.frx":33BC4
         Stretch         =   -1  'True
         Top             =   0
         Width           =   8445
      End
   End
   Begin VB.TextBox txt_berita_pibak 
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   60
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   70
      ToolTipText     =   "Berita"
      Top             =   4560
      Width           =   8350
   End
   Begin VB.OptionButton opt_berita 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Index           =   1
      Left            =   120
      TabIndex        =   52
      Top             =   2040
      Value           =   -1  'True
      Width           =   250
   End
   Begin VB.OptionButton opt_berita 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Index           =   4
      Left            =   120
      TabIndex        =   51
      Top             =   3900
      Width           =   250
   End
   Begin VB.OptionButton opt_berita 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Index           =   3
      Left            =   120
      TabIndex        =   50
      Top             =   3255
      Width           =   250
   End
   Begin VB.OptionButton opt_berita 
      Appearance      =   0  'Flat
      BackColor       =   &H00E0E0E0&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   375
      Index           =   2
      Left            =   120
      TabIndex        =   49
      Top             =   2625
      Width           =   250
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   2400
      MaxLength       =   5
      TabIndex        =   48
      Top             =   2040
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   2
      Left            =   3840
      MaxLength       =   5
      TabIndex        =   47
      Top             =   2040
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   3
      Left            =   5400
      MaxLength       =   5
      TabIndex        =   46
      ToolTipText     =   "Tinggi"
      Top             =   2040
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   4
      Left            =   7080
      MaxLength       =   5
      TabIndex        =   45
      ToolTipText     =   "Sudut Peta"
      Top             =   2040
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   5
      Left            =   2760
      MaxLength       =   5
      TabIndex        =   44
      ToolTipText     =   "Sudut Peta"
      Top             =   2625
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   6
      Left            =   5040
      MaxLength       =   5
      TabIndex        =   43
      Top             =   2625
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   7
      Left            =   7080
      MaxLength       =   5
      TabIndex        =   42
      ToolTipText     =   "Naik / Turun"
      Top             =   2625
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   8
      Left            =   1680
      MaxLength       =   5
      TabIndex        =   41
      Top             =   3255
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   10
      Left            =   4680
      MaxLength       =   5
      TabIndex        =   40
      ToolTipText     =   "Kiri / Kanan"
      Top             =   3255
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   11
      Left            =   6120
      MaxLength       =   5
      TabIndex        =   39
      ToolTipText     =   "Naik / Turun"
      Top             =   3255
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   12
      Left            =   7560
      MaxLength       =   5
      TabIndex        =   38
      ToolTipText     =   "Maju / Mundur"
      Top             =   3255
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.TextBox txt_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   9
      Left            =   3000
      MaxLength       =   5
      TabIndex        =   37
      ToolTipText     =   "Sudut Peta"
      Top             =   3255
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton cmd_berita 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2900
      MouseIcon       =   "frm_peninjau.frx":42432
      MousePointer    =   99  'Custom
      Picture         =   "frm_peninjau.frx":4273C
      Style           =   1  'Graphical
      TabIndex        =   36
      ToolTipText     =   "Kirim data"
      Top             =   5670
      Width           =   2670
   End
   Begin VB.CommandButton cmd_tunggu 
      BackColor       =   &H00808080&
      Caption         =   "Tunggu"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   60
      Style           =   1  'Graphical
      TabIndex        =   35
      ToolTipText     =   "shortcut"
      Top             =   5600
      Width           =   975
   End
   Begin VB.CommandButton cmd_ganti 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Ganti"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   60
      Style           =   1  'Graphical
      TabIndex        =   34
      ToolTipText     =   "shortcut"
      Top             =   6050
      Width           =   975
   End
   Begin VB.CommandButton cmd_silakan 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Silakan"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1030
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   33
      ToolTipText     =   "shortcut"
      Top             =   5600
      Width           =   975
   End
   Begin VB.CommandButton cmd_hapus 
      BackColor       =   &H00808080&
      Caption         =   "Hapus"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   1030
      MaskColor       =   &H00FFFFFF&
      Style           =   1  'Graphical
      TabIndex        =   32
      ToolTipText     =   "shortcut"
      Top             =   6050
      Width           =   975
   End
   Begin VB.CommandButton cmd_krmposisi 
      Appearance      =   0  'Flat
      Height          =   735
      Left            =   4455
      MouseIcon       =   "frm_peninjau.frx":4759C
      MousePointer    =   99  'Custom
      Picture         =   "frm_peninjau.frx":478A6
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   555
      Width           =   2655
   End
   Begin VB.TextBox txt_posid 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   600
      MaxLength       =   20
      TabIndex        =   26
      Top             =   945
      Width           =   3750
   End
   Begin VB.TextBox txt_posti 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3495
      MaxLength       =   4
      TabIndex        =   25
      Top             =   510
      Width           =   855
   End
   Begin VB.TextBox txt_posy 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2040
      MaxLength       =   5
      TabIndex        =   24
      Top             =   510
      Width           =   855
   End
   Begin VB.TextBox txt_posx 
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   600
      MaxLength       =   5
      TabIndex        =   23
      Top             =   510
      Width           =   855
   End
   Begin VB.CommandButton cmd_tkrr 
      BackColor       =   &H000080FF&
      Caption         =   "TKRR"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   7200
      MouseIcon       =   "frm_peninjau.frx":4BF70
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   555
      Width           =   1095
   End
   Begin VB.CommandButton cmd_rekan 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   8420
      MouseIcon       =   "frm_peninjau.frx":4C27A
      MousePointer    =   99  'Custom
      Picture         =   "frm_peninjau.frx":4C584
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Kirim data"
      Top             =   8410
      Width           =   2670
   End
   Begin VB.TextBox txt_berita_peninjau 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   8420
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   14
      Top             =   7470
      Width           =   6765
   End
   Begin VB.TextBox txt_kor 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   1
      Left            =   600
      MaxLength       =   5
      TabIndex        =   12
      ToolTipText     =   "Kiri / Kanan"
      Top             =   7110
      Width           =   855
   End
   Begin VB.TextBox txt_kor 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   3
      Left            =   600
      MaxLength       =   5
      TabIndex        =   9
      ToolTipText     =   "Naik / Turun"
      Top             =   8070
      Width           =   855
   End
   Begin VB.TextBox txt_kor 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Index           =   2
      Left            =   600
      MaxLength       =   5
      TabIndex        =   8
      ToolTipText     =   "Maju / Mundur"
      Top             =   7605
      Width           =   855
   End
   Begin VB.CommandButton cmd_kor 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   2882
      MouseIcon       =   "frm_peninjau.frx":50A53
      MousePointer    =   99  'Custom
      Picture         =   "frm_peninjau.frx":50D5D
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Kirim data"
      Top             =   8940
      Width           =   2670
   End
   Begin VB.CommandButton cmd_tpl 
      BackColor       =   &H0000C0C0&
      Caption         =   "T P L"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3135
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "shortcut"
      Top             =   8520
      Width           =   975
   End
   Begin VB.CommandButton cmd_hps 
      BackColor       =   &H0000C0C0&
      Caption         =   "Hapus"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   4335
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "shortcut"
      Top             =   8520
      Width           =   975
   End
   Begin VB.TextBox txt_berita_koreksi 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1010
      Left            =   1560
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   3
      Top             =   7440
      Width           =   6795
   End
   Begin VB.ListBox lst_tmp 
      Height          =   255
      Left            =   3720
      TabIndex        =   2
      Top             =   7800
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Timer timer_blinking 
      Enabled         =   0   'False
      Interval        =   500
      Left            =   5760
      Top             =   7920
   End
   Begin VB.ListBox lst_inbox 
      Appearance      =   0  'Flat
      BackColor       =   &H00C0FFFF&
      Height          =   1005
      ItemData        =   "frm_peninjau.frx":5524F
      Left            =   11420
      List            =   "frm_peninjau.frx":55251
      TabIndex        =   1
      ToolTipText     =   "Pesan masuk"
      Top             =   8820
      Width           =   2175
   End
   Begin MSCommLib.MSComm mscom 
      Left            =   10440
      Top             =   4680
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
      DTREnable       =   -1  'True
      Handshaking     =   1
      OutBufferSize   =   1024
      RThreshold      =   1
      SThreshold      =   1
   End
   Begin VB.TextBox txt_log 
      BackColor       =   &H00C0FFC0&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6105
      Left            =   8420
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   0
      Top             =   460
      Width           =   6750
   End
   Begin VB.Image img_enindo 
      Appearance      =   0  'Flat
      Height          =   680
      Left            =   8420
      Picture         =   "frm_peninjau.frx":55253
      Stretch         =   -1  'True
      Top             =   9150
      Width           =   2670
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   ".:Berita :."
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   4125
      TabIndex        =   71
      Top             =   7200
      Width           =   1665
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "X: "
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   1
      Left            =   2040
      TabIndex        =   69
      Top             =   2085
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Y: "
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   2
      Left            =   3480
      TabIndex        =   68
      Top             =   2085
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Ti:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   3
      Left            =   4920
      TabIndex        =   67
      ToolTipText     =   "Tinggi"
      Top             =   2085
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "SP:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   4
      Left            =   6600
      TabIndex        =   66
      ToolTipText     =   "Sudut Peta"
      Top             =   2085
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "SP:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   5
      Left            =   2280
      TabIndex        =   65
      ToolTipText     =   "Sudut Peta"
      Top             =   2670
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "JARAK:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   6
      Left            =   4080
      TabIndex        =   64
      Top             =   2670
      Visible         =   0   'False
      Width           =   900
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Tu:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   7
      Left            =   6600
      TabIndex        =   63
      ToolTipText     =   "Naik / Turun"
      Top             =   2670
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Dari"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   8
      Left            =   1080
      TabIndex        =   62
      Top             =   3300
      Visible         =   0   'False
      Width           =   600
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Ki:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   10
      Left            =   4200
      TabIndex        =   61
      ToolTipText     =   "Kiri / Kanan"
      Top             =   3300
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Tu:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   11
      Left            =   5640
      TabIndex        =   60
      ToolTipText     =   "Naik / Turun"
      Top             =   3300
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Ma:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   12
      Left            =   7080
      TabIndex        =   59
      ToolTipText     =   "Maju / Mundur"
      Top             =   3300
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label lbl_berita 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "SP:"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   270
      Index           =   9
      Left            =   2565
      TabIndex        =   58
      ToolTipText     =   "Sudut Peta"
      Top             =   3315
      Visible         =   0   'False
      Width           =   450
   End
   Begin VB.Label lbl_opsi 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Koordinat"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   270
      Index           =   1
      Left            =   480
      TabIndex        =   57
      Top             =   2085
      Width           =   1350
   End
   Begin VB.Label lbl_opsi 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Arah&&Jarak"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   270
      Index           =   2
      Left            =   480
      TabIndex        =   56
      Top             =   2670
      Width           =   1500
   End
   Begin VB.Label lbl_opsi 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "TPK"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   270
      Index           =   3
      Left            =   480
      TabIndex        =   55
      Top             =   3300
      Width           =   450
   End
   Begin VB.Label lbl_opsi 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   "Kirim Berita Saja"
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000C0&
      Height          =   270
      Index           =   4
      Left            =   480
      TabIndex        =   54
      Top             =   3945
      Width           =   2550
   End
   Begin VB.Label lbl_beritapt 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C0C0C0&
      BackStyle       =   0  'Transparent
      Caption         =   ".:Berita:."
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   3450
      TabIndex        =   53
      Top             =   4320
      Width           =   1515
   End
   Begin VB.Image img_bgpt 
      Appearance      =   0  'Flat
      Height          =   5200
      Left            =   15
      Picture         =   "frm_peninjau.frx":59C50
      Stretch         =   -1  'True
      Top             =   1365
      Width           =   8415
   End
   Begin VB.Label Label6 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Id :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   120
      TabIndex        =   30
      Top             =   975
      Width           =   405
   End
   Begin VB.Label Label5 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Ti:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   3165
      TabIndex        =   29
      Top             =   540
      Width           =   300
   End
   Begin VB.Label Label4 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "Y :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   300
      Left            =   1680
      TabIndex        =   28
      Top             =   540
      Width           =   345
   End
   Begin VB.Label Label3 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "X  :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   300
      Left            =   120
      TabIndex        =   27
      Top             =   540
      Width           =   420
   End
   Begin VB.Image Image7 
      Height          =   15
      Left            =   11280
      Top             =   9840
      Width           =   3855
   End
   Begin VB.Image img_krmjauki 
      Appearance      =   0  'Flat
      Height          =   450
      Left            =   8430
      Picture         =   "frm_peninjau.frx":600AC
      Stretch         =   -1  'True
      Top             =   7040
      Width           =   6765
   End
   Begin VB.Image img_krmjauka 
      Appearance      =   0  'Flat
      Height          =   450
      Left            =   8430
      Picture         =   "frm_peninjau.frx":64492
      Stretch         =   -1  'True
      Top             =   7040
      Width           =   6765
   End
   Begin VB.Image img_jauki 
      Appearance      =   0  'Flat
      Height          =   450
      Left            =   8430
      Picture         =   "frm_peninjau.frx":68919
      Top             =   6570
      Width           =   6735
   End
   Begin VB.Image img_posisipeninjau 
      Appearance      =   0  'Flat
      Height          =   1365
      Left            =   15
      Picture         =   "frm_peninjau.frx":6CF06
      Stretch         =   -1  'True
      Top             =   15
      Width           =   8415
   End
   Begin VB.Label lbl_kor 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H0080C0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "Ki:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   285
      Index           =   1
      Left            =   120
      TabIndex        =   13
      ToolTipText     =   "Kiri / Kanan"
      Top             =   7155
      Width           =   330
   End
   Begin VB.Label lbl_kor 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H0080C0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "Tu:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   285
      Index           =   3
      Left            =   120
      TabIndex        =   11
      ToolTipText     =   "Naik / Turun"
      Top             =   8115
      Width           =   390
   End
   Begin VB.Label lbl_kor 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H0080C0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "Ma:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   285
      Index           =   2
      Left            =   120
      TabIndex        =   10
      ToolTipText     =   "Maju / Mundur"
      Top             =   7665
      Width           =   420
   End
   Begin VB.Image img_logopeninjau 
      Appearance      =   0  'Flat
      BorderStyle     =   1  'Fixed Single
      Height          =   1395
      Left            =   13970
      Picture         =   "frm_peninjau.frx":7221C
      Stretch         =   -1  'True
      Top             =   8415
      Width           =   1155
   End
   Begin VB.Label lbl_pesan 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Pesan Baru"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   345
      Left            =   11420
      TabIndex        =   7
      Top             =   8415
      Width           =   2175
   End
   Begin VB.Image img_bgkoreksi 
      Appearance      =   0  'Flat
      Height          =   3270
      Left            =   10
      Picture         =   "frm_peninjau.frx":79446
      Stretch         =   -1  'True
      Top             =   6560
      Width           =   8415
   End
   Begin VB.Image Image5 
      Appearance      =   0  'Flat
      Height          =   450
      Left            =   8420
      Picture         =   "frm_peninjau.frx":7EDF1
      Stretch         =   -1  'True
      Top             =   10
      Width           =   6765
   End
   Begin VB.Image img_jauka 
      Appearance      =   0  'Flat
      Height          =   450
      Left            =   8430
      Picture         =   "frm_peninjau.frx":8377D
      Top             =   6570
      Width           =   6735
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private opsiberita As Integer
Private pibakAktif As String
Private dataAsli As String
Private teksFile As String
Private Sub cmd_berita_Click() 'kirim khusus ke pibak
    Call kirimBeritakePibak
End Sub
Private Sub cmd_ganti_Click()
    txt_berita_pibak.Text = txt_berita_pibak.Text & " Ganti"
End Sub

Private Sub cmd_hapus_Click()
    txt_berita_pibak.Text = ""
End Sub

Private Sub cmd_hps_Click()
    txt_berita_koreksi.Text = ""
End Sub
Private Sub cmd_posisi_Click()
On Error GoTo pesan
Dim stringPosisi As String
    
    stringPosisi = "Ko " & txt_posx.Text & "-" & txt_posy.Text & " Ti" & txt_posti.Text & "~"
    mscom.OutBufferCount = 0
    mscom.Output = Trim(obj.ambil_id_PC(App.Path & "\id_pc.txt")) & "~" & Trim(obj.ambil_id_PC(App.Path & "\pibak.txt")) & "~" & stringPosisi & "~0" & Chr(222) & vbCrLf
    txt_log.Text = txt_log.Text & vbCrLf & "[" & obj.waktuHost & "] OUT ke Pibak : " & Replace(stringPosisi, "~", " ")
    DoEvents
    Exit Sub
    
    
pesan:
MsgBox "Pengiriman ilegal, cek koneksi port serial", vbCritical, "Pesan Error"
End Sub

Private Sub cmd_kirimtkrr_Click()
On Error GoTo pesan
    strdikirim = "TKR " & txt_tkrr(1).Text & " " & txt_tkrr(2).Text & "~" & txt_beritatkrr.Text
    strKrm = "[" & obj.waktuHost & "] OUT ke Pibak : " & Replace(strdikirim, "~", "")
    
    teksFile = App.Path & "\" & obj.namaPC(App.Path & "\id_pc.txt") & "_" & Format(Now, "dd_mm_yyyy__HH am/pm") & "_log.txt"
    Call obj.tulisLog(strKrm, teksFile)
    
    dataKrm = Trim(obj.ambil_id_PC(App.Path & "\id_pc.txt")) & "~" & Trim(obj.ambil_id_PC(App.Path & "\pibak.txt")) & "~" & strdikirim & "~" & obj.waktuHost & "~0"
    mscom.Output = obj.sandi(dataKrm, True) & Chr(222) & vbCrLf
    txt_log.Text = txt_log.Text & vbCrLf & strKrm
    DoEvents
    Exit Sub
    
    
pesan:
MsgBox "Pengiriman ilegal, cek koneksi port serial", vbCritical, "Pesan Error"
End Sub

Private Sub cmd_krmposisi_Click()
On Error GoTo pesan
Dim stringPosisi As String
    
    stringPosisi = "Pos " & txt_posx.Text & "-" & txt_posy.Text & " Ti" & txt_posti.Text & " Id" & txt_posid.Text & "~"
    
    strKrm = "[" & obj.waktuHost & "] OUT ke Pibak : " & Replace(stringPosisi, "~", " ")
    teksFile = App.Path & "\" & obj.namaPC(App.Path & "\id_pc.txt") & "_" & Format(Now, "dd_mm_yyyy__HH am/pm") & "_log.txt"
    Call obj.tulisLog(strKrm, teksFile)
    
    dataKrm = Trim(obj.ambil_id_PC(App.Path & "\id_pc.txt")) & "~" & Trim(obj.ambil_id_PC(App.Path & "\pibak.txt")) & "~" & stringPosisi & "~" & obj.waktuHost & "~0"
    mscom.OutBufferCount = 0
    mscom.Output = obj.sandi(dataKrm, True) & Chr(222) & vbCrLf
    txt_log.Text = txt_log.Text & vbCrLf & strKrm
    DoEvents
    Exit Sub
    
    
pesan:
MsgBox "Pengiriman ilegal, cek koneksi port serial", vbCritical, "Pesan Error"
End Sub

Private Sub cmd_rekan_Click()
On Error GoTo pesan
    strKrm = "[" & obj.waktuHost & "] OUT ke " & obj.namaRekan(App.Path & "\id_pc.txt") & " : " & txt_berita_peninjau.Text
    txt_log.Text = txt_log.Text & vbCrLf & strKrm
    
    teksFile = App.Path & "\" & obj.namaPC(App.Path & "\id_pc.txt") & "_" & Format(Now, "dd_mm_yyyy__HH am/pm") & "_log.txt"
    Call obj.tulisLog(strKrm, teksFile)
    
    dataKrm = Trim(obj.ambil_id_PC(App.Path & "\id_pc.txt")) & "~" & Trim(obj.ambil_id_PC(App.Path & "\rekan.txt")) & "~~" & txt_berita_peninjau.Text & "~" & obj.waktuHost & "~0" & Chr(222) & vbCrLf
    mscom.OutBufferCount = 0
    mscom.Output = obj.sandi(dataKrm, True) & Chr(222) & vbCrLf
    DoEvents
    Exit Sub
    
    
pesan:
MsgBox "Pengiriman ilegal, cek koneksi port serial", vbCritical, "Pesan Error"
End Sub

Private Sub cmd_kor_Click() 'kirim khusus ke pibak
On Error GoTo pesan
Dim stringKoreksi As String
    
    stringKoreksi = lbl_kor(1).Caption & txt_kor(1).Text & " " & lbl_kor(2).Caption & txt_kor(2).Text
    stringKoreksi = stringKoreksi & " " & lbl_kor(3).Caption & txt_kor(3).Text & "~" & txt_berita_koreksi.Text
    
    strKrm = "[" & obj.waktuHost & "] OUT ke Pibak : " & Replace(stringKoreksi, "~", " ")
    teksFile = App.Path & "\" & obj.namaPC(App.Path & "\id_pc.txt") & "_" & Format(Now, "dd_mm_yyyy__HH am/pm") & "_log.txt"
    Call obj.tulisLog(strKrm, teksFile)
    
    dataKrm = Trim(obj.ambil_id_PC(App.Path & "\id_pc.txt")) & "~" & Trim(obj.ambil_id_PC(App.Path & "\pibak.txt")) & "~" & stringKoreksi & "~" & obj.waktuHost & "~0"
    mscom.OutBufferCount = 0
    mscom.Output = obj.sandi(dataKrm, True) & Chr(222) & vbCrLf
    txt_log.Text = txt_log.Text & vbCrLf & strKrm
    DoEvents
    Exit Sub
    
    
pesan:
MsgBox "Pengiriman ilegal, cek koneksi port serial", vbCritical, "Pesan Error"
End Sub
Private Sub cmd_silakan_Click()
    txt_berita_pibak.Text = txt_berita_pibak.Text & " Silakan"
End Sub
Private Sub cmd_tkrr_Click()
    If cmd_tkrr.Caption = "TKRR" Then
        cmd_tkrr.Caption = "NON TKRR"
        fra_tkrr.Visible = True
    Else
        cmd_tkrr.Caption = "TKRR"
        fra_tkrr.Visible = False
    End If
End Sub

Private Sub cmd_tpl_Click()
    txt_berita_koreksi.Text = txt_berita_koreksi.Text & " TPL"
End Sub

Private Sub cmd_tunggu_Click()
    txt_berita_pibak.Text = txt_berita_pibak.Text & " Tunggu"
End Sub

Private Sub Form_Load()
On Error GoTo pesan
    Set obj = CreateObject("soni.clssoni")
    
    If UCase(Mid(obj.ambil_id_PC(App.Path & "\id_pc.txt"), 2, 1)) = "I" Then
        img_jauki.Visible = True
        img_jauka.Visible = False
    Else
        img_jauka.Visible = True
        img_jauki.Visible = False
    End If
    
    If obj.namaRekan(App.Path & "\id_pc.txt") = "JAUKA" Then
        img_krmjauka.Visible = True
        img_krmjauki.Visible = False
    Else
        img_krmjauki.Visible = True
        img_krmjauka.Visible = False
    End If
    
    opsiberita = 1
    mscom.PortOpen = True
    DoEvents
    
    Exit Sub
    
pesan:
   MsgBox "Koneksi ke Radio RF gagal mohon cek", vbCritical, "pesan"
   End
End Sub
Private Sub Form_Unload(Cancel As Integer)
    End
End Sub
Private Function validasiAngka(ByVal karakter As Integer) As Integer
    If karakter > 47 And karakter < 58 Or karakter = 8 Then
        validasiAngka = karakter
    Else
        validasiAngka = 0
    End If
End Function

Private Sub Image5_DblClick()
    frm_data.Show vbModal
End Sub

Private Sub lbl_berita_DblClick(Index As Integer)
    Select Case Index
        Case 7, 11
            If lbl_berita(Index).Caption = "Tu:" Then
                lbl_berita(Index).Caption = "Na:"
            Else
                lbl_berita(Index).Caption = "Tu:"
            End If
        Case 10
            If lbl_berita(Index).Caption = "Ki:" Then
                lbl_berita(Index).Caption = "Ka:"
            Else
                lbl_berita(Index).Caption = "Ki:"
            End If
        Case 12
            If lbl_berita(Index).Caption = "Ma:" Then
                lbl_berita(Index).Caption = "Mu:"
            Else
                lbl_berita(Index).Caption = "Ma:"
            End If
    End Select
End Sub
    
Private Sub lbl_kor_Click(Index As Integer)
    Select Case Index
        Case 1
            If lbl_kor(Index).Caption = "Ki:" Then
                lbl_kor(Index).Caption = "Ka:"
            Else
                lbl_kor(Index).Caption = "Ki:"
            End If
        Case 3
            If lbl_kor(Index).Caption = "Tu:" Then
                lbl_kor(Index).Caption = "Na:"
            Else
                lbl_kor(Index).Caption = "Tu:"
            End If
        Case 2
            If lbl_kor(Index).Caption = "Ma:" Then
                lbl_kor(Index).Caption = "Mu:"
            Else
                lbl_kor(Index).Caption = "Ma:"
            End If
    End Select
End Sub

Private Sub lst_inbox_DblClick()
On Error Resume Next

    idlistclick = lst_inbox.ListIndex
    txt_log.Text = txt_log.Text & vbCrLf & lst_tmp.List(idlistclick)
    lst_inbox.RemoveItem (idlistclick)
    lst_tmp.RemoveItem (idlistclick)

    If lst_inbox.ListCount <= 0 Then
        timer_blinking.Enabled = False
        lst_inbox.Visible = False
        lbl_pesan.Visible = True
    End If
End Sub

Private Sub mscom_OnComm()
On Error GoTo resetBuffer
Dim dataPart As String
Dim dataInbox As String

    If mscom.CommEvent = comEvReceive Then
        dataPart = mscom.Input
        If InStr(dataPart, Chr(222)) = 0 Then
            dataAsli = dataAsli & dataPart
        Else
            dataAsli = dataAsli & dataPart
            sisuma = dataAsli
            frm_data.txt_data.Text = dataAsli
            dataAsli = obj.sandi(dataAsli, False) 'dekrip data

            '---------->proses
            segmenData = Split(Trim(dataAsli), "~")
            dataReceiver = segmenData(0) & "~" & segmenData(1) & "~" & segmenData(2) & "~" & segmenData(3) & "~" & segmenData(4) & "~" & Left(segmenData(5), 1)
            
            segmenData = Split(Trim(dataReceiver), "~")
            
            If Left(segmenData(5), 1) = "2" Then 'set waktu
                dataWaktu = Split(segmenData(4), "|")
                Date = dataWaktu(0)
                Time = dataWaktu(1)
            Else
                If UCase(segmenData(1)) = UCase(obj.ambil_id_PC(App.Path & "\id_pc.txt")) Then 'data untuk kita
                    onlyData = segmenData(2) & " " & segmenData(3)
                    
                    If UCase(Left(segmenData(0), 1)) = "P" Then
                        dataDari = "Pibak"
                    Else
                        If UCase(Mid(segmenData(0), 2, 1)) = "I" Then
                            dataDari = "JAUKI"
                        ElseIf UCase(Mid(segmenData(0), 2, 1)) = "A" Then
                            dataDari = "JAUKA"
                        Else
                            dataDari = "unknown"
                        End If
                    End If
                    
                    '---->cek data ceksum ato masuk ato set datetime
                    Select Case Left(segmenData(5), 1)
                        Case "1" 'data ceksum
                            teksdicari = segmenData(4) & "]"
                            txt_log.Text = Replace(txt_log.Text, teksdicari, teksdicari & "[DTRM]")
                        Case "0"
                            '-----> kirim ceksum dulu ke lawan
                            dataKrm = segmenData(1) & "~" & segmenData(0) & "~" & segmenData(2) & "~" & segmenData(3) & "~" & segmenData(4) & "~1"
                            mscom.OutBufferCount = 0
                            mscom.Output = obj.sandi(dataKrm, True) & Chr(222) & vbCrLf
                            DoEvents
                            
                            dataInbox = "[" & segmenData(4) & "] IN dari " & dataDari & " : " & onlyData 'full data
                            teksFile = App.Path & "\" & obj.namaPC(App.Path & "\id_pc.txt") & "_" & Format(Now, "dd_mm_yyyy__HH am/pm") & "_log.txt"
                            Call obj.tulisLog(dataInbox, teksFile)
                            lst_tmp.AddItem (dataInbox) 'tampung di list temporary
                            
                            listInbox = "[" & segmenData(4) & "] " & dataDari 'daftar inbox
                            lst_inbox.Visible = True
                            lst_inbox.AddItem (listInbox)
                            
                            timer_blinking.Enabled = True 'flashing new message alert
                    End Select
                End If
            End If
            
            '---------->reset buffer input
            dataAsli = ""
            mscom.InBufferCount = 0
        End If
        
    End If
    Exit Sub
    
resetBuffer:
    '---------->reset buffer input
    dataAsli = ""
    mscom.InBufferCount = 0
End Sub
Private Sub opt_berita_Click(Index As Integer)
    opsiberita = Index
    Select Case opsiberita
        Case 1
            Call aturInputan(1, 4)
        Case 2
            Call aturInputan(5, 7)
        Case 3
            Call aturInputan(8, 12)
        Case 4
            Call aturInputan(13, 0)
    End Select
    
End Sub
Private Sub aturInputan(ByVal awal As Byte, ByVal akhir As Byte)
    Dim n As Byte
    
    'atur label
    For n = 1 To lbl_berita.UBound
        If n < awal Or n > akhir Then
            lbl_berita(n).Visible = False
        Else
            lbl_berita(n).Visible = True
        End If
    Next n
    
    'atur textbox
    For n = 1 To txt_berita.UBound
        If n < awal Or n > akhir Then
            txt_berita(n).Visible = False
        Else
            txt_berita(n).Visible = True
        End If
    Next n
End Sub
Private Sub timer_blinking_Timer()
    lbl_pesan.Visible = Not lbl_pesan.Visible
End Sub

Private Sub txt_berita_KeyPress(Index As Integer, KeyAscii As Integer)
    If Index <> 8 Then KeyAscii = validasiAngka(KeyAscii)
End Sub

Private Sub txt_kor_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = validasiAngka(KeyAscii)
End Sub
Private Sub txt_log_DblClick()
    txt_log.Text = ""
End Sub

Private Sub txt_pos_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = validasiAngka(KeyAscii)
End Sub
Private Function stringBerita() As String
    Select Case opsiberita
        Case 1
            stringBerita = "Ko " & txt_berita(1).Text & "-" & txt_berita(2).Text & " Ti" & txt_berita(3).Text & " SP" & txt_berita(4).Text & "~" & txt_berita_pibak.Text
        Case 2
            stringBerita = "SP" & txt_berita(5).Text & " Jarak" & txt_berita(6).Text & " " & lbl_berita(7).Caption & txt_berita(7).Text & "~" & txt_berita_pibak.Text
        Case 3
            stringBerita = "Dari" & txt_berita(8).Text & " SP" & txt_berita(9).Text & " " & lbl_berita(10).Caption & txt_berita(10).Text _
            & " " & lbl_berita(11).Caption & txt_berita(11).Text & " " & lbl_berita(12).Caption & txt_berita(12).Text & "~" & txt_berita_pibak.Text
        Case 4
            stringBerita = "~" & txt_berita_pibak.Text
    End Select
End Function
Private Sub kirimBeritakePibak()
On Error GoTo pesan
    strKrm = "[" & obj.waktuHost & "] OUT ke Pibak : " & Replace(stringBerita, "~", " ")
    
    teksFile = App.Path & "\" & obj.namaPC(App.Path & "\id_pc.txt") & "_" & Format(Now, "dd_mm_yyyy__HH am/pm") & "_log.txt"
    Call obj.tulisLog(strKrm, teksFile)
    
    dataKrm = Trim(obj.ambil_id_PC(App.Path & "\id_pc.txt")) & "~" & Trim(obj.ambil_id_PC(App.Path & "\pibak.txt")) & "~" & stringBerita & "~" & obj.waktuHost & "~0"
    mscom.Output = obj.sandi(dataKrm, True) & Chr(222) & vbCrLf
    txt_log.Text = txt_log.Text & vbCrLf & strKrm
    DoEvents
    Exit Sub
    
    
pesan:
MsgBox "Pengiriman ilegal, cek koneksi port serial", vbCritical, "Pesan Error"
End Sub
Private Sub txt_tkrr_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = validasiAngka(KeyAscii)
End Sub
