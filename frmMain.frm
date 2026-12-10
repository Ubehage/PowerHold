VERSION 5.00
Begin VB.Form frmMain
   BackColor       =   &H00202020&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "PowerHold"
   ClientHeight    =   5250
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   9120
   BeginProperty Font
      Name            =   "Consolas"
      Size            =   11.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   -1  'True
   ScaleHeight     =   5250
   ScaleWidth      =   9120
   ShowInTaskbar   =   -1  'True
   StartUpPosition =   3  'Windows Default
   Begin VB.Timer tmrTick
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   0
      Top             =   0
   End
   Begin PowerHold.StatusBar Status1
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   12
      Top             =   4935
      Width           =   9120
      _ExtentX        =   16087
      _ExtentY        =   556
   End
   Begin PowerHold.PowerStatus pwStatus
      Height          =   4800
      Left            =   30
      TabIndex        =   13
      Top             =   30
      Width           =   5100
      _ExtentX        =   8996
      _ExtentY        =   8467
   End
   Begin PowerHold.Frame fraHold
      Height          =   3300
      Left            =   5250
      TabIndex        =   0
      Top             =   30
      Width           =   3800
      _ExtentX        =   6703
      _ExtentY        =   5821
      Caption         =   "Hold"
      Begin PowerHold.CheckBox chkSystem
         Height          =   300
         Left            =   120
         TabIndex        =   1
         Top             =   390
         Width           =   2900
         _ExtentX        =   5115
         _ExtentY        =   529
         Caption         =   "Keep the PC awake"
         Value           =   1
      End
      Begin PowerHold.CheckBox chkDisplay
         Height          =   300
         Left            =   120
         TabIndex        =   2
         Top             =   780
         Width           =   2900
         _ExtentX        =   5115
         _ExtentY        =   529
         Caption         =   "Keep the display on"
         Value           =   1
      End
      Begin PowerHold.RadioButton optUntil
         Height          =   660
         Left            =   120
         TabIndex        =   3
         Top             =   1440
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   1164
         Caption         =   "Until stopped"
         Value           =   -1  'True
      End
      Begin PowerHold.RadioButton optTimer
         Height          =   660
         Left            =   1785
         TabIndex        =   4
         Top             =   1440
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   1164
         Caption         =   "Timer"
      End
      Begin VB.TextBox txtMinutes
         Appearance      =   0  'Flat
         BackColor       =   &H00202020&
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Left            =   1080
         MaxLength       =   4
         TabIndex        =   5
         Text            =   "60"
         Top             =   2220
         Width           =   720
      End
      Begin PowerHold.CheckBox chkOnTop
         Height          =   300
         Left            =   120
         TabIndex        =   6
         Top             =   2760
         Width           =   3300
         _ExtentX        =   5821
         _ExtentY        =   529
         Caption         =   "Keep this window on top"
      End
      Begin VB.Label lblRange
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(1-1440)"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   1920
         TabIndex        =   11
         Top             =   2265
         Width           =   840
      End
      Begin VB.Label lblMinutes
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Minutes"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   120
         TabIndex        =   10
         Top             =   2265
         Width           =   735
      End
      Begin VB.Label lblDisplayNote
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "(also stops the screensaver)"
         BeginProperty Font
            Name            =   "Consolas"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   210
         Left            =   450
         TabIndex        =   9
         Top             =   1110
         Width           =   2940
      End
   End
   Begin PowerHold.Button cmdHold
      Height          =   795
      Left            =   5800
      TabIndex        =   7
      Top             =   3450
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "HOLD"
      ButtonStyle     =   2
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
   Begin PowerHold.Button cmdRelease
      Height          =   795
      Left            =   5800
      TabIndex        =   8
      Top             =   4400
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1402
      Caption         =   "RELEASE"
      Enabled         =   0   'False
      ButtonStyle     =   1
      FontName        =   "Consolas"
      FontSize        =   11.25
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'PowerHold's main window (WORKPLAN T1.4): the Power Status panel, the Hold options and the HOLD (green) /
'RELEASE (red) buttons (Design.md, "Button colors"). The holding itself is done by modPower.

Dim m_Holding As Boolean
Dim m_Timed As Boolean
Dim m_EndTime As Date
Dim m_Message As String  'for the status bar while not holding, until the next action

'The options as they are saved: changed by the user, never by the command line (WORKPLAN T1.5).
Dim s_System As Boolean
Dim s_Display As Boolean
Dim s_Mode As Long
Dim s_Minutes As String

Friend Sub SetForm()
  Me.Caption = GetApplicationName
  LoadUISettings
  ApplyCommandLine
  If Not HoldStopsScreensaver() Then lblDisplayNote.Caption = ("(also stops the screensaver" & vbCrLf & " on Windows 7 and later)")
  MoveObjects
  UpdateAll
  If CmdOptions.Minimized Then Me.WindowState = vbMinimized
  Me.Show
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
  tmrTick.Enabled = True
  If CmdOptions.Hold Then
    If CanHold() Then
      StartHold
    Else
      m_Message = "/hold: nothing to hold. Choose what to keep on."
      UpdateAll
    End If
  End If
End Sub

'All positions come from here (Design.md, section 4). The window is fixed and sizes itself to its content:
'the Hold frame with the two big buttons under it on the right, the Power Status panel as high on the left.
Private Sub MoveObjects()
  Dim pX As Long, pY As Long, w As Long, t As Long, h As Long, half As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  On Error GoTo MoveError
  'The Hold frame is as wide as its widest row. The form's font is the radio buttons' font.
  w = ((Me.TextWidth("Until stopped") + (pX * 12)) * 2)
  If chkSystem.Width > w Then w = chkSystem.Width
  If chkDisplay.Width > w Then w = chkDisplay.Width
  If chkOnTop.Width > w Then w = chkOnTop.Width
  t = ((chkDisplay.Height + (pX * 5)) + lblDisplayNote.Width)
  If t > w Then w = t
  w = (w + (pX * 16))
  pwStatus.Move (pX * 2), (pY * 2), pwStatus.NeededWidth
  fraHold.Move ((pwStatus.Left + pwStatus.Width) + (pX * 8)), pwStatus.Top, w
  chkSystem.Move (pX * 8), (pY * 26)
  chkDisplay.Move chkSystem.Left, ((chkSystem.Top + chkSystem.Height) + (pY * 6))
  lblDisplayNote.Move ((chkDisplay.Left + chkDisplay.Height) + (pX * 5)), ((chkDisplay.Top + chkDisplay.Height) + pY)
  half = ((w - (pX * 16)) \ 2)
  optUntil.Move (pX * 8), ((lblDisplayNote.Top + lblDisplayNote.Height) + (pY * 12)), half
  optTimer.Move (optUntil.Left + optUntil.Width), optUntil.Top, half
  t = ((optUntil.Top + optUntil.Height) + (pY * 6))
  lblMinutes.Move (pX * 8), (t + (((pY * 21) - lblMinutes.Height) \ 2))
  txtMinutes.Move ((lblMinutes.Left + lblMinutes.Width) + (pX * 5)), t, (pX * 48), (pY * 21)
  lblRange.Move ((txtMinutes.Left + txtMinutes.Width) + (pX * 5)), lblMinutes.Top
  chkOnTop.Move (pX * 8), ((txtMinutes.Top + txtMinutes.Height) + (pY * 14))
  fraHold.Height = ((chkOnTop.Top + chkOnTop.Height) + (pY * 10))
  cmdHold.Move (fraHold.Left + ((fraHold.Width - (pX * 180)) \ 2)), ((fraHold.Top + fraHold.Height) + (pY * 10)), (pX * 180), (pY * 53)
  cmdRelease.Move cmdHold.Left, ((cmdHold.Top + cmdHold.Height) + (pY * 11)), cmdHold.Width, cmdHold.Height
  h = ((cmdRelease.Top + cmdRelease.Height) - pwStatus.Top)
  If pwStatus.NeededHeight > h Then h = pwStatus.NeededHeight
  pwStatus.Height = h
  Me.Width = ((Me.Width - Me.ScaleWidth) + ((fraHold.Left + fraHold.Width) + (pX * 3)))
  Me.Height = ((Me.Height - Me.ScaleHeight) + (((pwStatus.Top + pwStatus.Height) + (pY * 5)) + Status1.Height))
MoveError:
  On Error GoTo 0
End Sub

Private Sub UpdateAll()
  pwStatus.UpdateInfo
  UpdateControls
  UpdateStatus
End Sub

'The options are locked while holding; HOLD works only when there is something to hold.
Private Sub UpdateControls()
  Dim canEdit As Boolean, ok As Boolean, c As Long
  canEdit = (Not m_Holding)
  If chkSystem.Enabled <> canEdit Then chkSystem.Enabled = canEdit
  If chkDisplay.Enabled <> canEdit Then chkDisplay.Enabled = canEdit
  If optUntil.Enabled <> canEdit Then optUntil.Enabled = canEdit
  If optTimer.Enabled <> canEdit Then optTimer.Enabled = canEdit
  If canEdit Then c = COLOR_TEXT Else c = COLOR_TEXT_DISABLED
  If lblDisplayNote.ForeColor <> c Then lblDisplayNote.ForeColor = c
  ok = (canEdit And optTimer.Value)
  If txtMinutes.Enabled <> ok Then txtMinutes.Enabled = ok
  If ok Then c = COLOR_TEXT Else c = COLOR_TEXT_DISABLED
  If lblMinutes.ForeColor <> c Then lblMinutes.ForeColor = c
  If lblRange.ForeColor <> c Then lblRange.ForeColor = c
  If txtMinutes.ForeColor <> c Then txtMinutes.ForeColor = c
  ok = (canEdit And CanHold())
  If cmdHold.Enabled <> ok Then cmdHold.Enabled = ok
  If cmdRelease.Enabled <> m_Holding Then cmdRelease.Enabled = m_Holding
End Sub

'"Holding sleep and display. 0:42:17 left." / "Not holding." / a message until the next action.
Private Sub UpdateStatus()
  Dim s As String
  If m_Holding Then
    If HoldsSystem() And HoldsDisplay() Then
      s = "Holding sleep and display."
    ElseIf HoldsSystem() Then
      s = "Holding sleep."
    Else
      s = "Holding display."
    End If
    If m_Timed Then s = (s & " " & DurationText(SecondsLeft()) & " left.") Else s = (s & " Until stopped.")
  ElseIf Len(m_Message) > 0 Then
    s = m_Message
  Else
    s = "Not holding."
  End If
  If Status1.Text <> s Then Status1.Text = s
End Sub

Private Function SecondsLeft() As Long
  SecondsLeft = DateDiff("s", Now, m_EndTime)
  If SecondsLeft < 0 Then SecondsLeft = 0
End Function

Private Function CanHold() As Boolean
  If (chkSystem.Value <> vbChecked) And (chkDisplay.Value <> vbChecked) Then Exit Function
  If optTimer.Value Then
    If Not IsMinutes(txtMinutes.Text) Then Exit Function
  End If
  CanHold = True
End Function

Private Sub StartHold()
  If Not CanHold() Then Exit Sub
  m_Message = ""
  If HoldSet((chkSystem.Value = vbChecked), (chkDisplay.Value = vbChecked)) Then
    m_Holding = True
    m_Timed = optTimer.Value
    If m_Timed Then m_EndTime = DateAdd("n", CLng(txtMinutes.Text), Now)
  Else
    m_Message = HoldLastError()
    HoldRelease
  End If
  UpdateAll
End Sub

Private Sub StopHold(Message As String)
  HoldRelease
  m_Holding = False
  m_Timed = False
  m_Message = Message
  UpdateAll
End Sub

Private Sub LoadUISettings()
  s_System = CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_SYSTEM, True))
  s_Display = CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_DISPLAY, True))
  If Val(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MODE, "0")) = MODE_TIMER Then s_Mode = MODE_TIMER Else s_Mode = MODE_UNTIL_STOPPED
  s_Minutes = GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MINUTES, "60")
  If Not IsMinutes(s_Minutes) Then s_Minutes = "60"
  ChangedByCode = True
  chkSystem.Value = IIf(s_System, vbChecked, vbUnchecked)
  chkDisplay.Value = IIf(s_Display, vbChecked, vbUnchecked)
  If s_Mode = MODE_TIMER Then optTimer.Value = True Else optUntil.Value = True
  txtMinutes.Text = s_Minutes
  chkOnTop.Value = IIf(CBool(GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, False)), vbChecked, vbUnchecked)
  ChangedByCode = False
  Me.Move GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left), GetSetting(SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top)
End Sub

'The command line changes the options for this run only (WORKPLAN T1.5): s_* keep the saved ones.
Private Sub ApplyCommandLine()
  With CmdOptions
    ChangedByCode = True
    If .HoldsGiven Then
      chkSystem.Value = IIf(.System, vbChecked, vbUnchecked)
      chkDisplay.Value = IIf(.Display, vbChecked, vbUnchecked)
    End If
    If .TimerGiven Then
      optTimer.Value = True
      txtMinutes.Text = CStr(.Minutes)
    End If
    ChangedByCode = False
  End With
End Sub

Private Sub SaveUISettings()
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_SYSTEM, s_System
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_DISPLAY, s_Display
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MODE, CStr(s_Mode)
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_MINUTES, s_Minutes
  SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_ONTOP, (chkOnTop.Value = vbChecked)
  If Me.WindowState = vbNormal Then
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_LEFT, Me.Left
    SaveSetting SETTINGS_APPNAME, SETTINGS_SECTION, SETTINGS_TOP, Me.Top
  End If
End Sub

Private Sub cmdHold_Click()
  StartHold
End Sub

Private Sub cmdRelease_Click()
  StopHold ""
End Sub

Private Sub chkSystem_Click()
  s_System = (chkSystem.Value = vbChecked)
  m_Message = ""
  UpdateAll
End Sub

Private Sub chkDisplay_Click()
  s_Display = (chkDisplay.Value = vbChecked)
  m_Message = ""
  UpdateAll
End Sub

Private Sub chkOnTop_Click()
  WindowOnTop Me.hWnd, (chkOnTop.Value = vbChecked)
End Sub

Private Sub optUntil_Click()
  s_Mode = MODE_UNTIL_STOPPED
  m_Message = ""
  UpdateAll
End Sub

Private Sub optTimer_Click()
  s_Mode = MODE_TIMER
  m_Message = ""
  UpdateAll
End Sub

Private Sub txtMinutes_Change()
  If Not ChangedByCode Then s_Minutes = txtMinutes.Text
  UpdateControls
End Sub

Private Sub txtMinutes_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyUp, vbKeyDown, vbKeyLeft, vbKeyRight, vbKeyHome, vbKeyEnd, vbKeyDelete, vbKeyBack, vbKeyTab
      'do nothing...
    Case Else
      If (KeyCode < vbKey0 Or KeyCode > vbKey9) And (KeyCode < vbKeyNumpad0 Or KeyCode > vbKeyNumpad9) Then KeyCode = 0
  End Select
End Sub

Private Sub txtMinutes_KeyPress(KeyAscii As Integer)
  If KeyAscii = vbKeyBack Then Exit Sub 'vbKeyDelete is a key code; as KeyAscii, 46 is "."
  If (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub

'Every second: the power status, the time left, and the end of a timed hold.
Private Sub tmrTick_Timer()
  If m_Holding And m_Timed Then
    If Now >= m_EndTime Then
      StopHold "Time is up. Not holding."
      If CmdOptions.ExitWhenDone Then Unload Me
      Exit Sub
    End If
  End If
  UpdateAll
End Sub

Private Sub Form_Unload(Cancel As Integer)
  tmrTick.Enabled = False
  HoldRelease
  SaveUISettings
End Sub
