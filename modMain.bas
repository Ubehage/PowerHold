Attribute VB_Name = "modMain"
Option Explicit

Global Const SETTINGS_APPNAME As String = "UbesPowerHold"
Global Const SETTINGS_SECTION As String = "Settings"
Global Const SETTINGS_ONTOP As String = "OnTop"
Global Const SETTINGS_SYSTEM As String = "HoldSystem"    'keep the PC awake
Global Const SETTINGS_DISPLAY As String = "HoldDisplay"  'keep the display on
Global Const SETTINGS_MODE As String = "Mode"            'MODE_UNTIL_STOPPED or MODE_TIMER
Global Const SETTINGS_MINUTES As String = "Minutes"
Global Const SETTINGS_LEFT As String = "WindowLeft"
Global Const SETTINGS_TOP As String = "WindowTop"

Global Const APP_NAME As String = "Ubehage's PowerHold (v%vma.%vmi.%vre)"

Global Const MODE_UNTIL_STOPPED As Long = 0
Global Const MODE_TIMER As Long = 1
Global Const MINUTES_MIN As Long = 1
Global Const MINUTES_MAX As Long = 1440

Global Const FONT_MAIN As String = "Segoe UI"     'headings
Global Const FONT_SECONDARY As String = "Consolas" 'everything else
Global Const FONTSIZE_MAIN As Integer = 11
Global Const FONTSIZE_SECONDARY As Integer = 9

'The PowerTools palette (Design.md, section 1).
Global Const COLOR_BACKGROUND As Long = 2105376             '#202020  window and frame background
Global Const COLOR_CONTROLS As Long = 2763306               '#2A2A2A  buttons, boxes, empty part of bars, menus
Global Const COLOR_BUTTON_HOVER As Long = 3684408           '#383838
Global Const COLOR_BUTTON_PRESSED As Long = 3289650         '#323232
Global Const COLOR_BACKGROUND_DISABLED As Long = 5263440    '#505050

Global Const COLOR_TEXT As Long = 14737632                  '#E0E0E0  all normal text
Global Const COLOR_TEXT_HOVER As Long = 15790320            '#F0F0F0
Global Const COLOR_TEXT_DISABLED As Long = 7895160          '#787878
Global Const COLOR_TEXT_ONGREEN As Long = 15463654          '#E6F4EB
Global Const COLOR_TEXT_ONRED As Long = 15395579            '#FBEAEA
Global Const COLOR_TEXT_DISABLED_ONGREEN As Long = 12571832 '#B8D4BF
Global Const COLOR_TEXT_DISABLED_ONRED As Long = 11053264   '#D0A8A8

Global Const COLOR_GREEN As Long = 5023791                  '#2FA84C
Global Const COLOR_GREEN_HOVER As Long = 6339651            '#43BC60
Global Const COLOR_GREEN_PRESSED As Long = 4033061          '#258A3D
Global Const COLOR_GREEN_DISABLED As Long = 6455130         '#5A7F62
Global Const COLOR_YELLOW As Long = 4965861                 '#E5C54B
Global Const COLOR_YELLOW_HOVER As Long = 6673645           '#EDD465
Global Const COLOR_YELLOW_PRESSED As Long = 3710156         '#CC9C38
Global Const COLOR_YELLOW_DISABLED As Long = 7112080        '#90856C
Global Const COLOR_RED As Long = 4539862                    '#D64545
Global Const COLOR_RED_HOVER As Long = 6513642              '#EA6363
Global Const COLOR_RED_PRESSED As Long = 3223992            '#B83131
Global Const COLOR_RED_DISABLED As Long = 6776730           '#9A6767
Global Const COLOR_OUTLINE As Long = 3815994                '#3A3A3A  frames, button edges
Global Const COLOR_OUTLINE_LIGHT As Long = 7368816          '#707070  bar edges, hover edges, separators

'The command line (WORKPLAN T1.5). Options given there change the window's options for this run only.
Public Type COMMAND_OPTIONS
  Hold As Boolean         '/hold: start holding at once
  HoldsGiven As Boolean   '/system or /display was given: only those holds are on
  System As Boolean
  Display As Boolean
  TimerGiven As Boolean   '/minutes:N
  Minutes As Long
  Minimized As Boolean    '/min
  ExitWhenDone As Boolean '/exit: close when a timed hold ends by itself
  Help As Boolean         '/?
  Errors As String        'the options that were not understood, one per line
End Type

Global CmdOptions As COMMAND_OPTIONS

Global ChangedByCode As Boolean  'A control's value is set by code: the controls raise no Click for it.

Global IsRunningInIDE As Boolean

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long

Sub Main()
  Dim noOptions As COMMAND_OPTIONS
  IsRunningInIDE = IsInIDE()
  'The common-controls standard of every PowerTool (VB6.md): keeps comctl32.dll loaded until the process ends,
  'so it cannot unload on closing while windows still use it. Never freed.
  Call LoadLibrary("comctl32.dll")
  Call InitCommonControls
  ReadCommandLine Command$
  If CmdOptions.Help Then
    MsgBox HelpText(), (vbOKOnly Or vbInformation), GetApplicationName
    Exit Sub
  End If
  If Len(CmdOptions.Errors) > 0 Then
    MsgBox ("These options were not understood:" & vbCrLf & vbCrLf & CmdOptions.Errors & vbCrLf & "PowerHold starts without them and does not hold." & vbCrLf & "Start it with /? to see the options."), (vbOKOnly Or vbExclamation), GetApplicationName
    CmdOptions = noOptions
  End If
  Load frmMain
  frmMain.SetForm
End Sub

'Options start with "/" or "-", in any order and any case. Anything else is collected in Errors.
Private Sub ReadCommandLine(ByVal CommandLine As String)
  Dim parts() As String, k As Long, a As String, v As String, p As Long
  parts = Split(Trim$(CommandLine), " ")
  For k = LBound(parts) To UBound(parts)
    a = Trim$(parts(k))
    If Len(a) > 0 Then
      If (Left$(a, 1) = "/") Or (Left$(a, 1) = "-") Then
        v = LCase$(Mid$(a, 2))
        p = InStr(v, ":")
        Select Case v
          Case "hold"
            CmdOptions.Hold = True
          Case "system"
            CmdOptions.HoldsGiven = True
            CmdOptions.System = True
          Case "display"
            CmdOptions.HoldsGiven = True
            CmdOptions.Display = True
          Case "min"
            CmdOptions.Minimized = True
          Case "exit"
            CmdOptions.ExitWhenDone = True
          Case "?", "help"
            CmdOptions.Help = True
          Case Else
            If (p > 0) And (Left$(v, p) = "minutes:") Then
              If IsMinutes(Mid$(v, (p + 1))) Then
                CmdOptions.TimerGiven = True
                CmdOptions.Minutes = CLng(Mid$(v, (p + 1)))
              Else
                AddError (a & "   (minutes must be " & CStr(MINUTES_MIN) & " to " & CStr(MINUTES_MAX) & ")")
              End If
            Else
              AddError a
            End If
        End Select
      Else
        AddError a
      End If
    End If
  Next k
End Sub

Private Sub AddError(Text As String)
  CmdOptions.Errors = (CmdOptions.Errors & "    " & Text & vbCrLf)
End Sub

'True if Text is a whole number of minutes PowerHold accepts.
Public Function IsMinutes(ByVal Text As String) As Boolean
  Dim k As Long, c As String
  If (Len(Text) = 0) Or (Len(Text) > 4) Then Exit Function
  For k = 1 To Len(Text)
    c = Mid$(Text, k, 1)
    If (c < "0") Or (c > "9") Then Exit Function
  Next k
  IsMinutes = ((CLng(Text) >= MINUTES_MIN) And (CLng(Text) <= MINUTES_MAX))
End Function

Private Function HelpText() As String
  Dim s As String
  s = ("Usage: " & App.EXEName & ".exe [options]" & vbCrLf & vbCrLf)
  s = (s & "/hold" & vbTab & vbTab & "Start holding at once." & vbCrLf)
  s = (s & "/system" & vbTab & vbTab & "Keep the PC awake." & vbCrLf)
  s = (s & "/display" & vbTab & vbTab & "Keep the display on." & vbCrLf)
  s = (s & "/minutes:N" & vbTab & "Hold for N minutes (" & CStr(MINUTES_MIN) & "-" & CStr(MINUTES_MAX) & ")." & vbCrLf)
  s = (s & "/min" & vbTab & vbTab & "Start minimized." & vbCrLf)
  s = (s & "/exit" & vbTab & vbTab & "Close when a timed hold ends." & vbCrLf)
  s = (s & "/?" & vbTab & vbTab & "Show this help." & vbCrLf & vbCrLf)
  s = (s & "Without /system and /display, the window's choice is used." & vbCrLf)
  s = (s & "The display hold also stops the screensaver" & vbCrLf & "(on Windows 7 and later)." & vbCrLf & vbCrLf)
  s = (s & "Example:" & vbCrLf & App.EXEName & ".exe /hold /display /minutes:60 /min /exit" & vbCrLf & vbCrLf)
  s = (s & "Options given here are not saved as the new defaults.")
  HelpText = s
End Function

'"0:42:17" from one hour up, else "5:48".
Public Function DurationText(ByVal Seconds As Long) As String
  If Seconds < 0 Then Seconds = 0
  If Seconds >= 3600 Then
    DurationText = (CStr(Seconds \ 3600) & ":" & Format$(((Seconds \ 60) Mod 60), "00") & ":" & Format$((Seconds Mod 60), "00"))
  Else
    DurationText = (CStr(Seconds \ 60) & ":" & Format$((Seconds Mod 60), "00"))
  End If
End Function

Public Function IsInIDE() As Boolean
  Dim inIDE As Boolean
  inIDE = False
  On Error Resume Next
  Debug.Assert MakeIDECheck(inIDE)
  On Error GoTo 0
  IsInIDE = inIDE
End Function

Private Function MakeIDECheck(bSet As Boolean) As Boolean
  bSet = True
  MakeIDECheck = True
End Function

Public Function GetApplicationName() As String
  GetApplicationName = Replace$(Replace$(Replace$(APP_NAME, "%vma", CStr(App.Major)), "%vmi", CStr(App.Minor)), "%vre", CStr(App.Revision))
End Function
