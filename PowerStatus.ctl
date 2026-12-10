VERSION 5.00
Begin VB.UserControl PowerStatus
   AutoRedraw      =   0   'False
   BackColor       =   &H00202020&
   ClientHeight    =   3600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4800
   ScaleHeight     =   3600
   ScaleWidth      =   4800
End
Attribute VB_Name = "PowerStatus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'The "Power Status" panel (WORKPLAN T1.4): the power source and the idle time, then for sleep, display off
'and the screensaver: Windows' timeout, a bar of the idle time as a share of it (in the load colors), and on
'the right "HELD" while PowerHold blocks it, else the time left. Under them a note of what PowerHold cannot
'block. The panel draws its own frame and title (Design.md, section 3: Frame).

Private Const TITLE_TEXT As String = "Power Status"
Private Const NOTE_LINE1 As String = "Not blocked: closing the lid, the power"
Private Const NOTE_LINE2 As String = "button, Sleep chosen by you, lock policy."

Private Const ROW_SLEEP As Long = 0
Private Const ROW_DISPLAY As Long = 1
Private Const ROW_SCREENSAVER As Long = 2
Private Const ROW_COUNT As Long = 3

Private Const MARGIN_PX As Long = 8      'from the control's edge to the content
Private Const BAR_PX As Long = 15        'bar height (Design.md: Bar)
Private Const ROW_GAP_PX As Long = 12    'between two rows
Private Const VALUE_SAMPLE As String = "00:00:00"  'the widest value next to a bar

Dim m_Buffer As DRAW_BUFFER 'Everything is drawn on this memory bitmap (modDraw) and then copied to the window.

Dim m_FontTitle As StdFont  'Segoe UI 11.25 bold
Dim m_FontLabel As StdFont  'Consolas 9 bold
Dim m_FontNote As StdFont   'Consolas 9 regular
Dim m_FontValue As StdFont  'Consolas 11.25 bold

Dim m_Info As POWER_INFO
Dim m_HeldSystem As Boolean
Dim m_HeldDisplay As Boolean

'Reads the power status and the holds from modPower and draws them. (A form cannot pass a module's Type
'to a control, so the panel asks modPower itself.)
Public Sub UpdateInfo()
  ReadPowerInfo m_Info
  m_HeldSystem = HoldsSystem()
  m_HeldDisplay = HoldsDisplay()
  Refresh
End Sub

'The size (twips) the content needs.
Public Property Get NeededHeight() As Long
  NeededHeight = (((ContentTop() + LabelHeight() + (Screen.TwipsPerPixelY * 10)) + (ROW_COUNT * (RowHeight() + (Screen.TwipsPerPixelY * ROW_GAP_PX)))) + ((NoteHeight() * 2) + (Screen.TwipsPerPixelY * MARGIN_PX)))
End Property
Public Property Get NeededWidth() As Long
  Dim w As Long, r As Long
  w = DrawTextWidth(NOTE_LINE1, m_FontNote)
  If DrawTextWidth(NOTE_LINE2, m_FontNote) > w Then w = DrawTextWidth(NOTE_LINE2, m_FontNote)
  r = ((NameWidth() + DrawTextWidth("after 00:00:00", m_FontNote)) + (Screen.TwipsPerPixelX * 4))
  If r > w Then w = r
  NeededWidth = (w + (Screen.TwipsPerPixelX * (MARGIN_PX * 2)))
End Property

Public Sub Refresh()
  Dim y As Long, s As String, k As Long, x0 As Long, xR As Long
  If DrawEnsure(m_Buffer, UserControl.hWnd, UserControl.ScaleWidth, UserControl.ScaleHeight, COLOR_BACKGROUND) = False Then Exit Sub
  DrawClear m_Buffer, COLOR_BACKGROUND
  DrawBorder
  DrawText m_Buffer, (Screen.TwipsPerPixelX * 10), Screen.TwipsPerPixelY, TITLE_TEXT, m_FontTitle, COLOR_TEXT
  x0 = (Screen.TwipsPerPixelX * MARGIN_PX)
  xR = (UserControl.ScaleWidth - (Screen.TwipsPerPixelX * MARGIN_PX))
  y = ContentTop()
  DrawText m_Buffer, x0, y, PowerText(), m_FontLabel, COLOR_TEXT
  s = ("Idle: " & ClockText(m_Info.IdleSeconds))
  DrawText m_Buffer, (xR - DrawTextWidth(s, m_FontLabel)), y, s, m_FontLabel, COLOR_TEXT
  y = ((y + LabelHeight()) + (Screen.TwipsPerPixelY * 10))
  For k = 0 To (ROW_COUNT - 1)
    DrawRow k, x0, xR, y
    y = ((y + RowHeight()) + (Screen.TwipsPerPixelY * ROW_GAP_PX))
  Next k
  y = ((UserControl.ScaleHeight - (Screen.TwipsPerPixelY * MARGIN_PX)) - (NoteHeight() * 2))
  DrawText m_Buffer, x0, y, NOTE_LINE1, m_FontNote, COLOR_TEXT
  DrawText m_Buffer, x0, (y + NoteHeight()), NOTE_LINE2, m_FontNote, COLOR_TEXT
  DrawPresent m_Buffer
End Sub

'The 2-pixel border with its top line 10 px down, as Frame.ctl draws it.
Private Sub DrawBorder()
  Dim cY As Long
  cY = (Screen.TwipsPerPixelY * 10)
  With UserControl
    DrawFrame m_Buffer, 0, cY, (.ScaleWidth - Screen.TwipsPerPixelX), (.ScaleHeight - Screen.TwipsPerPixelY), COLOR_OUTLINE
    DrawFrame m_Buffer, Screen.TwipsPerPixelX, (cY + Screen.TwipsPerPixelY), (.ScaleWidth - (Screen.TwipsPerPixelX * 2)), (.ScaleHeight - (Screen.TwipsPerPixelY * 2)), COLOR_OUTLINE
  End With
End Sub

'One row: the name and Windows' timeout on the first line, the bar and its value under them.
Private Sub DrawRow(ByVal Row As Long, ByVal x0 As Long, ByVal xR As Long, ByVal y As Long)
  Dim t As Long, held As Boolean, rowName As String, s As String, share As Double
  Dim areaH As Long, barTop As Long, barRight As Long, fillRight As Long, c As Long
  Select Case Row
    Case ROW_SLEEP
      rowName = "Sleep"
      t = m_Info.SleepTimeout
      held = m_HeldSystem
    Case ROW_DISPLAY
      rowName = "Display off"
      t = m_Info.DisplayTimeout
      held = m_HeldDisplay
    Case Else
      rowName = "Screensaver"
      t = m_Info.ScreensaverTimeout
      held = (m_HeldDisplay And HoldStopsScreensaver())  'the display hold stops it on Windows 7 and later only
  End Select
  If t < 0 Then
    s = "unknown"
  ElseIf t = 0 Then
    If Row = ROW_SCREENSAVER Then s = "off" Else s = "never"
  Else
    s = ("after " & DurationText(t))
  End If
  DrawText m_Buffer, x0, y, rowName, m_FontLabel, COLOR_TEXT
  DrawText m_Buffer, (x0 + NameWidth()), y, s, m_FontNote, COLOR_TEXT
  'The bar: idle time as a share of the timeout.
  areaH = ValueHeight()
  If areaH < (Screen.TwipsPerPixelY * BAR_PX) Then areaH = (Screen.TwipsPerPixelY * BAR_PX)
  y = ((y + LabelHeight()) + (Screen.TwipsPerPixelY * 3))
  barTop = (y + ((areaH - (Screen.TwipsPerPixelY * BAR_PX)) \ 2))
  barRight = ((xR - DrawTextWidth(VALUE_SAMPLE, m_FontValue)) - (Screen.TwipsPerPixelX * 8))
  If t > 0 Then
    share = (m_Info.IdleSeconds / t)
    If share > 1 Then share = 1
  End If
  c = LoadColor(share)
  DrawFill m_Buffer, x0, barTop, barRight, (barTop + (Screen.TwipsPerPixelY * (BAR_PX - 1))), COLOR_CONTROLS
  fillRight = (x0 + CLng((share * (barRight - x0)) / Screen.TwipsPerPixelX) * Screen.TwipsPerPixelX)
  If fillRight > (x0 + Screen.TwipsPerPixelX) Then DrawFill m_Buffer, x0, barTop, fillRight, (barTop + (Screen.TwipsPerPixelY * (BAR_PX - 1))), c
  DrawFrame m_Buffer, x0, barTop, barRight, (barTop + (Screen.TwipsPerPixelY * (BAR_PX - 1))), COLOR_OUTLINE_LIGHT
  'The value right of the bar.
  If held Then
    s = "HELD"
    c = COLOR_GREEN
  ElseIf t > 0 Then
    s = DurationText(t - m_Info.IdleSeconds)
  Else
    s = "--"
    c = COLOR_TEXT_DISABLED
  End If
  DrawText m_Buffer, (barRight + (Screen.TwipsPerPixelX * 8)), (y + ((areaH - ValueHeight()) \ 2)), s, m_FontValue, c
End Sub

'Design.md, section 1: green below 70%, yellow from 70%, red from 90%.
Private Function LoadColor(ByVal Share As Double) As Long
  If Share >= 0.9 Then
    LoadColor = COLOR_RED
  ElseIf Share >= 0.7 Then
    LoadColor = COLOR_YELLOW
  Else
    LoadColor = COLOR_GREEN
  End If
End Function

Private Function PowerText() As String
  With m_Info
    If .OnBattery Then
      PowerText = "Power: battery"
      If .BatteryPercent >= 0 Then PowerText = (PowerText & " (" & CStr(.BatteryPercent) & "%)")
    Else
      PowerText = "Power: AC"
      If .HasBattery And (.BatteryPercent >= 0) Then PowerText = (PowerText & " (battery " & CStr(.BatteryPercent) & "%)")
    End If
  End With
End Function

'"0:04:12"
Private Function ClockText(ByVal Seconds As Long) As String
  If Seconds < 0 Then Seconds = 0
  ClockText = (CStr(Seconds \ 3600) & ":" & Format$(((Seconds \ 60) Mod 60), "00") & ":" & Format$((Seconds Mod 60), "00"))
End Function

Private Function ContentTop() As Long
  ContentTop = ((Screen.TwipsPerPixelY + DrawTextHeight(m_FontTitle)) + (Screen.TwipsPerPixelY * 7))
End Function

Private Function LabelHeight() As Long
  LabelHeight = DrawTextHeight(m_FontLabel)
End Function

Private Function NoteHeight() As Long
  NoteHeight = DrawTextHeight(m_FontNote)
End Function

Private Function ValueHeight() As Long
  ValueHeight = DrawTextHeight(m_FontValue)
End Function

Private Function RowHeight() As Long
  Dim h As Long
  h = ValueHeight()
  If h < (Screen.TwipsPerPixelY * BAR_PX) Then h = (Screen.TwipsPerPixelY * BAR_PX)
  RowHeight = ((LabelHeight() + (Screen.TwipsPerPixelY * 3)) + h)
End Function

'The column where the timeouts start.
Private Function NameWidth() As Long
  NameWidth = (DrawTextWidth("Screensaver", m_FontLabel) + (Screen.TwipsPerPixelX * 16))
End Function

Private Function MakeFont(FontName As String, ByVal FontSize As Single, ByVal FontBold As Boolean) As StdFont
  Set MakeFont = New StdFont
  With MakeFont
    .Name = FontName
    .Size = FontSize
    .Bold = FontBold
  End With
End Function

Private Sub UserControl_Initialize()
  Set m_FontTitle = MakeFont(FONT_MAIN, FONTSIZE_MAIN, True)
  Set m_FontLabel = MakeFont(FONT_SECONDARY, FONTSIZE_SECONDARY, True)
  Set m_FontNote = MakeFont(FONT_SECONDARY, FONTSIZE_SECONDARY, False)
  Set m_FontValue = MakeFont(FONT_SECONDARY, FONTSIZE_MAIN, True)
End Sub

Private Sub UserControl_Paint()
  If DrawIsCurrent(m_Buffer, UserControl.ScaleWidth, UserControl.ScaleHeight) = True Then DrawPresent m_Buffer Else Refresh
End Sub

Private Sub UserControl_Resize()
  Refresh
End Sub

Private Sub UserControl_Terminate()
  DrawFree m_Buffer
End Sub
