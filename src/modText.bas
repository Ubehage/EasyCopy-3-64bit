Attribute VB_Name = "modText"
Option Explicit

'Text drawn with VB's own methods (Print, TextWidth) on a form or a user control, the same on Windows and Linux. It
'replaces DrawTextW: word wrap, and one line cut with "..." at the end or, for a path, in the middle.
'Positions and sizes are in pixels. Canvas is a form or a UserControl with AutoRedraw and ScaleMode in twips.

Public Enum Text_Align
  taLeft = 0
  taCenter = 1
  taRight = 2
End Enum

Private Const DOTS As String = "..."

'Draws word-wrapped text with its top-left corner at (X, Y), at most Width wide; returns its height. A word that is
'wider than a line is broken. With MeasureOnly nothing is drawn.
Public Function PaintWrapped(Canvas As Object, Text As String, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, Font As StdFont, ByVal Color As Long, Optional ByVal Align As Text_Align = taLeft, Optional ByVal MeasureOnly As Boolean = False) As Long
  Dim p() As String, i As Long, rest As String, n As Long, lineH As Long, h As Long
  Set Canvas.Font = Font
  lineH = LineHeight(Canvas)
  p = Split(Replace$(Text, vbCrLf, vbLf), vbLf)
  For i = 0 To UBound(p)
    rest = p(i)
    Do
      n = FitWords(Canvas, rest, Width)
      If (MeasureOnly = False) And (n > 0) Then PrintAt Canvas, RTrim$(Left$(rest, n)), X, (Y + h), Width, Color, Align
      h = (h + lineH)
      rest = LTrim$(Mid$(rest, (n + 1)))
    Loop While Len(rest) > 0
  Next
  PaintWrapped = h
End Function

'One line in the box (X1, Y1)-(X2, Y2) (right and bottom exclusive), centered in height and cut with "..." when it
'doesn't fit; CutPath keeps the last part of a path ("C:\Fol...\name.txt").
Public Sub PaintLine(Canvas As Object, Text As String, ByVal X1 As Long, ByVal Y1 As Long, ByVal X2 As Long, ByVal Y2 As Long, Font As StdFont, ByVal Color As Long, Optional ByVal Align As Text_Align = taLeft, Optional ByVal CutPath As Boolean = False)
  Dim t As String
  If (X2 <= X1) Or (Len(Text) = 0) Then Exit Sub
  Set Canvas.Font = Font
  t = CutText(Canvas, Text, (X2 - X1), CutPath)
  If Len(t) = 0 Then Exit Sub
  PrintAt Canvas, t, X1, (Y1 + (((Y2 - Y1) - LineHeight(Canvas)) \ 2)), (X2 - X1), Color, Align
End Sub

'The width of one line of text.
Public Function LineWidth(Canvas As Object, Text As String, Font As StdFont) As Long
  Set Canvas.Font = Font
  LineWidth = WidthOf(Canvas, Text)
End Function

Private Function WidthOf(Canvas As Object, Text As String) As Long
  WidthOf = CLng(Canvas.TextWidth(Text) / Screen.TwipsPerPixelX)
End Function

Private Function LineHeight(Canvas As Object) As Long
  LineHeight = CLng(Canvas.TextHeight("X") / Screen.TwipsPerPixelY)
End Function

Private Sub PrintAt(Canvas As Object, Text As String, ByVal X As Long, ByVal Y As Long, ByVal Width As Long, ByVal Color As Long, ByVal Align As Text_Align)
  If Align = taCenter Then X = (X + ((Width - WidthOf(Canvas, Text)) \ 2))
  If Align = taRight Then X = ((X + Width) - WidthOf(Canvas, Text))
  Canvas.ForeColor = Color
  Canvas.CurrentX = (X * Screen.TwipsPerPixelX)
  Canvas.CurrentY = (Y * Screen.TwipsPerPixelY)
  Canvas.Print Text;
End Sub

'How many of the first characters fit in Width.
Private Function FitChars(Canvas As Object, Text As String, ByVal Width As Long) As Long
  Dim lo As Long, hi As Long, m As Long
  If WidthOf(Canvas, Text) <= Width Then
    FitChars = Len(Text)
    Exit Function
  End If
  hi = (Len(Text) - 1)
  Do While lo < hi
    m = ((lo + hi + 1) \ 2)
    If WidthOf(Canvas, Left$(Text, m)) <= Width Then lo = m Else hi = (m - 1)
  Loop
  FitChars = lo
End Function

'How many characters go on the next line: whole words, or a part of a word that is wider than the line.
Private Function FitWords(Canvas As Object, Text As String, ByVal Width As Long) As Long
  Dim n As Long, k As Long
  n = FitChars(Canvas, Text, Width)
  If n < Len(Text) Then
    If n < 1 Then n = 1
    If Mid$(Text, (n + 1), 1) <> " " Then
      k = InStrRev(Left$(Text, n), " ")
      If k > 1 Then n = k
    End If
  End If
  FitWords = n
End Function

Private Function CutText(Canvas As Object, Text As String, ByVal Width As Long, ByVal CutPath As Boolean) As String
  Dim k As Long, tail As String, w As Long
  If WidthOf(Canvas, Text) <= Width Then
    CutText = Text
    Exit Function
  End If
  If CutPath Then
    k = InStrRev(Text, PATH_SEP)
    If InStrRev(Text, "/") > k Then k = InStrRev(Text, "/")
    If k > 1 Then
      tail = (DOTS & Mid$(Text, k))
      w = (Width - WidthOf(Canvas, tail))
      If w >= 0 Then
        CutText = (Left$(Text, FitChars(Canvas, Left$(Text, (k - 1)), w)) & tail)
        Exit Function
      End If
      'The last part alone is too long: it is cut at its end.
      CutText = CutText(Canvas, tail, Width, False)
      Exit Function
    End If
  End If
  w = (Width - WidthOf(Canvas, DOTS))
  If w < 0 Then w = 0
  CutText = (Left$(Text, FitChars(Canvas, Text, w)) & DOTS)
End Function
