VERSION 5.00
Begin VB.Form frmBrowse
   AutoRedraw      =   -1  'True
   BackColor       =   &H00202020&
   Caption         =   "EasyCopy-64bit"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   10200
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   10200
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox txtFolder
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
      Left            =   150
      TabIndex        =   1
      Top             =   150
      Width           =   6000
   End
   Begin EasyCopy64.Button cmdUp
      Height          =   315
      Left            =   150
      TabIndex        =   2
      Top             =   150
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "Up"
      ButtonStyle     =   0
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy64.Button cmdHome
      Height          =   315
      Left            =   150
      TabIndex        =   3
      Top             =   150
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "Home"
      ButtonStyle     =   0
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy64.ListView lvItems
      Height          =   5400
      Left            =   150
      TabIndex        =   0
      Top             =   600
      Width           =   9900
      _ExtentX        =   17463
      _ExtentY        =   9525
   End
   Begin EasyCopy64.CheckBox chkHidden
      Height          =   285
      Left            =   150
      TabIndex        =   4
      Top             =   6150
      Width           =   3000
      _ExtentX        =   5292
      _ExtentY        =   503
      Caption         =   "Show hidden"
   End
   Begin VB.TextBox txtName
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
      Left            =   150
      TabIndex        =   5
      Top             =   6150
      Width           =   6000
   End
   Begin EasyCopy64.Button cmdNewFolder
      Height          =   315
      Left            =   150
      TabIndex        =   6
      Top             =   6600
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "New folder"
      ButtonStyle     =   0
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy64.Button cmdOK
      Height          =   315
      Left            =   150
      TabIndex        =   7
      Top             =   6600
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "Choose"
      ButtonStyle     =   2
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
   Begin EasyCopy64.Button cmdCancel
      Height          =   315
      Left            =   150
      TabIndex        =   8
      Top             =   6600
      Width           =   1500
      _ExtentX        =   2646
      _ExtentY        =   556
      Caption         =   "Cancel"
      ButtonStyle     =   0
      FontName        =   "Consolas"
      FontSize        =   9
      FontBold        =   -1  'True
   End
End
Attribute VB_Name = "frmBrowse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'The dialog that picks a folder, files, or a file to write to (modShellUILinux; Windows has its own dialogs).
'  - The folder box takes a typed path (Enter); a double-click or Enter on a folder goes into it, Backspace goes up.
'  - Folder mode: the selected folder is chosen, or, with none selected, the folder shown.
'  - The place is remembered while the program runs.

Public Enum Browse_Mode
  BROWSE_FOLDER = 0
  BROWSE_FILES = 1
  BROWSE_SAVE = 2
End Enum

Private Type BROWSE_ITEM
  Name As String
  IsFolder As Boolean
  Size As Currency
  Written As LongLong
End Type

Private Const MARGIN_PX As Long = 10
Private Const GAP_PX As Long = 6
Private Const ROW_PX As Long = 21
Private Const COL_NAME As Long = 0
Private Const COL_SIZE As Long = 1
Private Const COL_WRITTEN As Long = 2
Private Const COLS_FIXED_PX As Long = 260      'size and date

Dim m_Mode As Browse_Mode
Dim m_Folder As String
Dim m_Items() As BROWSE_ITEM
Dim m_Count As Long
Dim m_SortCol As Long
Dim m_SortUp As Boolean
Dim m_Ok As Boolean
Dim m_Chosen() As String
Dim m_ChosenCount As Long
Dim m_LastFolder As String      'where the dialog was last (kept when the form is unloaded)
Dim m_Note As String            'why something could not be done; shown at the bottom

'True when something was chosen.
Friend Property Get Answer() As Boolean
  Answer = m_Ok
End Property

Friend Property Get ChosenCount() As Long
  ChosenCount = m_ChosenCount
End Property

Friend Property Get Chosen(ByVal Index As Long) As String
  Chosen = m_Chosen(Index)
End Property

'Start: the folder to begin in, "" for the last one. Name: the file name offered (BROWSE_SAVE).
Friend Sub Setup(ByVal Mode As Browse_Mode, Title As String, Start As String, Name As String)
  m_Mode = Mode
  m_Ok = False
  m_ChosenCount = 0
  m_SortUp = True
  Me.Caption = Title
  SetWindowIcon Me.hWnd
  With lvItems
    .AddColumn "Name", 300
    .AddColumn "Size", 100, lvaRight
    .AddColumn "Changed", 150
    .HasIcons = True
    .MultiSelect = (Mode = BROWSE_FILES)
    .SortColumn = m_SortCol
    .SortAscending = m_SortUp
  End With
  txtName.Visible = (Mode = BROWSE_SAVE)
  txtName.Text = Name
  cmdNewFolder.Visible = (Mode <> BROWSE_FILES)
  cmdOK.Caption = Choose((Mode + 1), "Choose folder", "Add files", "Choose file")
  If FolderExists(Start) Then
    ShowFolder Start
  ElseIf FolderExists(m_LastFolder) Then
    ShowFolder m_LastFolder
  Else
    ShowFolder HomeFolder()
  End If
  Form_Resize
End Sub

Private Function HomeFolder() As String
  HomeFolder = Environ$("HOME")
  If FolderExists(HomeFolder) = False Then HomeFolder = PATH_SEP
End Function

'Lists a folder. When it can't be read the old one stays.
Private Sub ShowFolder(ByVal Path As String)
  Dim h As LongPtr, n As String, i As FILE_INFO, isF As Boolean
  Path = FullPath(Path)
  h = OpenFolder(Path)
  If h = NO_HANDLE Then
    m_Note = (Path & ": " & ErrorText(FileError()))
    If Len(m_Folder) = 0 And (Path <> PATH_SEP) Then
      ShowFolder PATH_SEP
    Else
      txtFolder.Text = m_Folder
      DrawNote
    End If
    Exit Sub
  End If
  m_Note = ""
  m_Folder = Path
  m_LastFolder = Path
  m_Count = 0
  ReDim m_Items(0 To 63)
  Do While NextInFolder(h, n, i)
    isF = ((i.Attributes And FILE_ATTRIBUTE_DIRECTORY) <> 0)
    If (isF Or (m_Mode <> BROWSE_FOLDER)) And ((Left$(n, 1) <> ".") Or (chkHidden.Value = vbChecked)) Then
      If m_Count > UBound(m_Items) Then ReDim Preserve m_Items(0 To ((m_Count * 2) - 1))
      With m_Items(m_Count)
        .Name = n
        .IsFolder = isF
        .Size = i.Size
        .Written = i.Written
      End With
      m_Count = (m_Count + 1)
    End If
  Loop
  CloseFolder h
  txtFolder.Text = m_Folder
  If m_Count > 1 Then SortItems 0, (m_Count - 1)
  lvItems.EmptyText = IIf(m_Mode = BROWSE_FOLDER, "No folders in here.", "Nothing in here.")
  lvItems.RowCount = m_Count
  lvItems.ClearSelection
  lvItems.TopRow = 0
  lvItems.Refresh
  UpdateButtons
  DrawNote
End Sub

'--- The list ---

'Folders first; then by the sorted column, and by name where that is equal.
Private Function Compare(A As BROWSE_ITEM, B As BROWSE_ITEM) As Long
  Dim r As Long
  If A.IsFolder <> B.IsFolder Then
    If A.IsFolder Then Compare = -1 Else Compare = 1
    Exit Function
  End If
  If m_SortCol = COL_SIZE Then
    r = Sgn(A.Size - B.Size)
  ElseIf m_SortCol = COL_WRITTEN Then
    If A.Written < B.Written Then r = -1 Else If A.Written > B.Written Then r = 1
  End If
  If r = 0 Then r = StrComp(A.Name, B.Name, vbTextCompare)
  If r = 0 Then r = StrComp(A.Name, B.Name, vbBinaryCompare)
  If m_SortUp Then Compare = r Else Compare = -r
End Function

Private Sub SortItems(ByVal First As Long, ByVal Last As Long)
  Dim i As Long, j As Long, p As BROWSE_ITEM, t As BROWSE_ITEM
  Do While First < Last
    i = First
    j = Last
    p = m_Items((First + Last) \ 2)
    Do While i <= j
      Do While Compare(m_Items(i), p) < 0
        i = (i + 1)
      Loop
      Do While Compare(m_Items(j), p) > 0
        j = (j - 1)
      Loop
      If i <= j Then
        t = m_Items(i)
        m_Items(i) = m_Items(j)
        m_Items(j) = t
        i = (i + 1)
        j = (j - 1)
      End If
    Loop
    'The shorter part first, so a long list needs little stack.
    If (j - First) < (Last - i) Then
      SortItems First, j
      First = i
    Else
      SortItems i, Last
      Last = j
    End If
  Loop
End Sub

Private Sub lvItems_GetCell(ByVal Row As Long, ByVal Column As Long, Text As String, Icon As Long)
  If (Row < 0) Or (Row >= m_Count) Then Exit Sub
  With m_Items(Row)
    Select Case Column
      Case COL_NAME
        Text = .Name
        Icon = SmallIconIndex(.Name, .IsFolder)
      Case COL_SIZE
        If .IsFolder = False Then Text = SizeText(SizeInBytes(.Size))
      Case COL_WRITTEN
        Text = TimeText(.Written)
    End Select
  End With
End Sub

Private Function SizeText(ByVal Bytes As Double) As String
  If Bytes < 1024# Then
    SizeText = (Bytes & " B")
  ElseIf Bytes < 1048576# Then
    SizeText = (Format$((Bytes / 1024#), "0.0") & " KB")
  ElseIf Bytes < 1073741824# Then
    SizeText = (Format$((Bytes / 1048576#), "0.0") & " MB")
  Else
    SizeText = (Format$((Bytes / 1073741824#), "0.0") & " GB")
  End If
End Function

'A time of FILE_INFO as local date and time.
Private Function TimeText(ByVal Value As LongLong) As String
  If Value = 0 Then Exit Function
  TimeText = Format$(LocalTime(Value), "yyyy-mm-dd hh:nn")
End Function

Private Sub lvItems_ColumnClick(ByVal Column As Long)
  If m_SortCol = Column Then
    m_SortUp = Not m_SortUp
  Else
    m_SortCol = Column
    m_SortUp = True
  End If
  lvItems.SortColumn = m_SortCol
  lvItems.SortAscending = m_SortUp
  lvItems.ClearSelection
  If m_Count > 1 Then SortItems 0, (m_Count - 1)
  lvItems.Refresh
  UpdateButtons
End Sub

Private Sub lvItems_SelectionChanged()
  Dim r As Long
  r = lvItems.NextSelected(-1)
  If (m_Mode = BROWSE_SAVE) And (r >= 0) Then
    If m_Items(r).IsFolder = False Then txtName.Text = m_Items(r).Name
  End If
  UpdateButtons
End Sub

Private Sub lvItems_ItemDblClick(ByVal Row As Long)
  OpenRow Row
End Sub

Private Sub lvItems_KeyDown(KeyCode As Integer, Shift As Integer)
  Select Case KeyCode
    Case vbKeyReturn
      OpenRow lvItems.NextSelected(-1)
    Case vbKeyBack
      cmdUp_Click
  End Select
End Sub

'Goes into a folder, or chooses the file.
Private Sub OpenRow(ByVal Row As Long)
  If (Row < 0) Or (Row >= m_Count) Then Exit Sub
  If m_Items(Row).IsFolder Then
    ShowFolder JoinPath(m_Folder, m_Items(Row).Name)
  Else
    cmdOK_Click
  End If
End Sub

'--- Buttons ---

Private Sub UpdateButtons()
  Dim r As Long, ok As Boolean
  Select Case m_Mode
    Case BROWSE_FOLDER
      ok = True
    Case BROWSE_FILES
      r = lvItems.NextSelected(-1)
      Do While r >= 0
        If m_Items(r).IsFolder = False Then ok = True
        If ok Then Exit Do
        r = lvItems.NextSelected(r)
      Loop
    Case BROWSE_SAVE
      ok = (Len(Trim$(txtName.Text)) > 0)
  End Select
  cmdOK.Enabled = ok
  cmdUp.Enabled = (m_Folder <> PATH_SEP)
End Sub

Private Sub AddChosen(Path As String)
  m_ChosenCount = (m_ChosenCount + 1)
  ReDim Preserve m_Chosen(1 To m_ChosenCount)
  m_Chosen(m_ChosenCount) = Path
End Sub

Private Sub cmdOK_Click()
  Dim r As Long, p As String
  If cmdOK.Enabled = False Then Exit Sub
  m_ChosenCount = 0
  r = lvItems.NextSelected(-1)
  Select Case m_Mode
    Case BROWSE_FOLDER
      If r >= 0 Then AddChosen JoinPath(m_Folder, m_Items(r).Name) Else AddChosen m_Folder
    Case BROWSE_FILES
      Do While r >= 0
        If m_Items(r).IsFolder = False Then AddChosen JoinPath(m_Folder, m_Items(r).Name)
        r = lvItems.NextSelected(r)
      Loop
    Case BROWSE_SAVE
      p = Trim$(txtName.Text)
      If Left$(p, 1) <> PATH_SEP Then p = JoinPath(m_Folder, p)
      p = FullPath(p)
      If FolderExists(p) Then
        ShowFolder p
        Exit Sub
      End If
      If FolderExists(IIf(Len(FolderAbove(p)) = 0, PATH_SEP, FolderAbove(p))) = False Then
        m_Note = (FolderAbove(p) & ": there is no such folder.")
        DrawNote
        Exit Sub
      End If
      AddChosen p
  End Select
  If m_ChosenCount = 0 Then Exit Sub
  m_Ok = True
  Me.Hide
End Sub

Private Sub cmdCancel_Click()
  m_Ok = False
  Me.Hide
End Sub

Private Sub cmdUp_Click()
  Dim old As String, i As Long
  If m_Folder = PATH_SEP Then Exit Sub
  old = ItemName(m_Folder)
  ShowFolder IIf(Len(FolderAbove(m_Folder)) = 0, PATH_SEP, FolderAbove(m_Folder))
  'The folder it came from is selected.
  For i = 0 To (m_Count - 1)
    If m_Items(i).IsFolder And (m_Items(i).Name = old) Then
      lvItems.Selected(i) = True
      lvItems.FocusRow = i
      lvItems.EnsureVisible i
      Exit For
    End If
  Next
  UpdateButtons
End Sub

Private Sub cmdHome_Click()
  ShowFolder HomeFolder()
End Sub

Private Sub chkHidden_Click()
  ShowFolder m_Folder
End Sub

Private Sub cmdNewFolder_Click()
  Dim n As String, p As String, i As Long
  n = "New folder"
  i = 1
  Do While GetAttributes(JoinPath(m_Folder, n)) <> NO_ATTRIBUTES
    i = (i + 1)
    n = ("New folder " & i)
  Loop
  n = Trim$(InputBox("The name of the new folder:", "EasyCopy-64bit", n))
  If Len(n) = 0 Then Exit Sub
  p = JoinPath(m_Folder, n)
  If (InStr(n, PATH_SEP) = 0) And (GetAttributes(p) = NO_ATTRIBUTES) Then
    If MakeOneFolder(p) Then
      ShowFolder p
      Exit Sub
    End If
    m_Note = (p & ": " & ErrorText(FileError()))
  Else
    m_Note = (n & ": there is one of that name already, or it can't be a name.")
  End If
  DrawNote
End Sub

Private Sub txtName_Change()
  UpdateButtons
End Sub

Private Sub txtFolder_KeyPress(KeyAscii As Integer)
  If KeyAscii <> vbKeyReturn Then Exit Sub
  KeyAscii = 0
  ShowFolder Trim$(txtFolder.Text)
End Sub

Private Sub txtName_KeyPress(KeyAscii As Integer)
  If KeyAscii <> vbKeyReturn Then Exit Sub
  KeyAscii = 0
  cmdOK_Click
End Sub

'--- The window ---

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
  If KeyCode = vbKeyEscape Then
    KeyCode = 0
    cmdCancel_Click
  End If
End Sub

Private Sub Form_MouseWheel(Button As Integer, Shift As Integer, X As Single, Y As Single, Delta As Single)
  lvItems.Wheel Delta
End Sub

Private Sub Form_Activate()
  On Error Resume Next
  If m_Mode = BROWSE_SAVE Then txtName.SetFocus Else lvItems.SetFocus
  On Error GoTo 0
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
  If UnloadMode = vbFormControlMenu Then
    Cancel = 1
    cmdCancel_Click
  End If
End Sub

'Everything keeps its place at the edges; the list takes the rest.
Private Sub Form_Resize()
  Dim pX As Long, pY As Long, w As Long, h As Long, y As Long, b As Long
  pX = Screen.TwipsPerPixelX
  pY = Screen.TwipsPerPixelY
  w = (Me.ScaleWidth \ pX)
  h = (Me.ScaleHeight \ pY)
  If w < 480 Then w = 480
  If h < 260 Then h = 260
  cmdHome.Move ((w - MARGIN_PX - 60) * pX), (MARGIN_PX * pY), (60 * pX), (ROW_PX * pY)
  cmdUp.Move ((w - MARGIN_PX - 60 - GAP_PX - 50) * pX), (MARGIN_PX * pY), (50 * pX), (ROW_PX * pY)
  txtFolder.Move (MARGIN_PX * pX), (MARGIN_PX * pY), ((w - (2 * MARGIN_PX) - 116 - GAP_PX) * pX), (ROW_PX * pY)
  b = (h - MARGIN_PX - 32)
  cmdNewFolder.Move (MARGIN_PX * pX), (b * pY), (110 * pX), (32 * pY)
  cmdCancel.Move ((w - MARGIN_PX - 110) * pX), (b * pY), (110 * pX), (32 * pY)
  cmdOK.Move ((w - MARGIN_PX - 110 - GAP_PX - 140) * pX), (b * pY), (140 * pX), (32 * pY)
  b = (b - GAP_PX - ROW_PX)
  chkHidden.Move (MARGIN_PX * pX), (b * pY)
  y = (MARGIN_PX + 150)
  txtName.Move (y * pX), (b * pY), ((w - MARGIN_PX - y) * pX), (ROW_PX * pY)
  y = (MARGIN_PX + ROW_PX + GAP_PX)
  lvItems.Move (MARGIN_PX * pX), (y * pY), ((w - (2 * MARGIN_PX)) * pX), ((b - GAP_PX - y) * pY)
  If lvItems.ColumnCount > 0 Then lvItems.ColumnWidth(COL_NAME) = ((w - (2 * MARGIN_PX)) - COLS_FIXED_PX - 20)
  DrawNote
End Sub

'Why something could not be done, between the buttons.
Private Sub DrawNote()
  Dim f As StdFont, w As Long, h As Long
  w = (Me.ScaleWidth \ Screen.TwipsPerPixelX)
  h = (Me.ScaleHeight \ Screen.TwipsPerPixelY)
  Set f = New StdFont
  f.Name = "Consolas"
  f.Size = 9
  Me.Cls
  PaintLine Me, m_Note, (MARGIN_PX + 110 + GAP_PX), (h - MARGIN_PX - 32), (w - MARGIN_PX - 110 - (2 * GAP_PX) - 140), (h - MARGIN_PX), f, COLOR_YELLOW, , True
End Sub
