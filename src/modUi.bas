Attribute VB_Name = "modUi"
Option Explicit

'==============================================================================
' Module: modUi
' Purpose:
'   Every ribbon button goes through SimCmd, which catches errors so a bug
'   shows a message instead of a VBA debug window.
'==============================================================================

Public Sub SimCmd(ByVal cmd As String)
    On Error GoTo Oops
    If Sim_Busy() Then Application.StatusBar = "ILLSim is running. Use Stop or Esc before changing the model.": Exit Sub
    Select Case cmd
        Case "Demo": Explore_Demo
        Case "RangeExplorer": Explore_Range
        Case "Dashboard": Explore_Dashboard
        Case "Snapshot": Explore_Save
        Case "Profile": Explore_Profile
        Case "RunSim": Sim_Run
        Case "QuickRun": Sim_Run 1000
        Case "AddInput": UiAddInput
        Case "AddOutput": UiAddOutput
        Case "Manager": UiManager
        Case "ClearSetup": UiClearSetup
        Case "ToggleMarkers": UiToggleMarkers
        Case "OpenResults": Sim_OpenResults
        Case "RestoreInputs": UiRestoreInputs
        Case "Attrition": UiAttrition
        Case "Correlations": UiCorrelations
        Case "Settings": UiSettings
        Case "ToggleLhs": UiToggleLhs
        Case "Guide": UiGuide
        Case "Help": UiHelp
        Case Else: MsgBox "'" & cmd & "' is coming in a later ILLSim phase.", vbInformation, "ILLSim"
    End Select
    Exit Sub
Oops:
    Application.StatusBar = False
    MsgBox "ILLSim hit a problem in '" & cmd & "':" & vbCrLf & Err.Description, vbExclamation, "ILLSim"
End Sub

' True when there is a workbook and a plain cell selection to work with
Private Function HaveCells(ByRef sel As Range) As Boolean
    If ActiveWorkbook Is Nothing Then Exit Function
    If TypeName(Selection) <> "Range" Then MsgBox "Select a cell first.", vbInformation, "ILLSim": Exit Function
    Set sel = Selection
    If sel.Areas.Count > 1 Then MsgBox "Select one block of cells.", vbInformation, "ILLSim": Exit Function
    If sel.Worksheet.Parent Is ThisWorkbook Then MsgBox "Switch to your model workbook first.", vbInformation, "ILLSim": Exit Function
    HaveCells = True
End Function

' Open the Add Input window on the selected cells (up to 500 at once).
Private Sub UiAddInput()
    Dim sel As Range, f As frmInput
    If Not HaveCells(sel) Then Exit Sub
    If sel.Cells.CountLarge > 500 Then MsgBox "Select 500 cells or fewer at a time.", vbInformation, "ILLSim": Exit Sub
    Set f = New frmInput
    f.Begin sel
    f.Show
    If f.Accepted Then Application.StatusBar = "ILLSim: " & f.AddedCount & " input(s) saved. Add an Output next, then Run Simulation."
    Unload f
End Sub

' Track each selected cell as an output (up to 100 at once).
Private Sub UiAddOutput()
    Dim sel As Range, c As Range, msg As String
    If Not HaveCells(sel) Then Exit Sub
    If sel.Cells.CountLarge > 100 Then MsgBox "Select 100 cells or fewer at a time.", vbInformation, "ILLSim": Exit Sub
    For Each c In sel.Cells
        msg = Setup_AddOutput(c)
        If Len(msg) > 0 Then MsgBox msg, vbExclamation, "ILLSim": Exit Sub
    Next c
    Application.StatusBar = "ILLSim: " & sel.Cells.Count & " output(s) added"
End Sub

' Open the Manager; if the user picked Go To, jump to that cell after it closes.
Private Sub UiManager()
    Dim f As frmManager, wb As Workbook
    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    If wb Is ThisWorkbook Then MsgBox "Switch to your model workbook first.", vbInformation, "ILLSim": Exit Sub
    Set f = New frmManager
    f.Begin wb
    f.Show
    If Len(f.GoToSheet) > 0 Then
        On Error Resume Next
        wb.Activate
        wb.Worksheets(f.GoToSheet).Activate
        wb.Worksheets(f.GoToSheet).Range(f.GoToCell).Select
        On Error GoTo 0
    End If
    Unload f
End Sub

' Open the Correlations window for the active model.
Private Sub UiCorrelations()
    Dim f As frmCorrelation
    If ActiveWorkbook Is Nothing Then Exit Sub
    If ActiveWorkbook Is ThisWorkbook Then MsgBox "Switch to your model workbook first.", vbInformation, "ILLSim": Exit Sub
    If Setup_Sheet(ActiveWorkbook, False) Is Nothing Then MsgBox "Add at least two random inputs first (Add Input), then link them here.", vbInformation, "ILLSim": Exit Sub
    Set f = New frmCorrelation
    f.Begin ActiveWorkbook
    f.Show
    Unload f
End Sub

' Open Settings; if it was saved, apply any change to the markers and refresh the ribbon.
Private Sub UiSettings()
    Dim f As frmSettings, wasMarkers As Boolean
    wasMarkers = Set_ShowMarkers()
    Set f = New frmSettings
    f.LoadCurrent
    f.Show
    If f.Accepted Then
        If Set_ShowMarkers() <> wasMarkers And Not ActiveWorkbook Is Nothing Then
            If Not ActiveWorkbook Is ThisWorkbook Then
                If Set_ShowMarkers() Then Setup_ApplyMarkers ActiveWorkbook Else Setup_RemoveMarkers ActiveWorkbook
            End If
        End If
        SimRib_Invalidate "edtIter": SimRib_Invalidate "chkLhs": SimRib_Invalidate "btnMarkers"
        Application.StatusBar = "ILLSim: settings saved"
    End If
    Unload f
End Sub

' Flip Latin Hypercube sampling on or off.
Private Sub UiToggleLhs()
    Dim on_ As Boolean
    on_ = (Set_Sampling() <> "LHS")
    SaveSetting "Sampling", IIf(on_, "LHS", "Simple")
    SimRib_Invalidate "chkLhs"
    Application.StatusBar = "ILLSim: " & IIf(on_, "Latin Hypercube sampling on (steadier results for the same iterations)", "Latin Hypercube sampling off (simple sampling)")
End Sub

' Open the Attrition Helper on the selected cell(s).
Private Sub UiAttrition()
    Dim sel As Range, f As frmAttrition
    If Not HaveCells(sel) Then Exit Sub
    Set f = New frmAttrition
    f.Begin sel
    f.Show
    If f.Accepted Then Application.StatusBar = "ILLSim: attrition input(s) saved. Add an Output next, then Run Simulation."
    Unload f
End Sub

' Remove all ILLSim setup from the active workbook, after asking.
Private Sub UiClearSetup()
    Dim wb As Workbook
    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    If Setup_Sheet(wb, False) Is Nothing Then MsgBox "There is no ILLSim setup in " & wb.Name & ".", vbInformation, "ILLSim": Exit Sub
    If MsgBox("Remove all ILLSim inputs and outputs (" & Setup_InputCount(wb) & " in, " & Setup_OutputCount(wb) & " out) from " & wb.Name & "?" & _
              vbCrLf & vbCrLf & "Your cells and numbers are not changed; only the ILLSim setup and the colored markers go.", _
              vbYesNo + vbQuestion, "ILLSim - Clear Setup") = vbNo Then Exit Sub
    Setup_ClearAll wb
    Application.StatusBar = "ILLSim: setup cleared"
End Sub

' Show or hide the purple / green cell colors.
Private Sub UiToggleMarkers()
    Dim on_ As Boolean
    on_ = Not Set_ShowMarkers()
    SaveSetting "ShowMarkers", IIf(on_, "1", "0")
    If Not ActiveWorkbook Is Nothing Then
        If on_ Then Setup_ApplyMarkers ActiveWorkbook Else Setup_RemoveMarkers ActiveWorkbook
    End If
    SimRib_Invalidate "btnMarkers"
End Sub

' Put every input back to the value saved before the last run (for a crash mid-run).
Private Sub UiRestoreInputs()
    Dim n As Long
    If ActiveWorkbook Is Nothing Then Exit Sub
    Dim countInputs As Long, model As Workbook
    Set model = ActiveWorkbook
    countInputs = Setup_InputCount(model)
    If countInputs = 0 Then MsgBox "There are no inputs to restore.", vbInformation, "ILLSim": Exit Sub
    If MsgBox("Replace current input values with saved values in " & model.Name & "? This includes disabled inputs. Formulas will be skipped.", vbYesNo + vbDefaultButton2 + vbQuestion, "ILLSim") <> vbYes Then Exit Sub
    n = Setup_RestoreInputs(model)
    MsgBox n & " restored, " & (countInputs - n) & " skipped. Check for formulas, text, protected cells or missing sheets.", vbInformation, "ILLSim"
End Sub

' Cheat sheet, then optional detail on one distribution
Private Sub UiGuide()
    Dim s As String, k As Long
    MsgBox Guide_Overview(), vbInformation, "ILLSim - Which Distribution?"
    s = InputBox("Want details on one? Type its name (Normal, Lognormal, Triangular, PERT, Uniform, Discrete, Bernoulli, Binomial, Poisson, Beta), or leave blank.", _
                 "ILLSim - Which Distribution?")
    If Len(Trim$(s)) = 0 Then Exit Sub
    k = Dist_Kind(s)
    If k = 0 Then MsgBox "'" & s & "' is not one of the available distributions.", vbInformation, "ILLSim": Exit Sub
    MsgBox Guide_Text(k), vbInformation, "ILLSim - " & Dist_Name(k)
End Sub

' A short how-to in a message box.
Private Sub UiHelp()
    MsgBox "ILLSim " & ILLSIM_VERSION & " - Monte Carlo simulation for Excel" & vbCrLf & vbCrLf & _
           "1. Select a typed-in number > Add Input > pick a distribution." & vbCrLf & _
           "2. Select a result cell > Add Output." & vbCrLf & _
           "3. Set Iterations on the ribbon > Run Simulation." & vbCrLf & vbCrLf & _
           "Manager lists everything you set up. Esc stops a run." & vbCrLf & _
           "Your inputs are always put back. Results open in a new workbook" & vbCrLf & _
           "(or in your model: Settings > Put results in this workbook)." & vbCrLf & vbCrLf & _
           "Try Example builds a ready-to-run model. On Summary, select an output row and choose Dashboard or Save Scenario." & vbCrLf & _
           "Profile & Fit analyzes a selected column of historical values.", vbInformation, "ILLSim"
End Sub
