Attribute VB_Name = "Module1"
Option Explicit

Public Sub Zotero_ReportOrphans_ByExport_v2()
    Dim exportPath As String
    exportPath = PickFile("Select your exported Zotero library file (RDF or CSL JSON)")
    If exportPath = "" Then Exit Sub

    Dim exportText As String
    exportText = ReadUtf8File(exportPath)
    If Len(exportText) = 0 Then
        MsgBox "Could not read export file (empty or failed).", vbCritical
        Exit Sub
    End If

    ' Build set of keys that exist in CURRENT Zotero library (from export)
    Dim libKeys As Object
    Set libKeys = CreateObject("Scripting.Dictionary")
    ExtractItemKeysFromText exportText, libKeys

    If libKeys.Count = 0 Then
        MsgBox "No Zotero item keys found in export. Try exporting as 'Zotero RDF' or 'CSL JSON'.", vbCritical
        Exit Sub
    End If

    Dim doc As Document
    Set doc = ActiveDocument

    Dim results As Collection
    Set results = New Collection

    ScanDocForOrphans doc, libKeys, results

    CreateOrphanReport doc, exportPath, libKeys.Count, results

    MsgBox "Done." & vbCrLf & _
           "Keys in export: " & libKeys.Count & vbCrLf & _
           "Fields with missing keys (orphans): " & results.Count, vbInformation
End Sub

' ---------- Scan document ----------
Private Sub ScanDocForOrphans(ByVal doc As Document, ByVal libKeys As Object, ByVal results As Collection)
    Dim sr As Range
    For Each sr In doc.StoryRanges
        Do
            ScanRangeFields sr, libKeys, results
            Set sr = sr.NextStoryRange
        Loop Until sr Is Nothing
    Next sr

    ScanShapesRecursive doc.Shapes, libKeys, results

    Dim sec As Section, hf As HeaderFooter
    For Each sec In doc.Sections
        For Each hf In sec.headers
            If hf.Exists Then ScanShapesRecursive hf.Shapes, libKeys, results
        Next hf
        For Each hf In sec.Footers
            If hf.Exists Then ScanShapesRecursive hf.Shapes, libKeys, results
        Next hf
    Next sec
End Sub

Private Sub ScanRangeFields(ByVal rng As Range, ByVal libKeys As Object, ByVal results As Collection)
    On Error GoTo SafeExit

    Dim fld As Field
    For Each fld In rng.Fields
        Dim codeText As String
        codeText = fld.code.text

        If InStr(1, codeText, "ZOTERO_ITEM", vbTextCompare) > 0 And _
           InStr(1, codeText, "CSL_CITATION", vbTextCompare) > 0 Then

            Dim norm As String
            norm = Replace(codeText, "\/", "/") ' unescape JSON URLs

            Dim citedKeys As Object
            Set citedKeys = CreateObject("Scripting.Dictionary")
            ExtractItemKeysFromText norm, citedKeys   ' IMPORTANT: extracts ALL keys in the field

            If citedKeys.Count = 0 Then
                ' structurally damaged/unusual
                Dim rec0 As Object
                Set rec0 = CreateObject("Scripting.Dictionary")
                rec0("page") = SafePage(fld.Result)
                rec0("rendered") = Left$(CleanOneLine(fld.Result.text), 140)
                rec0("citationID") = ExtractCitationID(norm)
                rec0("missingKeys") = ""
                rec0("missingTitles") = ""
                rec0("flag") = "NO_KEYS_IN_FIELD"
                results.Add rec0
            Else
                Dim missing As Object
                Set missing = CreateObject("Scripting.Dictionary")

                Dim k As Variant
                For Each k In citedKeys.keys
                    If Not libKeys.Exists(CStr(k)) Then missing.Add CStr(k), True
                Next k

                If missing.Count > 0 Then
                    Dim titles As String
                    titles = ""
                    Dim mk As Variant
                    For Each mk In missing.keys
                        Dim tt As String
                        tt = TryExtractTitleForKey(norm, CStr(mk))
                        If tt = "" Then tt = "(title not found in field)"
                        If titles <> "" Then titles = titles & " | "
                        titles = titles & tt
                    Next mk

                    Dim rec As Object
                    Set rec = CreateObject("Scripting.Dictionary")
                    rec("page") = SafePage(fld.Result)
                    rec("rendered") = Left$(CleanOneLine(fld.Result.text), 140)
                    rec("citationID") = ExtractCitationID(norm)
                    rec("missingKeys") = JoinDictKeys(missing, ";")
                    rec("missingTitles") = titles
                    rec("flag") = "ORPHANED (missing key in current library export)"
                    results.Add rec
                End If
            End If
        End If
    Next fld

SafeExit:
End Sub

' ---------- Shapes (recursive, including grouped) ----------
Private Sub ScanShapesRecursive(ByVal shps As Shapes, ByVal libKeys As Object, ByVal results As Collection)
    On Error GoTo SafeExit
    Dim shp As Shape
    For Each shp In shps
        ScanOneShape shp, libKeys, results
    Next shp
SafeExit:
End Sub

Private Sub ScanOneShape(ByVal shp As Shape, ByVal libKeys As Object, ByVal results As Collection)
    On Error GoTo SafeExit

    If shp.Type = msoGroup Then
        Dim i As Long
        For i = 1 To shp.GroupItems.Count
            ScanOneShape shp.GroupItems(i), libKeys, results
        Next i
        Exit Sub
    End If

    If shp.TextFrame.HasText Then
        ScanRangeFields shp.TextFrame.TextRange, libKeys, results
    End If

SafeExit:
End Sub

' ---------- Key extraction ----------
Private Sub ExtractItemKeysFromText(ByVal text As String, ByVal dict As Object)
    ' Extract 8-char keys from "/items/ABCDEFGH" occurrences
    On Error GoTo EH

    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.IgnoreCase = True
    re.Pattern = "items\/([A-Za-z0-9]{8})"

    Dim ms As Object, m As Object
    Set ms = re.Execute(text)

    For Each m In ms
        Dim key As String
        key = UCase$(m.SubMatches(0))
        If Not dict.Exists(key) Then dict.Add key, True
    Next m
    Exit Sub
EH:
End Sub

Private Function TryExtractTitleForKey(ByVal fieldCode As String, ByVal key As String) As String
    ' Best-effort: find title near the specific items/KEY occurrence.
    On Error GoTo EH

    Dim re As Object, ms As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True
    ' Limit search window after the key to avoid runaway matches
    re.Pattern = "items\/" & key & "[\s\S]{0,2000}?""title"":\s*""([^""]+)"""

    Set ms = re.Execute(fieldCode)
    If ms.Count > 0 Then
        TryExtractTitleForKey = ms(0).SubMatches(0)
    Else
        TryExtractTitleForKey = ""
    End If
    Exit Function
EH:
    TryExtractTitleForKey = ""
End Function

Private Function ExtractCitationID(ByVal codeText As String) As String
    On Error GoTo EH
    Dim re As Object, ms As Object
    Set re = CreateObject("VBScript.RegExp")
    re.Global = False
    re.IgnoreCase = True
    re.Pattern = """citationID"":\s*""([^""]+)"""
    Set ms = re.Execute(codeText)
    If ms.Count > 0 Then ExtractCitationID = ms(0).SubMatches(0) Else ExtractCitationID = ""
    Exit Function
EH:
    ExtractCitationID = ""
End Function

' ---------- Report ----------
Private Sub CreateOrphanReport(ByVal doc As Document, ByVal exportPath As String, _
                              ByVal nLibKeys As Long, ByVal results As Collection)
    Dim rpt As Document
    Set rpt = Documents.Add

    rpt.Range.text = "Zotero orphan report (verified against current library export)" & vbCrLf & _
                     "Source document: " & doc.name & vbCrLf & _
                     "Library export: " & exportPath & vbCrLf & _
                     "Keys in export: " & nLibKeys & vbCrLf & _
                     "Fields with missing keys listed: " & results.Count & vbCrLf & vbCrLf

    Dim t As Table
    Set t = rpt.Tables.Add(rpt.Range(rpt.Content.End - 1, rpt.Content.End - 1), 1, 6)
    t.Borders.Enable = True

    t.Cell(1, 1).Range.text = "#"
    t.Cell(1, 2).Range.text = "Page"
    t.Cell(1, 3).Range.text = "Rendered"
    t.Cell(1, 4).Range.text = "Missing keys"
    t.Cell(1, 5).Range.text = "Missing titles (best-effort)"
    t.Cell(1, 6).Range.text = "Flag"
    t.Rows(1).Range.Font.Bold = True

    Dim i As Long
    For i = 1 To results.Count
        Dim rec As Object
        Set rec = results(i)
        t.Rows.Add
        t.Cell(i + 1, 1).Range.text = CStr(i)
        t.Cell(i + 1, 2).Range.text = CStr(rec("page"))
        t.Cell(i + 1, 3).Range.text = CStr(rec("rendered"))
        t.Cell(i + 1, 4).Range.text = CStr(rec("missingKeys"))
        t.Cell(i + 1, 5).Range.text = CStr(rec("missingTitles"))
        t.Cell(i + 1, 6).Range.text = CStr(rec("flag"))
    Next i

    t.AutoFitBehavior wdAutoFitContent
End Sub

' ---------- Utilities ----------
Private Function PickFile(ByVal title As String) As String
    On Error GoTo EH
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.title = title
    fd.AllowMultiSelect = False
    If fd.Show <> -1 Then PickFile = "" Else PickFile = fd.SelectedItems(1)
    Exit Function
EH:
    PickFile = ""
End Function

Private Function ReadUtf8File(ByVal path As String) As String
    On Error GoTo EH
    Dim stm As Object
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2
    stm.Charset = "utf-8"
    stm.Open
    stm.LoadFromFile path
    ReadUtf8File = stm.ReadText(-1)
    stm.Close
    Exit Function
EH:
    ReadUtf8File = ""
End Function

Private Function SafePage(ByVal rng As Range) As String
    On Error GoTo EH
    SafePage = CStr(rng.Information(wdActiveEndPageNumber))
    Exit Function
EH:
    SafePage = "?"
End Function

Private Function CleanOneLine(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, ChrW(11), " ")
    CleanOneLine = Trim$(s)
End Function

Private Function JoinDictKeys(ByVal d As Object, ByVal sep As String) As String
    Dim out As String: out = ""
    Dim k As Variant
    For Each k In d.keys
        If out <> "" Then out = out & sep
        out = out & CStr(k)
    Next k
    JoinDictKeys = out
End Function


