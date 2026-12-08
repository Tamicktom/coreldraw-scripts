Attribute VB_Name = "GenerateShelfTags"
Option Explicit

' Generate supermarket shelf tags from a weekly Excel list.
' Draws tags (red price bar + description lines) into two new documents (frente / verso).
' Geometry and type sizes follow tags.cdr (visual reference only). Document units are inches.

Private Const MARGIN_IN As Double = 0.4
Private Const TAG_GAP_IN As Double = 0.25
Private Const SEP_GAP_IN As Double = 0.15
Private Const PAGE_W_IN As Double = 8.5
Private Const PAGE_H_IN As Double = 11#
Private Const WRAP_MIN As Long = 12
Private Const WRAP_MAX As Long = 16
Private Const PROMO_LEN As Long = 40

' Tag envelope: 23.45 mm tall (bar +10% vs tags.cdr). Width is max(bar, description).
Private Const TAG_H_IN As Double = 0.922677165354331     ' 23.436 mm
Private Const BAR_H_IN As Double = 0.483307086614173     ' 12.276 mm (+10%)
Private Const GAP_BAR_DESC_IN As Double = 0.0925196850393701 ' 2.35 mm
Private Const DESC_H_IN As Double = 0.310629921259843    ' 7.89 mm
Private Const DESC_W_IN As Double = 0.943307086614173    ' 23.96 mm
Private Const BAR_W_1_IN As Double = 0.78740157480315    ' 20.00 mm
Private Const BAR_W_2_IN As Double = 1.16141732283465    ' 29.50 mm
Private Const BAR_W_3_IN As Double = 1.55511811023622    ' 39.50 mm
' Master bar path AABB in tags.cdr object space (mm). Mapped onto each digit-width box.
Private Const BAR_LOCAL_L_MM As Double = -14.6916
Private Const BAR_LOCAL_B_MM As Double = -3.4688
Private Const BAR_LOCAL_W_MM As Double = 29.251
Private Const BAR_LOCAL_H_MM As Double = 13.0177
Private Const BAR_LOCAL_WALL_L_MM As Double = -12.7351    ' body left after pointer
Private Const LINE_H_IN As Double = 0.0783464566929134   ' 1.99 mm
Private Const LINE_GAP_12_IN As Double = 0.0322834645669291 ' 0.82 mm
Private Const LINE_GAP_23_IN As Double = 0.0433070866141732 ' 1.10 mm
Private Const PRICE_LEFT_PAD_IN As Double = 0.0196850393700787 ' 0.50 mm after pointer
Private Const CENTS_INSET_IN As Double = 0.031496062992126 ' 0.80 mm from top/right

Private Const FONT_NAME As String = "Calibri"
Private Const PRICE_PT As Double = 48.36
Private Const CENTS_PT As Double = 22.12
Private Const DESC_PT As Double = 8.85

' Product photos (optional). Empty PHOTO_FOLDER skips import; tags still generate.
Private Const PHOTO_FOLDER As String = "C:\scripts\fotos"
Private Const PHOTO_MAX_IN As Double = 1.18110236220472    ' 30 mm longest side
Private Const PHOTO_GAP_IN As Double = 0.0590551181102362  ' 1.5 mm above tag

' Speed switches. Set either to False to go back to the previous (slower) behavior
' if the output ever differs: Optimization stays off and grouping uses the selection.
Private Const USE_OPTIMIZATION As Boolean = True
Private Const USE_SHAPERANGE_GROUP As Boolean = True

Private Type PhotoRec
    Path As String
    Key As String
    FileName As String
    TokenBlob As String
    SigBlob As String
    SizeBlob As String
    FileStamp As Double
End Type

Private mWarnings As Collection
Private mStep As String
Private mPhotoIndex As Object      ' normalized key -> index into mPhotos
Private mPhotos() As PhotoRec
Private mPhotoCount As Long
Private mPhotosPlaced As Long
Private mPhotosMissed As Long

Public Sub GenerateShelfTags()
    Dim xlsxPath As String
    Dim products As Collection
    Dim destFolder As String
    Dim stem As String
    Dim optPrev As Boolean
    Dim optSaved As Boolean
    Dim frenteCount As Long
    Dim versoCount As Long
    Dim skippedDigits As Long
    Dim destFrente As Document
    Dim destVerso As Document
    Dim tStart As Single
    Dim tMark As Single
    Dim timing As String

    Set mWarnings = New Collection
    mStep = "start"
    Set mPhotoIndex = Nothing
    mPhotoCount = 0
    mPhotosPlaced = 0
    mPhotosMissed = 0

    On Error GoTo Fail

    mStep = "pick workbook"
    xlsxPath = PickExcelFile()
    If xlsxPath = "" Then Exit Sub

    tStart = Timer
    tMark = tStart
    mStep = "read workbook"
    Set products = ReadProductsFromXlsx(xlsxPath)
    LapTime timing, "read", tMark

    If products.Count = 0 Then
        MsgBox "No product rows found in the workbook.", vbExclamation, "Shelf tags"
        Exit Sub
    End If

    destFolder = FolderOf(xlsxPath)
    stem = FileStem(xlsxPath)

    mStep = "index photos"
    If Trim$(PHOTO_FOLDER) <> "" Then Set mPhotoIndex = IndexPngFolder(PHOTO_FOLDER)
    LapTime timing, "photo index", tMark

    ' Optimization skips screen redraws while drawing (big speed-up). USE_OPTIMIZATION = False
    ' restores the previous behavior (always off) if Import / grouping misbehave with it on.
    mStep = "optimization"
    optPrev = Application.Optimization
    optSaved = True
    Application.Optimization = USE_OPTIMIZATION

    mStep = "create frente document"
    Set destFrente = NewLetterDocument()
    mStep = "fill frente"
    skippedDigits = skippedDigits + FillDocument(destFrente, products, "FRENTE", frenteCount)
    mStep = "save frente"
    SaveCdr destFrente, destFolder & stem & "-frente.cdr"
    LapTime timing, "frente", tMark

    mStep = "create verso document"
    Set destVerso = NewLetterDocument()
    mStep = "fill verso"
    skippedDigits = skippedDigits + FillDocument(destVerso, products, "VERSO", versoCount)
    mStep = "save verso"
    SaveCdr destVerso, destFolder & stem & "-verso.cdr"
    LapTime timing, "verso", tMark

    Application.Optimization = optPrev
    RefreshScreen
    ' Timing goes to the VBA Immediate window (Ctrl+G) only; the operator message is unchanged.
    Debug.Print "GenerateShelfTags " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & _
                " | total " & Format$(TimerDiff(tStart), "0.00") & " s" & timing

    MsgBox BuildSummary(frenteCount, versoCount, skippedDigits, destFolder, stem), vbInformation, "Shelf tags"
    Exit Sub

Fail:
    Dim errNum As Long
    Dim errDesc As String
    Dim errSrc As String
    Dim errStep As String
    errNum = Err.Number
    errDesc = Err.Description
    errSrc = Err.Source
    errStep = mStep
    On Error Resume Next
    If optSaved Then Application.Optimization = optPrev
    RefreshScreen
    DeleteUnzipRoot
    Err.Clear
    MsgBox "Step: " & errStep & vbCrLf & _
           "Error " & CStr(errNum) & ": " & errDesc & vbCrLf & _
           errSrc, vbCritical, "Shelf tags"
End Sub

Public Sub DumpTagChildNames()
    Dim doc As Document
    Dim names As String
    Dim i As Long
    Dim tagName As String
    Dim grp As Shape

    If Documents.Count = 0 Then
        MsgBox "Open tags.cdr first.", vbExclamation, "DumpTagChildNames"
        Exit Sub
    End If

    Set doc = ActiveDocument
    For i = 1 To 3
        tagName = "tag-" & CStr(i)
        Set grp = FindOnPage(doc.Pages(1), tagName)
        names = names & tagName & vbCrLf
        If grp Is Nothing Then
            names = names & "  (not found)" & vbCrLf
        Else
            CollectChildNames grp, "  ", names
        End If
        names = names & vbCrLf
    Next i

    If Len(names) > 1000 Then names = Left$(names, 1000) & vbCrLf & "..."
    MsgBox names, vbInformation, "Tag child names"
End Sub

Private Function PickExcelFile() As String
    Dim path As String
    On Error Resume Next
    path = CorelScriptTools.GetFileBox("Excel (*.xlsx)|*.xlsx|All Files (*.*)|*.*", "Select weekly list", 0, "", "xlsx", "C:\scripts")
    If path = "" Then
        path = Application.GetFileBox("Excel (*.xlsx)|*.xlsx", "Select weekly list", "", "C:\scripts", False)
    End If
    Err.Clear
    On Error GoTo 0
    PickExcelFile = Trim$(path)
End Function

Private Function ReadProductsFromXlsx(ByVal xlsxPath As String) As Collection
    Dim unpackDir As String
    Dim strings() As String
    Dim stringCount As Long
    Dim rawA As String
    Dim rawB As String
    Dim rawC As String
    Dim sheetPath As String
    Dim sheetXml As Object
    Dim rowNodes As Object
    Dim rowNode As Object
    Dim list As Collection
    Dim colA As String
    Dim colB As String
    Dim colC As String
    Dim price As Double
    Dim dept As String
    Dim side As String
    Dim item As Collection
    Dim r As Long

    unpackDir = UnzipXlsx(xlsxPath)
    stringCount = LoadSharedStrings(unpackDir & "\xl\sharedStrings.xml", strings)
    sheetPath = unpackDir & "\xl\worksheets\sheet1.xml"
    If Dir$(sheetPath) = "" Then
        Err.Raise 513, , "sheet1.xml was not found inside the workbook."
    End If

    Set sheetXml = LoadXmlFile(sheetPath)
    Set rowNodes = sheetXml.SelectNodes("/m:worksheet/m:sheetData/m:row")
    Set list = New Collection

    For Each rowNode In rowNodes
        r = CLng(Val("0" & XmlAttr(rowNode, "r")))
        ReadRowABC rowNode, strings, stringCount, rawA, rawB, rawC
        colA = NormalizeSpaces(rawA)
        colB = NormalizeSpaces(rawB)
        colC = NormalizeSpaces(UCase$(rawC))

        If colA = "" And colB = "" And colC = "" Then
            ' empty
        ElseIf IsHeaderRow(colB, colC) Then
            ' skip
        ElseIf TryPrice(colB, price) And colA <> "" Then
            side = colC
            If side <> "FRENTE" And side <> "VERSO" Then
                AddWarning "Row " & CStr(r) & ": ignored (FRENTE/VERSO missing)."
            ElseIf dept = "" Then
                AddWarning "Row " & CStr(r) & ": ignored (no department yet)."
            Else
                Set item = New Collection
                item.Add dept, "Dept"
                item.Add colA, "Name"
                item.Add price, "Price"
                item.Add side, "Side"
                item.Add r, "Row"
                list.Add item
            End If
        ElseIf IsPromoRow(colA, colB) Then
            ' skip promo
        ElseIf colA <> "" And colB = "" Then
            dept = UCase$(colA)
        End If
    Next rowNode

    On Error Resume Next
    DeleteUnzipRoot
    Err.Clear
    On Error GoTo 0

    Set ReadProductsFromXlsx = list
End Function

Private Function UnzipXlsx(ByVal xlsxPath As String) As String
    Dim fso As Object
    Dim shApp As Object
    Dim rootDir As String
    Dim zipPath As String
    Dim extractDir As String
    Dim vZip As Variant
    Dim vDest As Variant
    Dim t0 As Single
    Dim sheetPath As String
    Dim sharedPath As String
    Dim needShared As Boolean
    Dim sheetLen As Long
    Dim sharedLen As Long
    Dim prevSheetLen As Long
    Dim prevSharedLen As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    rootDir = UnzipRootDir()
    If fso.FolderExists(rootDir) Then
        On Error Resume Next
        fso.DeleteFolder rootDir, True
        Err.Clear
        On Error GoTo 0
    End If
    fso.CreateFolder rootDir
    zipPath = rootDir & "\book.zip"
    extractDir = rootDir & "\unpack"
    fso.CopyFile xlsxPath, zipPath, True
    fso.CreateFolder extractDir

    Set shApp = CreateObject("Shell.Application")
    vZip = zipPath
    vDest = extractDir
    ' Only wait for sharedStrings.xml when the archive really has it (detection failure = do not wait).
    needShared = ZipHasEntry(shApp, zipPath & "\xl", "sharedStrings.xml")
    shApp.Namespace(vDest).CopyHere shApp.Namespace(vZip).Items, 20

    ' CopyHere is asynchronous: wait until the needed parts exist and their size stops changing.
    sheetPath = extractDir & "\xl\worksheets\sheet1.xml"
    sharedPath = extractDir & "\xl\sharedStrings.xml"
    prevSheetLen = -1
    prevSharedLen = -1
    t0 = Timer
    Do
        sheetLen = FileLength(sheetPath)
        If needShared Then
            sharedLen = FileLength(sharedPath)
        Else
            sharedLen = 0
        End If
        If sheetLen > 0 And sharedLen >= 0 And sheetLen = prevSheetLen And sharedLen = prevSharedLen Then
            If Not needShared Or sharedLen > 0 Then Exit Do
        End If
        prevSheetLen = sheetLen
        prevSharedLen = sharedLen
        If TimerDiff(t0) > 20 Then
            Err.Raise 513, , "Could not unzip the .xlsx file (waited for sheet1.xml / sharedStrings.xml)."
        End If
        PauseSeconds 0.2
    Loop

    UnzipXlsx = extractDir
End Function

Private Function UnzipRootDir() As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    UnzipRootDir = fso.GetSpecialFolder(2) & "\corel-shelf-tags"
End Function

' True when folderPath (a path inside a .zip, e.g. "C:\...\book.zip\xl") lists itemName.
Private Function ZipHasEntry(shApp As Object, ByVal folderPath As String, ByVal itemName As String) As Boolean
    Dim ns As Object
    Dim it As Object
    Dim vPath As Variant
    On Error Resume Next
    vPath = folderPath
    Set ns = shApp.Namespace(vPath)
    If Not ns Is Nothing Then
        Set it = ns.ParseName(itemName)
        ZipHasEntry = Not (it Is Nothing)
    End If
    Err.Clear
    On Error GoTo 0
End Function

' File size in bytes, or -1 when the file is missing or still locked.
Private Function FileLength(ByVal path As String) As Long
    Dim n As Long
    n = -1
    On Error Resume Next
    If Dir$(path) <> "" Then n = FileLen(path)
    If Err.Number <> 0 Then n = -1
    Err.Clear
    On Error GoTo 0
    FileLength = n
End Function

Private Sub PauseSeconds(ByVal seconds As Single)
    Dim t0 As Single
    t0 = Timer
    Do While TimerDiff(t0) < seconds
        DoEvents
    Loop
End Sub

' Append " | label x.xx s" to acc and restart the lap clock.
Private Sub LapTime(ByRef acc As String, ByVal label As String, ByRef tMark As Single)
    acc = acc & " | " & label & " " & Format$(TimerDiff(tMark), "0.00") & " s"
    tMark = Timer
End Sub

' Repaint after running with Application.Optimization = True.
Private Sub RefreshScreen()
    On Error Resume Next
    Application.Refresh
    If Not ActiveWindow Is Nothing Then ActiveWindow.Refresh
    Err.Clear
    On Error GoTo 0
End Sub

Private Function TimerDiff(ByVal t0 As Single) As Single
    Dim t1 As Single
    t1 = Timer
    If t1 >= t0 Then
        TimerDiff = t1 - t0
    Else
        TimerDiff = (86400! - t0) + t1
    End If
End Function

' Delete the whole temp unzip root (book.zip + unpack folder).
Private Sub DeleteUnzipRoot()
    Dim fso As Object
    Dim rootDir As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    rootDir = UnzipRootDir()
    If fso.FolderExists(rootDir) Then
        fso.DeleteFolder rootDir, True
    End If
End Sub

' Fill strings(0..n-1) with the shared string table (index = <v> of t="s" cells). Returns n.
' An array instead of a Collection: indexed Collection reads walk the list.
Private Function LoadSharedStrings(ByVal path As String, ByRef strings() As String) As Long
    Dim xml As Object
    Dim nodes As Object
    Dim si As Object
    Dim tNodes As Object
    Dim tNode As Object
    Dim acc As String
    Dim n As Long

    If Dir$(path) = "" Then Exit Function

    Set xml = LoadXmlFile(path)
    Set nodes = xml.SelectNodes("/m:sst/m:si")
    If nodes.Length = 0 Then Exit Function
    ReDim strings(0 To nodes.Length - 1)
    For Each si In nodes
        acc = ""
        Set tNodes = si.SelectNodes(".//m:t")
        For Each tNode In tNodes
            acc = acc & tNode.Text
        Next tNode
        strings(n) = acc
        n = n + 1
    Next si
    LoadSharedStrings = n
End Function

Private Function LoadXmlFile(ByVal path As String) As Object
    Dim xml As Object
    On Error Resume Next
    Set xml = CreateObject("MSXML2.DOMDocument.6.0")
    If xml Is Nothing Then Set xml = CreateObject("MSXML2.DOMDocument.3.0")
    If xml Is Nothing Then Set xml = CreateObject("MSXML2.DOMDocument")
    Err.Clear
    On Error GoTo 0
    If xml Is Nothing Then
        Err.Raise 429, , "MSXML is not available to read the workbook."
    End If
    xml.async = False
    xml.validateOnParse = False
    xml.setProperty "SelectionLanguage", "XPath"
    xml.setProperty "SelectionNamespaces", "xmlns:m='http://schemas.openxmlformats.org/spreadsheetml/2006/main'"
    If xml.Load(path) = False Then
        Err.Raise 513, , "Could not parse XML: " & path
    End If
    Set LoadXmlFile = xml
End Function

' Read columns A, B and C of one <row> in a single pass. For each column the first
' matching <c> wins (even if it has no value), as before.
Private Sub ReadRowABC(rowNode As Object, strings() As String, ByVal stringCount As Long, ByRef a As String, ByRef b As String, ByRef c As String)
    Dim cell As Object
    Dim col As String
    Dim gotA As Boolean
    Dim gotB As Boolean
    Dim gotC As Boolean

    a = ""
    b = ""
    c = ""
    For Each cell In rowNode.SelectNodes("m:c")
        col = CellColumn(XmlAttr(cell, "r"))
        If col = "A" And Not gotA Then
            a = CellValue(cell, strings, stringCount)
            gotA = True
        ElseIf col = "B" And Not gotB Then
            b = CellValue(cell, strings, stringCount)
            gotB = True
        ElseIf col = "C" And Not gotC Then
            c = CellValue(cell, strings, stringCount)
            gotC = True
        End If
        If gotA And gotB And gotC Then Exit For
    Next cell
End Sub

Private Function CellValue(cell As Object, strings() As String, ByVal stringCount As Long) As String
    Dim t As String
    Dim vNode As Object
    Dim idx As Long
    Dim inlineNode As Object

    t = XmlAttr(cell, "t")
    If t = "s" Then
        Set vNode = cell.SelectSingleNode("m:v")
        If Not vNode Is Nothing Then
            idx = CLng(Val(vNode.Text))
            If idx >= 0 And idx < stringCount Then CellValue = strings(idx)
        End If
    ElseIf t = "inlineStr" Then
        Set inlineNode = cell.SelectSingleNode(".//m:t")
        If Not inlineNode Is Nothing Then CellValue = inlineNode.Text
    Else
        ' "str", "n", "b" and untyped cells: raw <v> text.
        Set vNode = cell.SelectSingleNode("m:v")
        If Not vNode Is Nothing Then CellValue = vNode.Text
    End If
End Function

Private Function XmlAttr(node As Object, ByVal attrName As String) As String
    Dim a As Object
    On Error Resume Next
    Set a = node.Attributes.getNamedItem(attrName)
    If Not a Is Nothing Then XmlAttr = a.Text
    Err.Clear
    On Error GoTo 0
End Function

Private Function CellColumn(ByVal ref As String) As String
    Dim i As Long
    Dim ch As String
    For i = 1 To Len(ref)
        ch = Mid$(ref, i, 1)
        If ch >= "0" And ch <= "9" Then Exit For
        CellColumn = CellColumn & ch
    Next i
End Function

Private Function IsHeaderRow(ByVal bText As String, ByVal colC As String) As Boolean
    Dim uB As String
    uB = UCase$(bText)
    If InStr(1, uB, "PRECO", vbTextCompare) > 0 Then IsHeaderRow = True
    If InStr(1, uB, "VENDA", vbTextCompare) > 0 Then IsHeaderRow = True
    If InStr(1, colC, "FRENTE/VERSO", vbTextCompare) > 0 Then IsHeaderRow = True
End Function

Private Function IsPromoRow(ByVal colA As String, ByVal bText As String) As Boolean
    Dim u As String
    If colA = "" Or bText <> "" Then Exit Function
    u = UCase$(colA)
    If InStr(u, "WHATSAPP") > 0 Then IsPromoRow = True
    If InStr(u, "OFERTAS VALIDAS") > 0 Or InStr(u, "OFERTAS VÁLIDAS") > 0 Then IsPromoRow = True
    If InStr(u, "RECEBA") > 0 Then IsPromoRow = True
    If Len(colA) > PROMO_LEN Then IsPromoRow = True
End Function

Private Function TryPrice(ByVal v As Variant, ByRef price As Double) As Boolean
    Dim t As String
    Dim i As Long
    Dim ch As String
    Dim dots As Long
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    t = NormalizeSpaces(CStr(v))
    If t = "" Then Exit Function
    t = Replace(t, ",", ".")
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch = "." Then
            dots = dots + 1
        ElseIf ch < "0" Or ch > "9" Then
            If Not (i = 1 And ch = "-") Then Exit Function
        End If
    Next i
    If dots > 1 Then Exit Function
    price = Val(t)
    TryPrice = True
End Function

Private Function NewLetterDocument() As Document
    Dim doc As Document
    Set doc = Application.CreateDocument
    doc.Unit = cdrInch
    On Error Resume Next
    doc.ReferencePoint = cdrBottomLeft
    Err.Clear
    On Error GoTo 0
    doc.ActivePage.SetSize PAGE_W_IN, PAGE_H_IN
    Set NewLetterDocument = doc
End Function

Private Function FillDocument(destDoc As Document, products As Collection, ByVal side As String, ByRef tagCount As Long) As Long
    Dim item As Object
    Dim currentDept As String
    Dim x As Double
    Dim rowTop As Double
    Dim rowMaxH As Double
    Dim pageW As Double
    Dim pageH As Double
    Dim sepH As Double
    Dim tag As Shape
    Dim intText As String
    Dim centsText As String
    Dim digits As Long
    Dim line1 As String
    Dim line2 As String
    Dim line3 As String
    Dim skipped As Long
    Dim firstOnPage As Boolean
    Dim tagW As Double
    Dim blockW As Double
    Dim blockH As Double
    Dim tagX As Double
    Dim photoPath As String
    Dim photo As Shape

    destDoc.Activate
    destDoc.Unit = cdrInch
    pageW = destDoc.ActivePage.SizeWidth
    pageH = destDoc.ActivePage.SizeHeight
    x = MARGIN_IN
    rowTop = pageH - MARGIN_IN
    rowMaxH = 0
    firstOnPage = True
    tagCount = 0
    sepH = 0.35

    For Each item In products
        mStep = "fill " & LCase$(side) & " / " & CStr(item("Dept")) & " / " & CStr(item("Name"))
        If CStr(item("Side")) <> side Then GoTo NextProduct

        SplitPrice CDbl(item("Price")), intText, centsText, digits
        If digits >= 4 Then
            skipped = skipped + 1
            AddWarning CStr(item("Name")) & ": skipped (4+ integer digits)."
            GoTo NextProduct
        End If

        If CStr(item("Dept")) <> currentDept Then
            currentDept = CStr(item("Dept"))
            If Not firstOnPage Then
                x = MARGIN_IN
                rowTop = rowTop - rowMaxH - TAG_GAP_IN - SEP_GAP_IN
                rowMaxH = 0
            End If
            If rowTop - sepH < MARGIN_IN Then
                StartNewPage destDoc, pageW, pageH, x, rowTop, rowMaxH
            End If
            PlaceSeparator destDoc, currentDept, MARGIN_IN, rowTop
            rowTop = rowTop - sepH - SEP_GAP_IN
            x = MARGIN_IN
            rowMaxH = 0
            firstOnPage = False
        End If

        tagW = TagOuterWidthIn(digits)
        photoPath = ""
        Set photo = Nothing
        If Not mPhotoIndex Is Nothing Then
            photoPath = LookupPhoto(CStr(item("Name")))
            If photoPath = "" Then
                mPhotosMissed = mPhotosMissed + 1
                AddWarning CStr(item("Name")) & ": no matching PNG."
            End If
        End If
        If photoPath <> "" Then
            blockW = tagW
            If PHOTO_MAX_IN > blockW Then blockW = PHOTO_MAX_IN
            blockH = PHOTO_MAX_IN + PHOTO_GAP_IN + TAG_H_IN
        Else
            blockW = tagW
            blockH = TAG_H_IN
        End If

        If x > MARGIN_IN And (x + blockW) > (pageW - MARGIN_IN) Then
            x = MARGIN_IN
            rowTop = rowTop - rowMaxH - TAG_GAP_IN
            rowMaxH = 0
        End If
        If rowTop - blockH < MARGIN_IN Then
            StartNewPage destDoc, pageW, pageH, x, rowTop, rowMaxH
        End If

        tagX = x + (blockW - tagW) / 2#
        SplitDescription CStr(item("Name")), line1, line2, line3
        Set tag = DrawShelfTag(destDoc, tagX, rowTop - blockH, intText, centsText, line1, line2, line3)
        If tag Is Nothing Then
            skipped = skipped + 1
            AddWarning CStr(item("Name")) & ": draw failed."
            GoTo NextProduct
        End If

        If photoPath <> "" Then
            Set photo = PlaceProductPhoto(destDoc, photoPath, x, rowTop, blockW)
            If photo Is Nothing Then
                mPhotosMissed = mPhotosMissed + 1
                AddWarning CStr(item("Name")) & ": PNG import failed."
            Else
                mPhotosPlaced = mPhotosPlaced + 1
                Set tag = GroupPhotoAndTag(tag, photo)
            End If
        End If

        x = x + blockW + TAG_GAP_IN
        If blockH > rowMaxH Then rowMaxH = blockH
        tagCount = tagCount + 1

NextProduct:
    Next item

    FillDocument = skipped
End Function

Private Function BarWidthIn(ByVal digits As Long) As Double
    Select Case digits
        Case 1
            BarWidthIn = BAR_W_1_IN
        Case 2
            BarWidthIn = BAR_W_2_IN
        Case Else
            BarWidthIn = BAR_W_3_IN
    End Select
End Function

' Left edge of the tag envelope relative to the bar's left edge (<= 0 when the
' description block is wider than the bar). Shared by layout and drawing.
Private Function TagEnvelopeLeftIn(ByVal barW As Double) As Double
    Dim descLeft As Double
    descLeft = (barW - DESC_W_IN) / 2#
    If descLeft > 0 Then descLeft = 0
    TagEnvelopeLeftIn = descLeft
End Function

Private Function TagOuterWidthIn(ByVal digits As Long) As Double
    Dim barW As Double
    Dim descLeft As Double
    Dim tagRight As Double

    barW = BarWidthIn(digits)
    descLeft = (barW - DESC_W_IN) / 2#
    tagRight = barW
    If descLeft + DESC_W_IN > tagRight Then tagRight = descLeft + DESC_W_IN
    TagOuterWidthIn = tagRight - TagEnvelopeLeftIn(barW)
End Function

Private Sub StartNewPage(destDoc As Document, ByRef pageW As Double, ByRef pageH As Double, _
                         ByRef x As Double, ByRef rowTop As Double, ByRef rowMaxH As Double)
    AddLetterPage destDoc
    destDoc.Activate
    pageH = destDoc.ActivePage.SizeHeight
    pageW = destDoc.ActivePage.SizeWidth
    rowTop = pageH - MARGIN_IN
    x = MARGIN_IN
    rowMaxH = 0
End Sub

Private Function IndexPngFolder(ByVal folder As String) As Object
    Dim dict As Object
    Dim pattern As String
    Dim fn As String
    Dim key As String
    Dim tokenBlob As String
    Dim sizeBlob As String
    Dim fullPath As String
    Dim ix As Long
    Dim newIsJunk As Boolean
    Dim oldIsJunk As Boolean
    Dim newStamp As Double
    Dim oldStamp As Double

    mPhotoCount = 0

    folder = Trim$(folder)
    If folder = "" Then Exit Function
    If Not FolderExists(folder) Then
        AddWarning "Photo folder not found: " & folder
        Exit Function
    End If

    pattern = folder
    If Right$(pattern, 1) <> "\" Then pattern = pattern & "\"

    On Error Resume Next
    Set dict = CreateObject("Scripting.Dictionary")
    If Err.Number <> 0 Or dict Is Nothing Then
        Err.Clear
        On Error GoTo 0
        AddWarning "Could not create photo index (Scripting.Dictionary)."
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0

    On Error Resume Next
    fn = Dir$(pattern & "*.png")
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        AddWarning "Could not list PNGs in: " & folder
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0

    ReDim mPhotos(1 To 256)

    Do While fn <> ""
        BuildMatchData FileStem(fn), True, key, tokenBlob, sizeBlob
        If key <> "" Then
            fullPath = pattern & fn
            newIsJunk = PhotoNameIsJunk(fn)
            newStamp = PhotoFileStamp(fullPath)
            If dict.Exists(key) Then
                ix = CLng(dict(key))
                oldIsJunk = PhotoNameIsJunk(mPhotos(ix).FileName)
                oldStamp = mPhotos(ix).FileStamp
                If newIsJunk And Not oldIsJunk Then
                    ' Keep the clean file already indexed for this key.
                ElseIf (Not newIsJunk And oldIsJunk) Or (newIsJunk = oldIsJunk And newStamp > oldStamp) Then
                    AssignPhotoRec mPhotos(ix), fullPath, fn, key, tokenBlob, sizeBlob, newStamp
                    If Not newIsJunk And Not oldIsJunk Then
                        AddWarning "Duplicate PNG after normalize: " & fn
                    End If
                ElseIf Not newIsJunk And Not oldIsJunk Then
                    AddWarning "Duplicate PNG after normalize: " & fn
                End If
            Else
                mPhotoCount = mPhotoCount + 1
                If mPhotoCount > UBound(mPhotos) Then
                    ReDim Preserve mPhotos(1 To mPhotoCount + 255)
                End If
                AssignPhotoRec mPhotos(mPhotoCount), fullPath, fn, key, tokenBlob, sizeBlob, newStamp
                dict.Add key, mPhotoCount
            End If
        End If
        fn = Dir$
    Loop

    Set IndexPngFolder = dict
End Function

Private Function LookupPhoto(ByVal productName As String) As String
    Dim cleaned As String
    Dim parts() As String
    Dim i As Long
    Dim p As String
    Dim firstPath As String
    Dim otherPath As String

    If mPhotoIndex Is Nothing Then Exit Function
    cleaned = CleanMatchText(productName, False)
    If cleaned = "" Then Exit Function

    p = LookupOneProduct(cleaned)
    If InStr(cleaned, " ou ") = 0 Then
        LookupPhoto = p
        Exit Function
    End If
    If p <> "" Then
        LookupPhoto = p
        Exit Function
    End If

    parts = Split(cleaned, " ou ")
    firstPath = ""
    otherPath = ""
    For i = 0 To UBound(parts)
        p = LookupOneProduct(Trim$(parts(i)), 2)
        If p <> "" Then
            If firstPath = "" Then
                firstPath = p
            ElseIf StrComp(p, firstPath, vbTextCompare) <> 0 Then
                otherPath = p
            End If
        End If
    Next i

    If firstPath <> "" Then
        If otherPath <> "" Then
            AddWarning productName & ": OU matched two PNGs; using " & FileNameOnly(firstPath)
        End If
        LookupPhoto = firstPath
    End If
End Function

Private Function LookupOneProduct(ByVal cleanedName As String, Optional ByVal minRequired As Long = 1) As String
    Dim key As String
    Dim tokenBlob As String
    Dim sizeBlob As String

    If Trim$(cleanedName) = "" Then Exit Function
    BuildMatchData cleanedName, False, key, tokenBlob, sizeBlob
    If key = "" Then Exit Function
    If mPhotoIndex.Exists(key) Then
        LookupOneProduct = mPhotos(CLng(mPhotoIndex(key))).Path
        Exit Function
    End If
    If CountRequiredExcelTokens(tokenBlob) < minRequired Then Exit Function
    LookupOneProduct = LookupByContainment(tokenBlob, sizeBlob, cleanedName)
End Function

Private Function LookupByContainment(ByVal excelBlob As String, ByVal excelSize As String, ByVal productLabel As String) As String
    Dim i As Long
    Dim extra As Long
    Dim missingOpt As Long
    Dim klen As Long
    Dim stamp As Double
    Dim bestExtra As Long
    Dim bestMissing As Long
    Dim bestStamp As Double
    Dim bestLen As Long
    Dim bestPath As String
    Dim bestName As String
    Dim tied As Boolean
    Dim tieName As String
    Dim sizeMissName As String
    Dim better As Boolean
    Dim reqPads() As String
    Dim optPads() As String
    Dim reqCount As Long
    Dim optCount As Long
    Dim photoBlob As String
    Dim contained As Boolean
    Dim k As Long

    ' Classify the Excel tokens once; the loop below runs for every indexed photo.
    SplitExcelTokens excelBlob, reqPads, reqCount, optPads, optCount
    If reqCount = 0 Then Exit Function

    bestExtra = 2147483647
    bestMissing = 2147483647
    bestStamp = -1
    bestLen = 2147483647
    bestPath = ""
    bestName = ""
    tied = False
    tieName = ""
    sizeMissName = ""

    For i = 1 To mPhotoCount
        photoBlob = mPhotos(i).TokenBlob
        contained = True
        For k = 0 To reqCount - 1
            If InStr(photoBlob, reqPads(k)) = 0 Then
                contained = False
                Exit For
            End If
        Next k
        If contained Then
            If Not SizeSetsAgree(excelSize, mPhotos(i).SizeBlob) Then
                If sizeMissName = "" Then sizeMissName = mPhotos(i).FileName
            Else
                extra = CountExtraSignificant(excelBlob, mPhotos(i).SigBlob)
                missingOpt = 0
                For k = 0 To optCount - 1
                    If InStr(photoBlob, optPads(k)) = 0 Then missingOpt = missingOpt + 1
                Next k
                klen = Len(mPhotos(i).Key)
                stamp = mPhotos(i).FileStamp
                better = False
                If extra < bestExtra Then
                    better = True
                ElseIf extra = bestExtra And missingOpt < bestMissing Then
                    better = True
                ElseIf extra = bestExtra And missingOpt = bestMissing And stamp > bestStamp Then
                    better = True
                ElseIf extra = bestExtra And missingOpt = bestMissing And stamp = bestStamp And klen < bestLen Then
                    better = True
                End If
                If better Then
                    bestExtra = extra
                    bestMissing = missingOpt
                    bestStamp = stamp
                    bestLen = klen
                    bestPath = mPhotos(i).Path
                    bestName = mPhotos(i).FileName
                    tied = False
                    tieName = ""
                ElseIf extra = bestExtra And missingOpt = bestMissing And stamp = bestStamp And klen = bestLen Then
                    If StrComp(mPhotos(i).Path, bestPath, vbTextCompare) <> 0 Then
                        tied = True
                        tieName = mPhotos(i).FileName
                    End If
                End If
            End If
        End If
    Next i

    If tied Then
        AddWarning productLabel & ": PNG tie (" & bestName & " / " & tieName & ")."
        Exit Function
    End If
    If bestPath <> "" Then
        LookupByContainment = bestPath
        Exit Function
    End If
    If sizeMissName <> "" Then
        AddWarning productLabel & ": PNG size mismatch (" & sizeMissName & ")."
    End If
End Function

Private Sub BuildMatchData(ByVal raw As String, ByVal isPhoto As Boolean, ByRef key As String, ByRef tokenBlob As String, ByRef sizeBlob As String)
    Dim cleaned As String
    cleaned = CleanMatchText(raw, isPhoto)
    key = FoldUnitsKey(cleaned, tokenBlob, sizeBlob)
End Sub

Private Function CleanMatchText(ByVal s As String, ByVal isPhoto As Boolean) As String
    Dim i As Long
    Dim ch As String
    Dim acc As String
    Dim folded As String

    s = Trim$(s)
    If isPhoto Then s = StripLeadingDatePrefix(s)
    s = StripControlAndBom(s)
    s = LCase$(s)
    If Len(s) >= 4 Then
        If Right$(s, 4) = ".png" Then s = Left$(s, Len(s) - 4)
    End If
    If isPhoto Then s = StripPhotoJunk(s)
    s = Replace(s, "_", " ")
    s = Replace(s, "-", " ")
    s = Replace(s, "/", " ")

    acc = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "\", ":", "*", "?", """", "<", ">", "|"
            Case Else
                folded = FoldAccentChar(ch)
                acc = acc & folded
        End Select
    Next i

    CleanMatchText = NormalizeSpaces(acc)
End Function

Private Function StripControlAndBom(ByVal s As String) As String
    Dim i As Long
    Dim c As Long
    Dim acc As String
    Dim ch As String

    acc = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch)
        If c < 0 Then c = c + 65536
        If c <> 65279 And c >= 32 Then acc = acc & ch
    Next i
    StripControlAndBom = acc
End Function

' Strip a leading campaign date such as "16-1", "24-7-2026" (optionally followed by
' spaces / "-") from a photo stem. Returns s unchanged when there is no such prefix.
Private Function StripLeadingDatePrefix(ByVal s As String) As String
    Dim i As Long
    Dim n As Long

    s = Trim$(s)
    If s = "" Then Exit Function
    StripLeadingDatePrefix = s

    ' Day: 1-2 digits followed by "-".
    n = DigitRun(s, 1)
    If n < 1 Or n > 2 Then Exit Function
    i = 1 + n
    If Mid$(s, i, 1) <> "-" Then Exit Function
    i = i + 1

    ' Month: 1-2 digits.
    n = DigitRun(s, i)
    If n < 1 Or n > 2 Then Exit Function
    i = i + n

    ' Optional "-yyyy".
    If Mid$(s, i, 1) = "-" Then
        If DigitRun(s, i + 1) = 4 Then i = i + 5
    End If

    ' Optional spaces, one "-", spaces.
    i = SkipSpaces(s, i)
    If Mid$(s, i, 1) = "-" Then i = i + 1
    i = SkipSpaces(s, i)

    If i <= Len(s) Then StripLeadingDatePrefix = Mid$(s, i)
End Function

Private Function StripPhotoJunk(ByVal s As String) As String
    Dim p As Long
    Dim inner As String

    s = Trim$(s)
    s = Replace(s, "removebg-preview", " ")
    s = Replace(s, "removebg", " ")
    s = Replace(s, "preview", " ")
    ' Drop trailing "(1)", "(2)"... copy markers.
    Do
        s = Trim$(s)
        If Right$(s, 1) <> ")" Then Exit Do
        p = InStrRev(s, "(")
        If p <= 0 Then Exit Do
        inner = Mid$(s, p + 1, Len(s) - p - 1)
        If Not IsAllDigits(inner) Then Exit Do
        s = Trim$(Left$(s, p - 1))
    Loop
    StripPhotoJunk = NormalizeSpaces(s)
End Function

Private Function FoldAccentChar(ByVal ch As String) As String
    Dim c As Long
    c = AscW(ch)
    If c < 0 Then c = c + 65536
    Select Case c
        Case 192, 193, 194, 195, 196, 224, 225, 226, 227, 228
            FoldAccentChar = "a"
        Case 199, 231
            FoldAccentChar = "c"
        Case 200, 201, 202, 203, 232, 233, 234, 235
            FoldAccentChar = "e"
        Case 204, 205, 206, 207, 236, 237, 238, 239
            FoldAccentChar = "i"
        Case 209, 241
            FoldAccentChar = "n"
        Case 210, 211, 212, 213, 214, 242, 243, 244, 245, 246
            FoldAccentChar = "o"
        Case 217, 218, 219, 220, 249, 250, 251, 252
            FoldAccentChar = "u"
        Case 221, 253, 255
            FoldAccentChar = "y"
        Case Else
            FoldAccentChar = ch
    End Select
End Function

Private Function FoldUnitsKey(ByVal s As String, ByRef tokenBlob As String, ByRef sizeBlob As String) As String
    Dim parts() As String
    Dim i As Long
    Dim tok As String
    Dim nxt As String
    Dim merged As String
    Dim accKey As String
    Dim unitCode As String

    tokenBlob = " "
    sizeBlob = " "
    accKey = ""
    s = Trim$(s)
    If s = "" Then Exit Function
    parts = Split(s, " ")
    i = 0
    Do While i <= UBound(parts)
        tok = parts(i)
        If tok <> "" Then
            merged = ""
            If IsAllDigits(tok) And i < UBound(parts) Then
                nxt = parts(i + 1)
                unitCode = CanonicalUnit(nxt)
                If IsUnitWord(nxt) And unitCode <> "" Then
                    merged = tok & unitCode
                    i = i + 1
                End If
            End If
            If merged = "" Then merged = FoldUnitToken(tok)
            If merged <> "" Then
                If accKey <> "" Then accKey = accKey & " "
                accKey = accKey & merged
                tokenBlob = tokenBlob & merged & " "
                If IsSizeToken(merged) Then sizeBlob = sizeBlob & SizeNumberOf(merged) & " "
            End If
        End If
        i = i + 1
    Loop
    FoldUnitsKey = accKey
End Function

Private Function FoldUnitToken(ByVal tok As String) As String
    Dim n As Long
    Dim unitCode As String

    ' Bare unit words: g / l / ml are dropped, kg (and "quilo") is kept as "kg".
    unitCode = CanonicalUnit(tok)
    If unitCode = "g" Or unitCode = "l" Or unitCode = "ml" Then Exit Function
    If unitCode = "kg" Or tok = "quilo" Or tok = "quilos" Then
        FoldUnitToken = "kg"
        Exit Function
    End If
    If tok = "unidades" Or tok = "unidade" Or tok = "un" Then
        FoldUnitToken = "unidades"
        Exit Function
    End If

    ' "500gr" -> "500g"; plain numbers and unknown suffixes stay as they are.
    n = DigitRun(tok, 1)
    If n = 0 Or n = Len(tok) Then
        FoldUnitToken = tok
        Exit Function
    End If
    unitCode = CanonicalUnit(Mid$(tok, n + 1))
    If unitCode = "" Then
        FoldUnitToken = tok
    Else
        FoldUnitToken = Left$(tok, n) & unitCode
    End If
End Function

Private Function CanonicalUnit(ByVal u As String) As String
    u = LCase$(Trim$(u))
    If u = "ml" Then
        CanonicalUnit = "ml"
    ElseIf u = "l" Or u = "lt" Or u = "litro" Or u = "litros" Then
        CanonicalUnit = "l"
    ElseIf u = "kg" Or u = "kgs" Then
        CanonicalUnit = "kg"
    ElseIf u = "g" Or u = "gr" Or u = "gramas" Or u = "grama" Then
        CanonicalUnit = "g"
    End If
End Function

Private Function IsUnitWord(ByVal tok As String) As Boolean
    IsUnitWord = (CanonicalUnit(tok) <> "")
End Function

' Number of consecutive ASCII digits in s starting at position i (0 when i is past the end).
Private Function DigitRun(ByVal s As String, ByVal i As Long) As Long
    Dim ch As String
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch < "0" Or ch > "9" Then Exit Do
        DigitRun = DigitRun + 1
        i = i + 1
    Loop
End Function

' First position at or after i that is not a space (Len(s) + 1 when none).
Private Function SkipSpaces(ByVal s As String, ByVal i As Long) As Long
    Do While i <= Len(s)
        If Mid$(s, i, 1) <> " " Then Exit Do
        i = i + 1
    Loop
    SkipSpaces = i
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    If s = "" Then Exit Function
    IsAllDigits = (DigitRun(s, 1) = Len(s))
End Function

' "500g", "2kg", "1l", "350ml" (already folded by FoldUnitToken).
Private Function IsSizeToken(ByVal tok As String) As Boolean
    Dim n As Long
    Dim unitPart As String
    n = DigitRun(tok, 1)
    If n = 0 Or n = Len(tok) Then Exit Function
    unitPart = Mid$(tok, n + 1)
    IsSizeToken = (unitPart = "g" Or unitPart = "kg" Or unitPart = "l" Or unitPart = "ml")
End Function

Private Function SizeNumberOf(ByVal tok As String) As String
    SizeNumberOf = Left$(tok, DigitRun(tok, 1))
End Function

' Split an Excel token blob into padded (" tok ") required and optional tokens, keeping order and duplicates.
Private Sub SplitExcelTokens(ByVal excelBlob As String, ByRef reqPads() As String, ByRef reqCount As Long, ByRef optPads() As String, ByRef optCount As Long)
    Dim parts() As String
    Dim i As Long
    Dim tok As String

    reqCount = 0
    optCount = 0
    excelBlob = Trim$(excelBlob)
    If excelBlob = "" Then Exit Sub
    parts = Split(excelBlob, " ")
    ReDim reqPads(0 To UBound(parts))
    ReDim optPads(0 To UBound(parts))
    For i = 0 To UBound(parts)
        tok = parts(i)
        If IsRequiredExcelToken(tok) Then
            reqPads(reqCount) = " " & tok & " "
            reqCount = reqCount + 1
        ElseIf IsOptionalExcelToken(tok) Then
            optPads(optCount) = " " & tok & " "
            optCount = optCount + 1
        End If
    Next i
End Sub

Private Function SizeSetsAgree(ByVal excelSize As String, ByVal photoSize As String) As Boolean
    Dim parts() As String
    Dim i As Long
    Dim n As String

    excelSize = Trim$(excelSize)
    photoSize = Trim$(photoSize)
    If excelSize = "" Then
        SizeSetsAgree = True
        Exit Function
    End If
    If photoSize = "" Then Exit Function

    parts = Split(excelSize, " ")
    For i = 0 To UBound(parts)
        n = parts(i)
        If n <> "" Then
            If InStr(" " & photoSize & " ", " " & n & " ") = 0 Then Exit Function
        End If
    Next i
    parts = Split(photoSize, " ")
    For i = 0 To UBound(parts)
        n = parts(i)
        If n <> "" Then
            If InStr(" " & excelSize & " ", " " & n & " ") = 0 Then Exit Function
        End If
    Next i
    SizeSetsAgree = True
End Function

' Photo tokens that count as "extra" when absent from the Excel name (not stopword / promo / optional).
' Built once per photo at index time; keeps order and duplicates. Returns " a b " or " ".
Private Function PhotoSignificantBlob(ByVal tokenBlob As String) As String
    Dim parts() As String
    Dim i As Long
    Dim tok As String
    Dim acc As String

    acc = " "
    tokenBlob = Trim$(tokenBlob)
    If tokenBlob <> "" Then
        parts = Split(tokenBlob, " ")
        For i = 0 To UBound(parts)
            tok = parts(i)
            If tok <> "" Then
                If Not IsStopword(tok) And Not IsPromoToken(tok) And Not IsOptionalExcelToken(tok) Then
                    acc = acc & tok & " "
                End If
            End If
        Next i
    End If
    PhotoSignificantBlob = acc
End Function

' Count significant photo tokens (see PhotoSignificantBlob) missing from the Excel blob.
Private Function CountExtraSignificant(ByVal excelBlob As String, ByVal sigBlob As String) As Long
    Dim parts() As String
    Dim i As Long
    Dim n As Long

    sigBlob = Trim$(sigBlob)
    If sigBlob = "" Then Exit Function
    parts = Split(sigBlob, " ")
    For i = 0 To UBound(parts)
        If InStr(excelBlob, " " & parts(i) & " ") = 0 Then n = n + 1
    Next i
    CountExtraSignificant = n
End Function

Private Function IsRequiredExcelToken(ByVal tok As String) As Boolean
    If Len(tok) < 3 Then Exit Function
    If IsStopword(tok) Then Exit Function
    If IsOptionalExcelToken(tok) Then Exit Function
    IsRequiredExcelToken = True
End Function

Private Function IsOptionalExcelToken(ByVal tok As String) As Boolean
    If tok = "kg" Or tok = "unidades" Then
        IsOptionalExcelToken = True
    ElseIf tok = "peca" Or tok = "pedaco" Or tok = "fatiado" Or tok = "fatiada" Then
        IsOptionalExcelToken = True
    ElseIf tok = "inteiro" Or tok = "inteira" Then
        IsOptionalExcelToken = True
    End If
End Function

Private Function CountRequiredExcelTokens(ByVal excelBlob As String) As Long
    Dim parts() As String
    Dim i As Long
    Dim n As Long
    excelBlob = Trim$(excelBlob)
    If excelBlob = "" Then Exit Function
    parts = Split(excelBlob, " ")
    For i = 0 To UBound(parts)
        If IsRequiredExcelToken(parts(i)) Then n = n + 1
    Next i
    CountRequiredExcelTokens = n
End Function

Private Function IsStopword(ByVal tok As String) As Boolean
    If tok = "de" Or tok = "da" Or tok = "do" Or tok = "das" Or tok = "dos" Then
        IsStopword = True
    ElseIf tok = "com" Or tok = "para" Then
        IsStopword = True
    End If
End Function

Private Function IsPromoToken(ByVal tok As String) As Boolean
    Dim pre As String
    If Len(tok) < 3 Then Exit Function
    pre = Left$(tok, 2)
    If pre = "lv" Or pre = "pg" Then
        IsPromoToken = IsAllDigits(Mid$(tok, 3))
    End If
End Function

Private Function PhotoNameIsJunk(ByVal fn As String) As Boolean
    Dim stem As String
    stem = LCase$(FileStem(fn))
    If InStr(stem, "removebg") > 0 Then
        PhotoNameIsJunk = True
    ElseIf InStr(stem, "preview") > 0 Then
        PhotoNameIsJunk = True
    ElseIf InStr(stem, "(") > 0 Then
        PhotoNameIsJunk = True
    End If
End Function

Private Sub AssignPhotoRec(ByRef rec As PhotoRec, ByVal fullPath As String, ByVal fn As String, ByVal key As String, ByVal tokenBlob As String, ByVal sizeBlob As String, ByVal stamp As Double)
    rec.Path = fullPath
    rec.FileName = fn
    rec.Key = key
    rec.TokenBlob = tokenBlob
    rec.SigBlob = PhotoSignificantBlob(tokenBlob)
    rec.SizeBlob = sizeBlob
    rec.FileStamp = stamp
End Sub

Private Function PhotoFileStamp(ByVal path As String) As Double
    Dim d As Date
    Dim errNum As Long
    If path = "" Then Exit Function
    On Error Resume Next
    d = FileDateTime(path)
    errNum = Err.Number
    Err.Clear
    On Error GoTo 0
    If errNum <> 0 Then Exit Function
    PhotoFileStamp = CDbl(d)
End Function

Private Function PlaceProductPhoto(destDoc As Document, ByVal photoPath As String, ByVal blockLeft As Double, ByVal rowTop As Double, ByVal blockW As Double) As Shape
    Dim shp As Shape
    Dim w As Double
    Dim h As Double
    Dim longest As Double
    Dim cx As Double
    Dim slotBottom As Double
    Dim errNum As Long

    ' destDoc is already active with inch units (FillDocument / StartNewPage).
    On Error Resume Next
    destDoc.ActiveLayer.Import photoPath
    errNum = Err.Number
    If errNum = 0 Then Set shp = destDoc.ActiveShape
    If errNum <> 0 Then Set shp = Nothing
    Err.Clear
    On Error GoTo 0

    If shp Is Nothing Then Exit Function

    w = shp.SizeWidth
    h = shp.SizeHeight
    If w > h Then
        longest = w
    Else
        longest = h
    End If
    If longest <= 0 Then Exit Function
    shp.SizeWidth = w * PHOTO_MAX_IN / longest
    shp.SizeHeight = h * PHOTO_MAX_IN / longest

    slotBottom = rowTop - PHOTO_MAX_IN
    cx = blockLeft + blockW / 2#
    NudgeShape shp, cx - ((ShapeLeft(shp) + ShapeRight(shp)) / 2#), slotBottom - ShapeBottom(shp)
    Set PlaceProductPhoto = shp
End Function

Private Function GroupPhotoAndTag(tag As Shape, photo As Shape) As Shape
    Dim grouped As Shape
    Dim errNum As Long
    Dim pair As Collection

    If photo Is Nothing Then
        Set GroupPhotoAndTag = tag
        Exit Function
    End If
    If tag Is Nothing Then
        Set GroupPhotoAndTag = photo
        Exit Function
    End If

    Set pair = New Collection
    pair.Add tag
    pair.Add photo
    Set grouped = GroupViaRange(pair)
    If Not grouped Is Nothing Then
        Set GroupPhotoAndTag = grouped
        Exit Function
    End If

    ' Fallback: selection-based grouping (previous behavior).
    On Error Resume Next
    tag.CreateSelection
    photo.AddToSelection
    Set grouped = ActiveSelection.Group
    errNum = Err.Number
    Err.Clear
    On Error GoTo 0

    If errNum <> 0 Or grouped Is Nothing Then
        Set GroupPhotoAndTag = tag
    Else
        Set GroupPhotoAndTag = grouped
    End If
End Function

Private Function FolderExists(ByVal path As String) As Boolean
    Dim p As String
    p = Trim$(path)
    If p = "" Then Exit Function
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    On Error Resume Next
    FolderExists = ((GetAttr(p) And vbDirectory) = vbDirectory)
    If Err.Number <> 0 Then FolderExists = False
    Err.Clear
    On Error GoTo 0
End Function

' Map a local millimetre X from the tags.cdr bar path onto the destination bar box (inches).
Private Function MapBarX(ByVal localXmm As Double, ByVal barLeft As Double, ByVal barW As Double) As Double
    MapBarX = barLeft + (localXmm - BAR_LOCAL_L_MM) / BAR_LOCAL_W_MM * barW
End Function

' Map a local millimetre Y from the tags.cdr bar path onto the destination bar box (inches).
Private Function MapBarY(ByVal localYmm As Double, ByVal barBottom As Double) As Double
    MapBarY = barBottom + (localYmm - BAR_LOCAL_B_MM) / BAR_LOCAL_H_MM * BAR_H_IN
End Function

' Closed curve from the tags.cdr master path: rounded body + left pointer. Height is BAR_H_IN; width follows digit count.
Private Function DrawPriceBar(lyr As Layer, destDoc As Document, ByVal barLeft As Double, ByVal barBottom As Double, ByVal barW As Double) As Shape
    Dim crv As Curve
    Dim sp As SubPath
    Dim bar As Shape

    On Error Resume Next
    Set crv = Application.CreateCurve(destDoc)
    If crv Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If

    Set sp = crv.CreateSubPath(MapBarX(13.2029, barLeft, barW), MapBarY(9.5468, barBottom))
    If sp Is Nothing Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If

    sp.AppendLineSegment MapBarX(-11.3786, barLeft, barW), MapBarY(9.5468, barBottom)
    sp.AppendCurveSegment2 MapBarX(-12.7351, barLeft, barW), MapBarY(8.5248, barBottom), MapBarX(-12.1245, barLeft, barW), MapBarY(9.5468, barBottom), MapBarX(-12.7351, barLeft, barW), MapBarY(9.0864, barBottom)
    sp.AppendLineSegment MapBarX(-12.7351, barLeft, barW), MapBarY(4.8358, barBottom)
    sp.AppendLineSegment MapBarX(-14.1633, barLeft, barW), MapBarY(3.7603, barBottom)
    sp.AppendCurveSegment2 MapBarX(-14.1633, barLeft, barW), MapBarY(2.3157, barBottom), MapBarX(-14.6916, barLeft, barW), MapBarY(3.3634, barBottom), MapBarX(-14.6916, barLeft, barW), MapBarY(2.7125, barBottom)
    sp.AppendLineSegment MapBarX(-12.7351, barLeft, barW), MapBarY(1.2422, barBottom)
    sp.AppendLineSegment MapBarX(-12.7351, barLeft, barW), MapBarY(-2.4468, barBottom)
    sp.AppendCurveSegment2 MapBarX(-11.3786, barLeft, barW), MapBarY(-3.4688, barBottom), MapBarX(-12.7351, barLeft, barW), MapBarY(-3.0084, barBottom), MapBarX(-12.1245, barLeft, barW), MapBarY(-3.4688, barBottom)
    sp.AppendLineSegment MapBarX(13.2029, barLeft, barW), MapBarY(-3.4687, barBottom)
    sp.AppendCurveSegment2 MapBarX(14.5594, barLeft, barW), MapBarY(-2.4467, barBottom), MapBarX(13.9488, barLeft, barW), MapBarY(-3.4687, barBottom), MapBarX(14.5594, barLeft, barW), MapBarY(-3.0083, barBottom)
    sp.AppendLineSegment MapBarX(14.5594, barLeft, barW), MapBarY(8.5269, barBottom)
    sp.AppendCurveSegment2 MapBarX(13.2029, barLeft, barW), MapBarY(9.5489, barBottom), MapBarX(14.5594, barLeft, barW), MapBarY(9.0885, barBottom), MapBarX(13.9488, barLeft, barW), MapBarY(9.5489, barBottom)
    sp.Closed = True

    Set bar = lyr.CreateCurve(crv)
    If Err.Number <> 0 Then Set bar = Nothing
    Err.Clear
    On Error GoTo 0

    If bar Is Nothing Then Exit Function
    ApplyCmyk bar, 0, 100, 100, 0
    NoOutline bar
    Set DrawPriceBar = bar
End Function

Private Function DrawShelfTag(destDoc As Document, ByVal x As Double, ByVal y As Double, ByVal intText As String, ByVal centsText As String, ByVal line1 As String, ByVal line2 As String, ByVal line3 As String) As Shape
    Dim lyr As Layer
    Dim parts As Collection
    Dim barW As Double
    Dim barLeft As Double
    Dim barBottom As Double
    Dim barTop As Double
    Dim bar As Shape
    Dim price As Shape
    Dim cents As Shape
    Dim desc As Shape
    Dim descLeft As Double
    Dim descCenter As Double
    Dim envLeft As Double
    Dim priceLeft As Double
    Dim i As Long
    Dim txt As String
    Dim lineBottom As Double

    ' destDoc is already active with inch units (FillDocument / StartNewPage).
    Set lyr = destDoc.ActiveLayer
    Set parts = New Collection

    barW = BarWidthIn(Len(intText))
    envLeft = TagEnvelopeLeftIn(barW)
    barLeft = x - envLeft
    descLeft = barLeft + (barW - DESC_W_IN) / 2#
    descCenter = barLeft + barW / 2#

    barBottom = y + DESC_H_IN + GAP_BAR_DESC_IN
    barTop = barBottom + BAR_H_IN

    Set bar = DrawPriceBar(lyr, destDoc, barLeft, barBottom, barW)
    If bar Is Nothing Then Exit Function
    parts.Add bar

    priceLeft = MapBarX(BAR_LOCAL_WALL_L_MM, barLeft, barW) + PRICE_LEFT_PAD_IN
    Set price = lyr.CreateArtisticText(priceLeft, barBottom, intText)
    StyleText price, FONT_NAME, PRICE_PT, True, cdrLeftAlignment
    ApplyCmykFillText price, 0, 0, 0, 0
    NoOutline price
    NudgeShape price, priceLeft - ShapeLeft(price), ((barTop + barBottom) / 2#) - ((ShapeTop(price) + ShapeBottom(price)) / 2#)
    parts.Add price

    Set cents = lyr.CreateArtisticText(barLeft, barBottom, "," & centsText)
    StyleText cents, FONT_NAME, CENTS_PT, True, cdrRightAlignment
    ApplyCmykFillText cents, 0, 0, 0, 0
    NoOutline cents
    NudgeShape cents, (barLeft + barW - CENTS_INSET_IN) - ShapeRight(cents), (barTop - CENTS_INSET_IN) - ShapeTop(cents)
    parts.Add cents

    For i = 1 To 3
        If i = 1 Then
            txt = line1
            lineBottom = y + LINE_H_IN + LINE_GAP_23_IN + LINE_H_IN + LINE_GAP_12_IN
        ElseIf i = 2 Then
            txt = line2
            lineBottom = y + LINE_H_IN + LINE_GAP_23_IN
        Else
            txt = line3
            lineBottom = y
        End If
        If txt <> "" Then
            Set desc = PlaceDescriptionLine(lyr, txt, descLeft, lineBottom, descCenter)
            If Not desc Is Nothing Then parts.Add desc
        End If
    Next i

    Set DrawShelfTag = GroupParts(parts)
End Function

' Place a description line on a shared baseline: lock Y with "H" (no extra extents),
' then restore the real string and center horizontally only.
Private Function PlaceDescriptionLine(lyr As Layer, ByVal txt As String, ByVal xHint As Double, ByVal lineBottom As Double, ByVal descCenter As Double) As Shape
    Dim desc As Shape

    Set desc = lyr.CreateArtisticText(xHint, lineBottom, "H")
    If desc Is Nothing Then Exit Function
    StyleText desc, FONT_NAME, DESC_PT, True, cdrCenterAlignment
    ApplyCmykFillText desc, 0, 0, 0, 100
    NoOutline desc
    NudgeShape desc, 0, lineBottom - ShapeBottom(desc)

    On Error Resume Next
    desc.Text.Story = txt
    If Err.Number <> 0 Then
        Err.Clear
        desc.Text.Story.Text = txt
    End If
    Err.Clear
    On Error GoTo 0

    NudgeShape desc, descCenter - ((ShapeLeft(desc) + ShapeRight(desc)) / 2#), 0
    Set PlaceDescriptionLine = desc
End Function

Private Function ShapeLeft(shp As Shape) As Double
    On Error Resume Next
    ShapeLeft = shp.LeftX
    Err.Clear
    On Error GoTo 0
End Function

Private Function ShapeRight(shp As Shape) As Double
    On Error Resume Next
    ShapeRight = shp.RightX
    Err.Clear
    On Error GoTo 0
End Function

Private Function ShapeTop(shp As Shape) As Double
    On Error Resume Next
    ShapeTop = shp.TopY
    Err.Clear
    On Error GoTo 0
End Function

Private Function ShapeBottom(shp As Shape) As Double
    On Error Resume Next
    ShapeBottom = shp.BottomY
    Err.Clear
    On Error GoTo 0
End Function

Private Sub NudgeShape(shp As Shape, ByVal dx As Double, ByVal dy As Double)
    On Error Resume Next
    shp.Move dx, dy
    Err.Clear
    On Error GoTo 0
End Sub

' Group shapes through a ShapeRange (no selection churn). Returns Nothing when the
' ShapeRange route is not available or fails, so callers can fall back to the selection.
Private Function GroupViaRange(parts As Collection) As Shape
    Dim sr As ShapeRange
    Dim grouped As Shape
    Dim i As Long

    If Not USE_SHAPERANGE_GROUP Then Exit Function
    On Error Resume Next
    Set sr = Application.CreateShapeRange
    If Err.Number = 0 And Not sr Is Nothing Then
        For i = 1 To parts.Count
            sr.Add parts(i)
        Next i
        If Err.Number = 0 Then Set grouped = sr.Group
    End If
    If Err.Number <> 0 Then Set grouped = Nothing
    Err.Clear
    On Error GoTo 0
    Set GroupViaRange = grouped
End Function

Private Function GroupParts(parts As Collection) As Shape
    Dim i As Long
    Dim grouped As Shape
    If parts.Count = 0 Then Exit Function
    If parts.Count = 1 Then
        Set GroupParts = parts(1)
        Exit Function
    End If
    Set grouped = GroupViaRange(parts)
    If Not grouped Is Nothing Then
        Set GroupParts = grouped
        Exit Function
    End If

    ' Fallback: selection-based grouping (previous behavior).
    parts(1).CreateSelection
    For i = 2 To parts.Count
        parts(i).AddToSelection
    Next i
    Set GroupParts = ActiveSelection.Group
End Function

Private Sub ApplyCmyk(shp As Shape, ByVal cyan As Long, ByVal magenta As Long, ByVal yellow As Long, ByVal black As Long)
    On Error Resume Next
    shp.Fill.ApplyUniformFill MakeCmyk(cyan, magenta, yellow, black)
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub ApplyCmykFillText(shp As Shape, ByVal cyan As Long, ByVal magenta As Long, ByVal yellow As Long, ByVal black As Long)
    Dim col As Color
    Set col = MakeCmyk(cyan, magenta, yellow, black)
    On Error Resume Next
    shp.Text.Story.Fill.ApplyUniformFill col
    If Err.Number <> 0 Then
        Err.Clear
        shp.Fill.ApplyUniformFill col
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Function MakeCmyk(ByVal cyan As Long, ByVal magenta As Long, ByVal yellow As Long, ByVal black As Long) As Color
    Dim col As New Color
    col.CMYKAssign cyan, magenta, yellow, black
    Set MakeCmyk = col
End Function

Private Sub StyleText(shp As Shape, ByVal fontName As String, ByVal fontSize As Double, ByVal makeBold As Boolean, Optional ByVal align As Long = 0)
    On Error Resume Next
    shp.Text.Story.Font = fontName
    shp.Text.Story.Size = fontSize
    shp.Text.Story.Bold = makeBold
    shp.Text.Story.Alignment = align
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub NoOutline(shp As Shape)
    On Error Resume Next
    shp.Outline.SetNoOutline
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub PlaceSeparator(doc As Document, ByVal dept As String, ByVal x As Double, ByVal rowTop As Double)
    Dim t As Shape
    Set t = doc.ActiveLayer.CreateArtisticText(x, rowTop - 0.28, "[ " & dept & " ]")
    On Error Resume Next
    t.Text.Story.Font = "Arial"
    t.Text.Story.Size = 14
    t.Text.Story.Bold = True
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub AddLetterPage(doc As Document)
    doc.AddPages 1
    doc.Pages(doc.Pages.Count).Activate
    doc.Unit = cdrInch
    doc.ActivePage.SetSize PAGE_W_IN, PAGE_H_IN
End Sub

Private Function FindOnPage(pg As Page, ByVal shapeName As String) As Shape
    Dim s As Shape
    For Each s In pg.Shapes
        Set FindOnPage = FindNamedIn(s, shapeName)
        If Not FindOnPage Is Nothing Then Exit Function
    Next s
End Function

Private Function FindNamedIn(root As Shape, ByVal shapeName As String) As Shape
    Dim s As Shape
    If StrComp(root.Name, shapeName, vbTextCompare) = 0 Then
        Set FindNamedIn = root
        Exit Function
    End If
    On Error Resume Next
    If root.Shapes.Count > 0 Then
        For Each s In root.Shapes
            Set FindNamedIn = FindNamedIn(s, shapeName)
            If Not FindNamedIn Is Nothing Then
                Err.Clear
                On Error GoTo 0
                Exit Function
            End If
        Next s
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Sub CollectChildNames(root As Shape, ByVal prefix As String, ByRef acc As String)
    Dim s As Shape
    On Error Resume Next
    If root.Shapes.Count = 0 Then
        Err.Clear
        Exit Sub
    End If
    For Each s In root.Shapes
        acc = acc & prefix & s.Name & vbCrLf
        CollectChildNames s, prefix & "  ", acc
    Next s
    Err.Clear
End Sub

Private Sub SplitPrice(ByVal price As Double, ByRef intText As String, ByRef centsText As String, ByRef digits As Long)
    Dim centsTotal As Long
    Dim intPart As Long
    Dim centsPart As Long
    If price < 0 Then price = 0
    centsTotal = Int(price * 100# + 0.5)
    intPart = centsTotal \ 100
    centsPart = centsTotal Mod 100
    intText = CStr(intPart)
    centsText = Right$("0" & CStr(centsPart), 2)
    digits = Len(intText)
End Sub

Private Sub SplitDescription(ByVal productName As String, ByRef line1 As String, ByRef line2 As String, ByRef line3 As String)
    Dim words() As String
    Dim n As Long
    Dim maxLen As Long

    line1 = ""
    line2 = ""
    line3 = ""
    productName = NormalizeSpaces(productName)
    If productName = "" Then Exit Sub

    words = Split(productName, " ")
    n = UBound(words) - LBound(words) + 1
    If n = 1 Then
        line1 = words(LBound(words))
        Exit Sub
    End If

    For maxLen = WRAP_MIN To WRAP_MAX
        If BestTwoLines(words, maxLen, line1, line2, line3) Then Exit Sub
    Next maxLen

    For maxLen = WRAP_MIN To WRAP_MAX
        If BestThreeLines(words, maxLen, line1, line2, line3) Then Exit Sub
    Next maxLen

    If BestThreeLines(words, 1000, line1, line2, line3) Then Exit Sub
    BestTwoLines words, 1000, line1, line2, line3
End Sub

Private Function BestTwoLines(words() As String, ByVal maxLen As Long, ByRef line1 As String, ByRef line2 As String, ByRef line3 As String) As Boolean
    Dim i As Long
    Dim lo As Long
    Dim hi As Long
    Dim a As String
    Dim b As String
    Dim bestDiff As Long
    Dim diff As Long
    Dim bestI As Long

    lo = LBound(words)
    hi = UBound(words)
    bestDiff = 1000000
    bestI = -1

    For i = lo To hi - 1
        a = JoinWords(words, lo, i)
        b = JoinWords(words, i + 1, hi)
        If Len(a) <= maxLen And Len(b) <= maxLen And Len(a) > 0 And Len(b) > 0 Then
            diff = Abs(Len(a) - Len(b))
            If diff < bestDiff Then
                bestDiff = diff
                bestI = i
            End If
        End If
    Next i

    If bestI >= 0 Then
        line1 = JoinWords(words, lo, bestI)
        line2 = JoinWords(words, bestI + 1, hi)
        line3 = ""
        BestTwoLines = True
    End If
End Function

Private Function BestThreeLines(words() As String, ByVal maxLen As Long, ByRef line1 As String, ByRef line2 As String, ByRef line3 As String) As Boolean
    Dim i As Long
    Dim j As Long
    Dim lo As Long
    Dim hi As Long
    Dim a As String
    Dim b As String
    Dim c As String
    Dim score As Long
    Dim bestScore As Long
    Dim bestI As Long
    Dim bestJ As Long

    lo = LBound(words)
    hi = UBound(words)
    If hi - lo < 2 Then Exit Function

    bestScore = 1000000
    bestI = -1

    For i = lo To hi - 2
        For j = i + 1 To hi - 1
            a = JoinWords(words, lo, i)
            b = JoinWords(words, i + 1, j)
            c = JoinWords(words, j + 1, hi)
            If Len(a) <= maxLen And Len(b) <= maxLen And Len(c) <= maxLen Then
                If Len(a) > 0 And Len(b) > 0 And Len(c) > 0 Then
                    score = Abs(Len(a) - Len(b)) + Abs(Len(b) - Len(c)) + Abs(Len(a) - Len(c))
                    If score < bestScore Then
                        bestScore = score
                        bestI = i
                        bestJ = j
                    End If
                End If
            End If
        Next j
    Next i

    If bestI >= 0 Then
        line1 = JoinWords(words, lo, bestI)
        line2 = JoinWords(words, bestI + 1, bestJ)
        line3 = JoinWords(words, bestJ + 1, hi)
        BestThreeLines = True
    End If
End Function

Private Function JoinWords(words() As String, ByVal i0 As Long, ByVal i1 As Long) As String
    Dim i As Long
    Dim acc As String
    For i = i0 To i1
        If acc <> "" Then acc = acc & " "
        acc = acc & words(i)
    Next i
    JoinWords = acc
End Function

Private Function NormalizeSpaces(ByVal s As String) As String
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizeSpaces = s
End Function

Private Function FolderOf(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "\")
    If p = 0 Then
        FolderOf = ""
    Else
        FolderOf = Left$(path, p)
    End If
End Function

Private Function FileStem(ByVal path As String) As String
    Dim baseName As String
    Dim p As Long
    baseName = FileNameOnly(path)
    p = InStrRev(baseName, ".")
    If p = 0 Then
        FileStem = baseName
    Else
        FileStem = Left$(baseName, p - 1)
    End If
End Function

Private Function FileNameOnly(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "\")
    If p = 0 Then
        FileNameOnly = path
    Else
        FileNameOnly = Mid$(path, p + 1)
    End If
End Function

Private Sub AddWarning(ByVal msg As String)
    If mWarnings Is Nothing Then Set mWarnings = New Collection
    mWarnings.Add msg
End Sub

' Save over path, but keep the previous file as path.bak until SaveAs succeeds.
' On failure the old file is put back and the original error is raised.
Private Sub SaveCdr(doc As Document, ByVal path As String)
    Dim bakPath As String
    Dim errNum As Long
    Dim errDesc As String
    Dim errSrc As String

    bakPath = path & ".bak"
    On Error Resume Next
    If Dir$(bakPath) <> "" Then Kill bakPath
    Err.Clear
    If Dir$(path) <> "" Then Name path As bakPath
    If Err.Number <> 0 Then
        ' Could not move it aside (e.g. locked): fall back to the old delete-then-save behavior.
        Err.Clear
        Kill path
    End If
    Err.Clear

    doc.SaveAs path
    errNum = Err.Number
    errDesc = Err.Description
    errSrc = Err.Source
    Err.Clear

    If errNum = 0 Then
        If Dir$(bakPath) <> "" Then Kill bakPath
    ElseIf Dir$(bakPath) <> "" And Dir$(path) = "" Then
        Name bakPath As path
    End If
    Err.Clear
    On Error GoTo 0

    If errNum <> 0 Then Err.Raise errNum, errSrc, errDesc
End Sub

Private Function BuildSummary(ByVal frenteCount As Long, ByVal versoCount As Long, ByVal skippedDigits As Long, ByVal destFolder As String, ByVal stem As String) As String
    Dim s As String
    Dim i As Long
    Dim nWarn As Long
    s = CStr(frenteCount + versoCount) & " tags, 2 files" & vbCrLf
    s = s & "Frente: " & CStr(frenteCount) & vbCrLf
    s = s & "Verso: " & CStr(versoCount) & vbCrLf
    If skippedDigits > 0 Then
        s = s & "Skipped (4+ digits or missing variant): " & CStr(skippedDigits) & vbCrLf
    End If
    If Trim$(PHOTO_FOLDER) <> "" Then
        s = s & "Photos: " & CStr(mPhotosPlaced) & " placed, " & CStr(mPhotosMissed) & " missed" & vbCrLf
    End If
    s = s & vbCrLf & destFolder & stem & "-frente.cdr" & vbCrLf
    s = s & destFolder & stem & "-verso.cdr"
    If Not mWarnings Is Nothing Then nWarn = mWarnings.Count
    If nWarn > 0 Then
        s = s & vbCrLf & vbCrLf & "Warnings:"
        For i = 1 To nWarn
            If i > 8 Then
                s = s & vbCrLf & "..."
                Exit For
            End If
            s = s & vbCrLf & mWarnings(i)
        Next i
    End If
    BuildSummary = s
End Function
