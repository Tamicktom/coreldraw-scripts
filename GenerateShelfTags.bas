Attribute VB_Name = "GenerateShelfTags"
Option Explicit

' Generate supermarket shelf tags from a weekly Excel list.
' Draws tags (red price bar + description lines) into two new documents (frente / verso).
' Geometry and type sizes follow tags.cdr (see tags-cdr-analysis.md). Document units are inches.

Private Const MARGIN_IN As Double = 0.4
Private Const TAG_GAP_IN As Double = 0.25
Private Const SEP_GAP_IN As Double = 0.15
Private Const PAGE_W_IN As Double = 8.5
Private Const PAGE_H_IN As Double = 11#
Private Const WRAP_MIN As Long = 12
Private Const WRAP_MAX As Long = 16
Private Const PROMO_LEN As Long = 40

' Tag envelope: 23.45 mm tall (bar +10% vs tags.cdr). Width is max(bar, description).
Private Const TAG_H_IN As Double = 0.922677165354331     ' 23.45 mm
Private Const PAD_TOP_IN As Double = 0.0366141732283465  ' 0.93 mm above bar
Private Const BAR_H_IN As Double = 0.483307086614173     ' 12.28 mm (+10%)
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

Private mWarnings As Collection
Private mMissingChildLogged As Boolean
Private mStep As String
Private mPhotoIndex As Object
Private mPhotosPlaced As Long
Private mPhotosMissed As Long

Public Sub GenerateShelfTags()
    Dim xlsxPath As String
    Dim products As Collection
    Dim destFolder As String
    Dim stem As String
    Dim optPrev As Boolean
    Dim frenteCount As Long
    Dim versoCount As Long
    Dim skippedDigits As Long
    Dim destFrente As Document
    Dim destVerso As Document

    Set mWarnings = New Collection
    mMissingChildLogged = False
    mStep = "start"
    Set mPhotoIndex = Nothing
    mPhotosPlaced = 0
    mPhotosMissed = 0

    On Error GoTo Fail

    mStep = "pick workbook"
    xlsxPath = PickExcelFile()
    If xlsxPath = "" Then Exit Sub

    mStep = "read workbook"
    Set products = ReadProductsFromXlsx(xlsxPath)

    If products.Count = 0 Then
        MsgBox "No product rows found in the workbook.", vbExclamation, "Shelf tags"
        Exit Sub
    End If

    destFolder = FolderOf(xlsxPath)
    stem = FileStem(xlsxPath)

    mStep = "index photos"
    If Trim$(PHOTO_FOLDER) <> "" Then Set mPhotoIndex = IndexPngFolder(PHOTO_FOLDER)

    mStep = "optimization"
    optPrev = Application.Optimization
    Application.Optimization = False

    mStep = "create frente document"
    Set destFrente = NewLetterDocument()
    mStep = "fill frente"
    skippedDigits = skippedDigits + FillDocument(destFrente, products, "FRENTE", frenteCount)
    mStep = "save frente"
    SaveCdr destFrente, destFolder & stem & "-frente.cdr"

    mStep = "create verso document"
    Set destVerso = NewLetterDocument()
    mStep = "fill verso"
    skippedDigits = skippedDigits + FillDocument(destVerso, products, "VERSO", versoCount)
    mStep = "save verso"
    SaveCdr destVerso, destFolder & stem & "-verso.cdr"

    Application.Optimization = optPrev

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
    Application.Optimization = False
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
    Dim strings As Collection
    Dim sheetPath As String
    Dim sheetXml As Object
    Dim rowNodes As Object
    Dim rowNode As Object
    Dim list As Collection
    Dim colA As String
    Dim colB As String
    Dim colC As String
    Dim bText As String
    Dim price As Double
    Dim dept As String
    Dim side As String
    Dim item As Collection
    Dim r As Long

    unpackDir = UnzipXlsx(xlsxPath)
    Set strings = LoadSharedStrings(unpackDir & "\xl\sharedStrings.xml")
    sheetPath = unpackDir & "\xl\worksheets\sheet1.xml"
    If Dir$(sheetPath) = "" Then
        Err.Raise 513, , "sheet1.xml was not found inside the workbook."
    End If

    Set sheetXml = LoadXmlFile(sheetPath)
    Set rowNodes = sheetXml.SelectNodes("/m:worksheet/m:sheetData/m:row")
    Set list = New Collection

    For Each rowNode In rowNodes
        r = CLng(Val("0" & XmlAttr(rowNode, "r")))
        colA = NormalizeSpaces(CellFromRow(rowNode, "A", strings))
        colB = NormalizeSpaces(CellFromRow(rowNode, "B", strings))
        colC = NormalizeSpaces(UCase$(CellFromRow(rowNode, "C", strings)))
        bText = colB

        If colA = "" And bText = "" And colC = "" Then
            ' empty
        ElseIf IsHeaderRow(colA, bText, colC) Then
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
        ElseIf IsPromoRow(colA, bText) Then
            ' skip promo
        ElseIf colA <> "" And bText = "" Then
            dept = UCase$(colA)
        End If
    Next rowNode

    On Error Resume Next
    DeleteFolder unpackDir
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

    Set fso = CreateObject("Scripting.FileSystemObject")
    rootDir = fso.GetSpecialFolder(2) & "\corel-shelf-tags"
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
    shApp.Namespace(vDest).CopyHere shApp.Namespace(vZip).Items, 20

    t0 = Timer
    Do While Dir$(extractDir & "\xl\worksheets\sheet1.xml") = ""
        If TimerDiff(t0) > 20 Then
            Err.Raise 513, , "Could not unzip the .xlsx file (waited for sheet1.xml)."
        End If
        DoEvents
    Loop

    UnzipXlsx = extractDir
End Function

Private Function TimerDiff(ByVal t0 As Single) As Single
    Dim t1 As Single
    t1 = Timer
    If t1 >= t0 Then
        TimerDiff = t1 - t0
    Else
        TimerDiff = (86400! - t0) + t1
    End If
End Function

Private Sub DeleteFolder(ByVal path As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(path) Then
        fso.DeleteFolder fso.GetParentFolderName(path), True
    End If
End Sub

Private Function LoadSharedStrings(ByVal path As String) As Collection
    Dim xml As Object
    Dim nodes As Object
    Dim si As Object
    Dim tNodes As Object
    Dim tNode As Object
    Dim acc As String
    Dim list As Collection

    Set list = New Collection
    If Dir$(path) = "" Then
        Set LoadSharedStrings = list
        Exit Function
    End If

    Set xml = LoadXmlFile(path)
    Set nodes = xml.SelectNodes("/m:sst/m:si")
    For Each si In nodes
        acc = ""
        Set tNodes = si.SelectNodes(".//m:t")
        For Each tNode In tNodes
            acc = acc & tNode.Text
        Next tNode
        list.Add acc
    Next si
    Set LoadSharedStrings = list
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

Private Function CellFromRow(rowNode As Object, ByVal colLetter As String, strings As Collection) As String
    Dim c As Object
    Dim ref As String
    Dim t As String
    Dim vNode As Object
    Dim idx As Long
    Dim inlineNode As Object

    For Each c In rowNode.SelectNodes("m:c")
        ref = XmlAttr(c, "r")
        If CellColumn(ref) = colLetter Then
            t = XmlAttr(c, "t")
            If t = "s" Then
                Set vNode = c.SelectSingleNode("m:v")
                If Not vNode Is Nothing Then
                    idx = CLng(Val(vNode.Text)) + 1
                    If idx >= 1 And idx <= strings.Count Then
                        CellFromRow = CStr(strings(idx))
                    End If
                End If
            ElseIf t = "inlineStr" Then
                Set inlineNode = c.SelectSingleNode(".//m:t")
                If Not inlineNode Is Nothing Then CellFromRow = inlineNode.Text
            ElseIf t = "str" Then
                Set vNode = c.SelectSingleNode("m:v")
                If Not vNode Is Nothing Then CellFromRow = vNode.Text
            Else
                Set vNode = c.SelectSingleNode("m:v")
                If Not vNode Is Nothing Then CellFromRow = vNode.Text
            End If
            Exit Function
        End If
    Next c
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

Private Function CellText(ByVal v As Variant) As String
    If IsEmpty(v) Or IsNull(v) Then
        CellText = ""
    Else
        CellText = Trim$(CStr(v))
    End If
End Function

Private Function IsHeaderRow(ByVal colA As String, ByVal bText As String, ByVal colC As String) As Boolean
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

Private Function ResolveTemplatePath(ByVal xlsxPath As String) As String
    Dim folder As String
    Dim candidate As String
    Dim d As Document

    folder = FolderOf(xlsxPath)
    candidate = folder & "tags.cdr"
    If FileExists(candidate) Then
        ResolveTemplatePath = candidate
        Exit Function
    End If

    candidate = "C:\scripts\tags.cdr"
    If FileExists(candidate) Then
        ResolveTemplatePath = candidate
        Exit Function
    End If

    If Documents.Count > 0 Then
        Set d = ActiveDocument
        If LCase$(FileNameOnly(d.FullFileName)) = "tags.cdr" Then
            ResolveTemplatePath = d.FullFileName
            Exit Function
        End If
    End If

    On Error Resume Next
    candidate = Application.GetFileBox("CorelDRAW (*.cdr)|*.cdr", "cdr", 0, "Select tags.cdr template")
    Err.Clear
    On Error GoTo 0
    If LCase$(FileNameOnly(candidate)) = "tags.cdr" Then
        ResolveTemplatePath = candidate
    ElseIf candidate <> "" Then
        ResolveTemplatePath = candidate
    End If
End Function

Private Function FindOpenDocument(ByVal path As String) As Document
    Dim d As Document
    For Each d In Documents
        If LCase$(d.FullFileName) = LCase$(path) Then
            Set FindOpenDocument = d
            Exit Function
        End If
    Next d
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
                AddLetterPage destDoc
                destDoc.Activate
                pageH = destDoc.ActivePage.SizeHeight
                pageW = destDoc.ActivePage.SizeWidth
                rowTop = pageH - MARGIN_IN
                x = MARGIN_IN
                rowMaxH = 0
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
            AddLetterPage destDoc
            destDoc.Activate
            pageH = destDoc.ActivePage.SizeHeight
            pageW = destDoc.ActivePage.SizeWidth
            rowTop = pageH - MARGIN_IN
            x = MARGIN_IN
            rowMaxH = 0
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

Private Function TagOuterWidthIn(ByVal digits As Long) As Double
    Dim barW As Double
    Dim descLeft As Double
    Dim tagLeft As Double
    Dim tagRight As Double

    barW = BarWidthIn(digits)
    descLeft = (barW - DESC_W_IN) / 2#
    tagLeft = descLeft
    If tagLeft > 0 Then tagLeft = 0
    tagRight = barW
    If descLeft + DESC_W_IN > tagRight Then tagRight = descLeft + DESC_W_IN
    TagOuterWidthIn = tagRight - tagLeft
End Function

Private Function IndexPngFolder(ByVal folder As String) As Object
    Dim dict As Object
    Dim pattern As String
    Dim fn As String
    Dim key As String
    Dim fullPath As String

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

    Do While fn <> ""
        key = NormalizePhotoKey(FileStem(fn))
        If key <> "" Then
            fullPath = pattern & fn
            If dict.Exists(key) Then
                AddWarning "Duplicate PNG after normalize: " & fn
            Else
                dict.Add key, fullPath
            End If
        End If
        fn = Dir$
    Loop

    Set IndexPngFolder = dict
End Function

Private Function LookupPhoto(ByVal productName As String) As String
    Dim key As String
    If mPhotoIndex Is Nothing Then Exit Function
    key = NormalizePhotoKey(productName)
    If key = "" Then Exit Function
    If mPhotoIndex.Exists(key) Then LookupPhoto = CStr(mPhotoIndex(key))
End Function

Private Function NormalizePhotoKey(ByVal s As String) As String
    Dim i As Long
    Dim ch As String
    Dim acc As String

    s = LCase$(Trim$(s))
    If Len(s) >= 4 Then
        If Right$(s, 4) = ".png" Then s = Left$(s, Len(s) - 4)
    End If
    s = Replace(s, "_", " ")
    s = Replace(s, "-", " ")

    acc = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "\", "/", ":", "*", "?", """", "<", ">", "|"
            Case Else
                acc = acc & ch
        End Select
    Next i

    NormalizePhotoKey = NormalizeSpaces(acc)
End Function

Private Function PlaceProductPhoto(destDoc As Document, ByVal photoPath As String, ByVal blockLeft As Double, ByVal rowTop As Double, ByVal blockW As Double) As Shape
    Dim shp As Shape
    Dim w As Double
    Dim h As Double
    Dim longest As Double
    Dim cx As Double
    Dim slotBottom As Double
    Dim errNum As Long

    destDoc.Activate
    destDoc.Unit = cdrInch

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

    If photo Is Nothing Then
        Set GroupPhotoAndTag = tag
        Exit Function
    End If
    If tag Is Nothing Then
        Set GroupPhotoAndTag = photo
        Exit Function
    End If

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

    destDoc.Activate
    destDoc.Unit = cdrInch
    Set lyr = destDoc.ActiveLayer
    Set parts = New Collection

    barW = BarWidthIn(Len(intText))
    descLeft = (barW - DESC_W_IN) / 2#
    envLeft = descLeft
    If envLeft > 0 Then envLeft = 0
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

Private Function GroupParts(parts As Collection) As Shape
    Dim i As Long
    If parts.Count = 0 Then Exit Function
    If parts.Count = 1 Then
        Set GroupParts = parts(1)
        Exit Function
    End If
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
    doc.Activate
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

Private Function FindChildNamed(grp As Shape, ByVal childName As String) As Shape
    Dim s As Shape
    On Error Resume Next
    If grp.Shapes.Count = 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    For Each s In grp.Shapes
        If StrComp(s.Name, childName, vbTextCompare) = 0 Then
            Set FindChildNamed = s
            Err.Clear
            On Error GoTo 0
            Exit Function
        End If
        Set FindChildNamed = FindChildNamed(s, childName)
        If Not FindChildNamed Is Nothing Then
            Err.Clear
            On Error GoTo 0
            Exit Function
        End If
    Next s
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

Private Function TagVariantName(ByVal digits As Long) As String
    Select Case digits
        Case 1
            TagVariantName = "tag-3"
        Case 2
            TagVariantName = "tag-2"
        Case Else
            TagVariantName = "tag-1"
    End Select
End Function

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

Private Function FileExists(ByVal path As String) As Boolean
    If path = "" Then Exit Function
    FileExists = (Dir$(path) <> "")
End Function

Private Sub AddWarning(ByVal msg As String)
    If mWarnings Is Nothing Then Set mWarnings = New Collection
    mWarnings.Add msg
End Sub

Private Sub SaveCdr(doc As Document, ByVal path As String)
    On Error Resume Next
    Kill path
    Err.Clear
    On Error GoTo 0
    doc.SaveAs path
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
