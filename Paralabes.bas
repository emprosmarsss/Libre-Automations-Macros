Sub Paralaves()
    Dim oDoc As Object, oSheets As Object, oSheet1 As Object, oTargetSheet As Object
    Dim sDocURL As String, sFolderURL As String, sFilePath As String
    Dim oSFA As Object, aFolderContents() As String
    Dim aInvoiceFiles() As String, nFileCount As Long
    Dim i As Long, k As Long, r As Long, c As Long
    Dim sExt As String, sExt5 As String
    Dim oCellH1 As Object, oCellF1 As Object
    
    ' Metavlites gia to Dictionary vashs
    Dim dictDB As Object, oCursorDB As Object, nLastRowDB As Long
    Dim sVal As String, vVal As Variant
    
    ' Metavlites gia multi-invoice (p.x. HOB me stili Document Reference)
    Dim colDocRef As Long, rDocRefHeader As Long
    Dim aDistinctDocs() As String, nDistinctDocs As Long
    Dim sCurDocRef As String, sTargetDocRef As String, docIdx As Long, dIdx As Long
    Dim bFoundDoc As Boolean
    
    ' Metavlites gia to anoigma timologiwn
    Dim oProps(1) As New com.sun.star.beans.PropertyValue
    Dim oInvDoc As Object, oInvSheet As Object, oCursorInv As Object
    Dim nLastCol As Long, nLastRow As Long
    Dim oInvRange As Object, aData() As Variant
    Dim colBarcode As Long, colQty As Long
    Dim maxBarcodeCount As Long, curCount As Long
    Dim maxQtyScore As Long, curQtyScore As Long
    Dim sHeader As String, dQ As Double, qVal As Variant
    Dim sBaseName As String, sCleanName As String, sFinalName As String, nDup As Long
    Dim oNewSheet As Object, outRow As Long, sBar As String
    Dim sNormalPath As String, nSlashPos As Long, nSlashPosFwd As Long
    
    ' Metavlites gia to skanarisma
    Dim sBarcode As String, sBarcodeAlt As String, sInput As String, sPrompt As String
    Dim nRow1 As Long, nRowInv As Long
    Dim sCode As String, sBar1 As String, sTitle As String, sPrice As String, dPrice As Double
    Dim totalMatches As Long, targetSheetIdx As Long, targetRow As Long
    Dim nMatchesInSheet As Long, numInvoiceSheets As Long
    Dim nInvoicedQty As Double, nCurrentFound As Double, nAddedQty As Double, nTotalFound As Double
    Dim sTimologioLine As String
    Dim oRow1 As Object, oTargetRow As Object
    
    ' ORIO ASFALEIAS
    Const MAX_QTY As Double = 100
    
    oDoc = ThisComponent
    oSheets = oDoc.getSheets()
    oSheet1 = oSheets.getByIndex(0)
    
    ' ========================================================
    ' 0. KATHARISMOS STILWN VASHIS (FYLLO 1)
    ' Diagrafi I:M (8 ews 12) kai E:G (4 ews 6) -> Stili H -> Stili E
    ' ========================================================
    oCellH1 = oSheet1.getCellByPosition(7, 0)
    oCellF1 = oSheet1.getCellByPosition(5, 0)
    If oCellH1.getString() <> "" Or oCellF1.getString() <> "" Then
        oSheet1.getColumns().removeByIndex(8, 5) ' Diagrafi I:M
        oSheet1.getColumns().removeByIndex(4, 3) ' Diagrafi E:G
    End If
    
    ' ========================================================
    ' BHMA 1: AFTOAMTH DIMIOURGIA FYLLWN GIA OLA TA TIMOLOGIA
    ' ========================================================
    If oSheets.getCount() < 2 Then
        sDocURL = oDoc.getURL()
        If sDocURL = "" Then
            MsgBox "Parakalo apothikefste to arxeio se enan fakelo gia na vrethoun ta timologia!", 16, "Lathos"
            Exit Sub
        End If
        
        sFolderURL = Left(sDocURL, FindLastChar(sDocURL, "/"))
        
        ' Syllogi arxeiwn timologiwn
        oSFA = CreateUnoService("com.sun.star.ucb.SimpleFileAccess")
        nFileCount = 0
        
        If oSFA.isFolder(sFolderURL) Then
            aFolderContents = oSFA.getFolderContents(sFolderURL, False)
            For i = 0 To UBound(aFolderContents)
                sFilePath = aFolderContents(i)
                If Not oSFA.isFolder(sFilePath) Then
                    sExt = LCase(Right(sFilePath, 4))
                    sExt5 = LCase(Right(sFilePath, 5))
                    If (sExt = ".xls" Or sExt5 = ".xlsx" Or sExt5 = ".xlsm" Or sExt = ".ods") And _
                       (sFilePath <> sDocURL) And (InStr(sFilePath, "/~$") = 0) Then
                        
                        If nFileCount = 0 Then
                            ReDim aInvoiceFiles(0)
                        Else
                            ReDim Preserve aInvoiceFiles(nFileCount)
                        End If
                        
                        aInvoiceFiles(nFileCount) = sFilePath
                        nFileCount = nFileCount + 1
                    End If
                End If
            Next i
        End If
        
        ' An den vrethikan arxeia ston fakelo
        If nFileCount = 0 Then
            Dim oFP As Object, aSelected() As String
            oFP = CreateUnoService("com.sun.star.ui.dialogs.FilePicker")
            oFP.setMultiSelectionMode(True)
            oFP.appendFilter("Excel & Calc Files", "*.xls;*.xlsx;*.xlsm;*.ods")
            If oFP.execute() = 1 Then
                aSelected = oFP.getSelectedFiles()
                nFileCount = UBound(aSelected) + 1
                ReDim aInvoiceFiles(nFileCount - 1)
                For i = 0 To UBound(aSelected)
                    aInvoiceFiles(i) = aSelected(i)
                Next i
            Else
                MsgBox "Akyrwthike i epilogi timologiwn.", 64, "Akyrwsi"
                Exit Sub
            End If
        End If
        
        ' Fortwsi olwn twn Barcodes tis Vashs sto Dictionary
        Set dictDB = CreateObject("Scripting.Dictionary")
        dictDB.CompareMode = 1
        
        oCursorDB = oSheet1.createCursor()
        oCursorDB.gotoEndOfUsedArea(False)
        nLastRowDB = oCursorDB.RangeAddress.EndRow
        
        For r = 1 To nLastRowDB
            AddToDict dictDB, Trim(oSheet1.getCellByPosition(1, r).getString()) ' Stili B
            AddToDict dictDB, Trim(oSheet1.getCellByPosition(2, r).getString()) ' Stili C
            AddToDict dictDB, Trim(oSheet1.getCellByPosition(0, r).getString()) ' Stili A
        Next r
        
        ' Epexergasia kathe arxeiou timologiou
        oProps(0).Name = "Hidden": oProps(0).Value = True
        oProps(1).Name = "ReadOnly": oProps(1).Value = True
        
        For i = 0 To nFileCount - 1
            sFilePath = aInvoiceFiles(i)
            oInvDoc = StarDesktop.loadComponentFromURL(sFilePath, "_blank", 0, oProps())
            oInvSheet = oInvDoc.getSheets().getByIndex(0)
            
            oCursorInv = oInvSheet.createCursor()
            oCursorInv.gotoEndOfUsedArea(False)
            nLastCol = oCursorInv.RangeAddress.EndColumn
            nLastRow = oCursorInv.RangeAddress.EndRow
            
            oInvRange = oInvSheet.getCellRangeByPosition(0, 0, nLastCol, nLastRow)
            aData = oInvRange.getDataArray()
            
            ' 0. Elegxos gia Multi-Invoice arxeio (p.x. HOB me stili "Document Reference")
            colDocRef = -1: rDocRefHeader = -1
            For c = 0 To nLastCol
                For r = 0 To 15
                    If r <= nLastRow Then
                        sHeader = UCase(Trim(CStr(aData(r)(c))))
                        If InStr(sHeader, "DOCUMENT REFERENCE") > 0 Or _
                           InStr(sHeader, "DOC REF") > 0 Or _
                           InStr(sHeader, "DOC. REF") > 0 Or _
                           InStr(sHeader, "ΠΑΡΑΣΤΑΤΙΚ") > 0 Then
                            colDocRef = c
                            rDocRefHeader = r
                            Exit For
                        End If
                    End If
                Next r
                If colDocRef >= 0 Then Exit For
            Next c
            
            ' 1. Euresi Stilis Barcode
            colBarcode = -1
            If colDocRef >= 0 Then
                ' Multi-Invoice: Prwta anixnefsi me vasi to header (BARCODE, EAN)
                For c = 0 To nLastCol
                    If c <> colDocRef Then
                        For r = 0 To 15
                            If r <= nLastRow Then
                                sHeader = UCase(Trim(CStr(aData(r)(c))))
                                If sHeader = "BARCODE" Or sHeader = "BAR CODE" Or sHeader = "EAN" Or _
                                   sHeader = "EAN13" Or sHeader = "EAN-13" Or InStr(sHeader, "BARCODE") > 0 Then
                                    colBarcode = c
                                    Exit For
                                End If
                            End If
                        Next r
                        If colBarcode >= 0 Then Exit For
                    End If
                Next c
                
                ' Fallback ston yparxonta mixanismo vashs an den vrethei me header
                If colBarcode = -1 Then
                    maxBarcodeCount = 0
                    For c = 0 To nLastCol
                        If c <> colDocRef Then
                            curCount = 0
                            For r = 0 To nLastRow
                                sVal = GetCleanString(aData(r)(c))
                                If sVal <> "" Then
                                    If (dictDB.Exists(sVal) Or dictDB.Exists(StripZeros(sVal))) And HasDigit(sVal) Then curCount = curCount + 1
                                End If
                            Next r
                            If curCount > maxBarcodeCount Then
                                maxBarcodeCount = curCount
                                colBarcode = c
                            End If
                        End If
                    Next c
                End If
            Else
                ' Kanoniko timologio: yparxwn mixanismos me vasi ti Vasi KAI elegxo arithmou
                maxBarcodeCount = 0
                For c = 0 To nLastCol
                    curCount = 0
                    For r = 0 To nLastRow
                        sVal = GetCleanString(aData(r)(c))
                        If sVal <> "" Then
                            If (dictDB.Exists(sVal) Or dictDB.Exists(StripZeros(sVal))) And HasDigit(sVal) Then curCount = curCount + 1
                        End If
                    Next r
                    If curCount > maxBarcodeCount Then
                        maxBarcodeCount = curCount
                        colBarcode = c
                    End If
                Next c
            End If
            
            ' DIKLEIDA ASFALEIAS: An vrethike ontws stili barcode sto arxeio
            If colBarcode >= 0 Then
                
                ' 2. Euresi Stilis Posotitas
                colQty = -1: maxQtyScore = 0
                For c = 0 To nLastCol
                    If c <> colBarcode And c <> colDocRef Then
                        For r = 0 To 15
                            If r <= nLastRow Then
                                sHeader = UCase(Trim(CStr(aData(r)(c))))
                                If sHeader = "QTY" Or sHeader = "QUANTITY" Or InStr(sHeader, "QTY") > 0 Or _
                                   InStr(sHeader, "QUANTITY") > 0 Or InStr(sHeader, "ΠΟΣΟΤ") > 0 Or _
                                   sHeader = "ΠΟΣ" Or sHeader = "TEM" Or sHeader = "TEMAXIA" Or sHeader = "TMX" Or _
                                   sHeader = "PCS" Or sHeader = "PIECES" Then
                                    colQty = c
                                    Exit For
                                End If
                            End If
                        Next r
                        If colQty >= 0 Then Exit For
                    End If
                Next c
                
                If colQty = -1 Then
                    For c = 0 To nLastCol
                        If c <> colBarcode And c <> colDocRef Then
                            If Not IsSerialColumn(aData, c, nLastRow) Then
                                curQtyScore = 0
                                For r = 0 To nLastRow
                                    sVal = GetCleanString(aData(r)(colBarcode))
                                    If (dictDB.Exists(sVal) Or dictDB.Exists(StripZeros(sVal))) And HasDigit(sVal) Then
                                        qVal = aData(r)(c)
                                        If IsNumeric(qVal) Then
                                            dQ = CDbl(qVal)
                                            If dQ > 0 And dQ < 5000 And (dQ = Int(dQ)) Then curQtyScore = curQtyScore + 1
                                        End If
                                    End If
                                Next r
                                If curQtyScore > maxQtyScore Then
                                    maxQtyScore = curQtyScore
                                    colQty = c
                                End If
                            End If
                        End If
                    Next c
                End If
                
                ' Dimiourgia Fyllwn gia to timologio
                If colQty >= 0 Then
                    If colDocRef >= 0 Then
                        ' ========================================================
                        ' MULTI-INVOICE: Dimiourgia ksexwristou fyllou gia kathe Document Reference
                        ' ========================================================
                        nDistinctDocs = 0
                        sCurDocRef = ""
                        For r = rDocRefHeader + 1 To nLastRow
                            sVal = Trim(CStr(aData(r)(colDocRef)))
                            If InStr(UCase(sVal), "GRAND TOTAL") > 0 Or UCase(sVal) = "TOTAL" Then
                                Exit For
                            End If
                            If sVal <> "" Then
                                sCurDocRef = sVal
                                bFoundDoc = False
                                For dIdx = 0 To nDistinctDocs - 1
                                    If aDistinctDocs(dIdx) = sCurDocRef Then
                                        bFoundDoc = True
                                        Exit For
                                    End If
                                Next dIdx
                                If Not bFoundDoc Then
                                    If nDistinctDocs = 0 Then
                                        ReDim aDistinctDocs(0)
                                    Else
                                        ReDim Preserve aDistinctDocs(nDistinctDocs)
                                    End If
                                    aDistinctDocs(nDistinctDocs) = sCurDocRef
                                    nDistinctDocs = nDistinctDocs + 1
                                End If
                            End If
                        Next r
                        
                        For docIdx = 0 To nDistinctDocs - 1
                            sTargetDocRef = aDistinctDocs(docIdx)
                            sCleanName = CleanCalcSheetName(sTargetDocRef)
                            
                            sFinalName = sCleanName: nDup = 1
                            Do While oSheets.hasByName(sFinalName)
                                sFinalName = Left(sCleanName, 22) & "_" & nDup
                                nDup = nDup + 1
                            Loop
                            
                            oSheets.insertNewByName(sFinalName, oSheets.getCount())
                            oNewSheet = oSheets.getByName(sFinalName)
                            
                            oNewSheet.getCellByPosition(0, 0).setString("Barcode")
                            oNewSheet.getCellByPosition(1, 0).setString("Posotita")
                            oNewSheet.getCellByPosition(2, 0).setString("Evrethen")
                            
                            outRow = 1
                            sCurDocRef = ""
                            For r = rDocRefHeader + 1 To nLastRow
                                sVal = Trim(CStr(aData(r)(colDocRef)))
                                If InStr(UCase(sVal), "GRAND TOTAL") > 0 Or UCase(sVal) = "TOTAL" Then Exit For
                                If sVal <> "" Then sCurDocRef = sVal
                                
                                If sCurDocRef = sTargetDocRef Then
                                    sBar = GetCleanString(aData(r)(colBarcode))
                                    If sBar <> "" And HasDigit(sBar) Then
                                        qVal = aData(r)(colQty)
                                        If IsNumeric(qVal) Then
                                            dQ = CDbl(qVal)
                                            If dQ > 0 Then
                                                oNewSheet.getCellByPosition(0, outRow).setString(sBar)
                                                oNewSheet.getCellByPosition(1, outRow).setValue(dQ)
                                                outRow = outRow + 1
                                            End If
                                        End If
                                    End If
                                End If
                            Next r
                            
                            ' Morfopoiisi Pinaka & Synola (BOLD)
                            If outRow > 1 Then
                                oNewSheet.getCellByPosition(0, outRow + 1).setString("SYNOLO KWDIKWN:")
                                oNewSheet.getCellByPosition(1, outRow + 1).setValue(outRow - 1)
                                oNewSheet.getCellByPosition(0, outRow + 2).setString("SYNOLO PROIONTWN:")
                                oNewSheet.getCellByPosition(1, outRow + 2).setFormula("=SUM(B2:B" & outRow & ")")
                                oNewSheet.getCellByPosition(2, outRow + 2).setFormula("=SUM(C2:C" & outRow & ")")
                                
                                oNewSheet.getCellRangeByPosition(0, outRow + 1, 2, outRow + 2).CharWeight = com.sun.star.awt.FontWeight.BOLD
                                oNewSheet.getCellRangeByPosition(0, 0, 2, outRow + 2).HoriJustify = com.sun.star.table.CellHoriJustify.LEFT
                                
                                Call ApplyCalcBorders(oNewSheet, 0, 0, 2, outRow - 1)
                                Call ApplyCalcBorders(oNewSheet, 0, outRow + 1, 2, outRow + 2)
                                
                                oNewSheet.getColumns().getByIndex(0).OptimalWidth = True
                                oNewSheet.getColumns().getByIndex(1).OptimalWidth = True
                                oNewSheet.getColumns().getByIndex(2).OptimalWidth = True
                                If oNewSheet.getColumns().getByIndex(0).Width < 4500 Then oNewSheet.getColumns().getByIndex(0).Width = 4500
                            End If
                        Next docIdx
                    Else
                        ' ========================================================
                        ' SINGLE-INVOICE: Dimiourgia 1 fyllou gia olo to arxeio
                        ' ========================================================
                        sNormalPath = ConvertFromURL(sFilePath)
                        nSlashPos = FindLastChar(sNormalPath, "\")
                        nSlashPosFwd = FindLastChar(sNormalPath, "/")
                        If nSlashPosFwd > nSlashPos Then nSlashPos = nSlashPosFwd
                        
                        If nSlashPos > 0 Then
                            sBaseName = Mid(sNormalPath, nSlashPos + 1)
                        Else
                            sBaseName = sNormalPath
                        End If
                        
                        If FindLastChar(sBaseName, ".") > 0 Then sBaseName = Left(sBaseName, FindLastChar(sBaseName, ".") - 1)
                        
                        sCleanName = CleanCalcSheetName(sBaseName)
                        
                        sFinalName = sCleanName: nDup = 1
                        Do While oSheets.hasByName(sFinalName)
                            sFinalName = Left(sCleanName, 22) & "_" & nDup
                            nDup = nDup + 1
                        Loop
                        
                        oSheets.insertNewByName(sFinalName, oSheets.getCount())
                        oNewSheet = oSheets.getByName(sFinalName)
                        
                        oNewSheet.getCellByPosition(0, 0).setString("Barcode")
                        oNewSheet.getCellByPosition(1, 0).setString("Posotita")
                        oNewSheet.getCellByPosition(2, 0).setString("Evrethen")
                        
                        outRow = 1
                        For r = 0 To nLastRow
                            sBar = GetCleanString(aData(r)(colBarcode))
                            ' Prosthiki tou HasDigit kai edw gia apolyth asfaleia
                            If sBar <> "" And HasDigit(sBar) Then
                                qVal = aData(r)(colQty)
                                If IsNumeric(qVal) Then
                                    dQ = CDbl(qVal)
                                    If dQ > 0 Then
                                        oNewSheet.getCellByPosition(0, outRow).setString(sBar)
                                        oNewSheet.getCellByPosition(1, outRow).setValue(dQ)
                                        outRow = outRow + 1
                                    End If
                                End If
                            End If
                        Next r
                        
                        ' Morfopoiisi Pinaka & Synola (BOLD)
                        If outRow > 1 Then
                            oNewSheet.getCellByPosition(0, outRow + 1).setString("SYNOLO KWDIKWN:")
                            oNewSheet.getCellByPosition(1, outRow + 1).setValue(outRow - 1)
                            oNewSheet.getCellByPosition(0, outRow + 2).setString("SYNOLO PROIONTWN:")
                            oNewSheet.getCellByPosition(1, outRow + 2).setFormula("=SUM(B2:B" & outRow & ")")
                            oNewSheet.getCellByPosition(2, outRow + 2).setFormula("=SUM(C2:C" & outRow & ")")
                            
                            oNewSheet.getCellRangeByPosition(0, outRow + 1, 2, outRow + 2).CharWeight = com.sun.star.awt.FontWeight.BOLD
                            oNewSheet.getCellRangeByPosition(0, 0, 2, outRow + 2).HoriJustify = com.sun.star.table.CellHoriJustify.LEFT
                            
                            Call ApplyCalcBorders(oNewSheet, 0, 0, 2, outRow - 1)
                            Call ApplyCalcBorders(oNewSheet, 0, outRow + 1, 2, outRow + 2)
                            
                            oNewSheet.getColumns().getByIndex(0).OptimalWidth = True
                            oNewSheet.getColumns().getByIndex(1).OptimalWidth = True
                            oNewSheet.getColumns().getByIndex(2).OptimalWidth = True
                            If oNewSheet.getColumns().getByIndex(0).Width < 4500 Then oNewSheet.getColumns().getByIndex(0).Width = 4500
                        End If
                    End If
                End If
            End If
            
            oInvDoc.close(True)
        Next i
        
        oDoc.getCurrentController().setActiveSheet(oSheet1)
    End If
    
    numInvoiceSheets = oSheets.getCount() - 1
    
    ' ========================================================
    ' BHMA 2: DIADIKASIA SKANARISMATOS KAI KATAMETRISIS
    ' ========================================================
    Do
        sBarcode = InputBox("Skanarete to Barcode tou proiontos:" & Chr(10) & _
                            "(i pathste Cancel gia exodo)", "Paralaves - Skanarisma")
                            
        If Trim(sBarcode) = "" Then Exit Sub
        sBarcode = Trim(sBarcode)
        
        ' NEO (25/09/2026): Diadiki xoris ta mhdenika sto arxi, gia periptosi pou o
        ' skanarismos exei p.x. 0555555 enw vasi/timologio exoun 555555
        sBarcodeAlt = sBarcode
        Do While Len(sBarcodeAlt) > 1 And Left(sBarcodeAlt, 1) = "0"
            sBarcodeAlt = Mid(sBarcodeAlt, 2)
        Loop
        
        ' 1. Anazitisi sti Vasi (Fyllo 1)
        nRow1 = FindRowInCalc(oSheet1, 1, sBarcode)
        If nRow1 = -1 Then nRow1 = FindRowInCalc(oSheet1, 2, sBarcode)
        If nRow1 = -1 Then nRow1 = FindRowInCalc(oSheet1, 0, sBarcode)
        ' NEO (25/09/2026): An den vrethei sto vasi, xanaprospatoume xoris ta mhdenika
        If nRow1 = -1 And sBarcodeAlt <> sBarcode Then
            nRow1 = FindRowInCalc(oSheet1, 1, sBarcodeAlt)
            If nRow1 = -1 Then nRow1 = FindRowInCalc(oSheet1, 2, sBarcodeAlt)
            If nRow1 = -1 Then nRow1 = FindRowInCalc(oSheet1, 0, sBarcodeAlt)
        End If
        ' NEO (25/09/2026): Teleftaio dolipo: sygkrisi xoris arxika mhdenika KAI STA DYO
        ' (gia periptosi pou I VASI exei p.x. 0555555 kai o skanarismos 555555)
        If nRow1 = -1 Then
            nRow1 = FindRowInCalcNoZeros(oSheet1, 1, sBarcode)
            If nRow1 = -1 Then nRow1 = FindRowInCalcNoZeros(oSheet1, 2, sBarcode)
            If nRow1 = -1 Then nRow1 = FindRowInCalcNoZeros(oSheet1, 0, sBarcode)
        End If
        
        ' Arxikopoiisi metavlitwn
        sCode = "": sBar1 = "": sTitle = "": sPrice = ""
        
        If nRow1 <> -1 Then
            ' Metakinisi kai markarisma sto Fyllo 1
            oDoc.getCurrentController().setActiveSheet(oSheet1)
            oRow1 = oSheet1.getCellRangeByPosition(0, nRow1, 10, nRow1)
            oDoc.getCurrentController().select(oRow1)
            
            sCode = Trim(oSheet1.getCellByPosition(0, nRow1).getString())
            sBar1 = Trim(oSheet1.getCellByPosition(1, nRow1).getString())
            sTitle = Trim(oSheet1.getCellByPosition(3, nRow1).getString())
            If sTitle = "" Then sTitle = "Grammi " & (nRow1 + 1)
            
            dPrice = oSheet1.getCellByPosition(4, nRow1).getValue()
            If dPrice > 0 Then sPrice = Format(dPrice, "0.00") & " €" Else sPrice = "- €"
        End If
        
        ' 2. Anazitisi se OLA ta Fylla Timologiwn
        totalMatches = 0: targetSheetIdx = -1: targetRow = -1
        
        If numInvoiceSheets > 0 Then
            For k = 1 To oSheets.getCount() - 1
                oTargetSheet = oSheets.getByIndex(k)
                nRowInv = FindRowInCalc(oTargetSheet, 0, sBarcode)
                
                If nRowInv = -1 And sBar1 <> "" Then nRowInv = FindRowInCalc(oTargetSheet, 0, sBar1)
                If nRowInv = -1 And sCode <> "" Then nRowInv = FindRowInCalc(oTargetSheet, 0, sCode)
                ' NEO (25/09/2026): An den vrethei oute etsi, xanaprospatoume xoris ta mhdenika
                If nRowInv = -1 And sBarcodeAlt <> sBarcode Then nRowInv = FindRowInCalc(oTargetSheet, 0, sBarcodeAlt)
                ' NEO (25/09/2026): Teleftaio dolipo gia to timologio: sygkrisi xoris arxika
                ' mhdenika (gia periptosi pou TO TIMOLOGIO exei p.x. 0555555 kai o skanarismos 555555)
                If nRowInv = -1 Then nRowInv = FindRowInCalcNoZeros(oTargetSheet, 0, sBarcode)
                
                If nRowInv >= 1 Then
                    totalMatches = totalMatches + 1
                    targetSheetIdx = k
                    targetRow = nRowInv
                End If
            Next k
        End If
        
        ' ========================================================
        ' 3. ELEGXOS SYNTHIKWN KAI EMFAINISI MYNIMATON
        ' ========================================================
        If nRow1 = -1 And totalMatches = 0 Then
            MsgBox "O KODIKOS DEN VRETHIKE OYTE STIN APOTHIKI OUTE STO TIMOLOGIO - DEN YPARXEI POYTHENA", 16, "Sfalma"
            
        ElseIf nRow1 = -1 And totalMatches > 0 Then
            MsgBox "O KODIKOS VRETHIKE STO TIMOLOGIO ALLA OXI STIN APOTHIKI", 48, "Sfalma Apothikis"
            
        ElseIf nRow1 <> -1 And totalMatches = 0 Then
            MsgBox "O KODIKOS VRETHIKE STIN APOTHIKI ALLA OXI STO TIMOLOGIO", 48, "Sfalma Timologiou"
            
        ElseIf nRow1 <> -1 And totalMatches > 1 Then
            MsgBox "O IDIOS KODIKOS BRETHIKE SE DYO DIAFORETIKA TIMOLOGIA!", 16, "Diplo Timologio"
            
        Else
            oTargetSheet = oSheets.getByIndex(targetSheetIdx)
            nMatchesInSheet = CountMatchesInCalc(oTargetSheet, 0, sBarcode)
            ' NEO (25/09/2026): Metrame kai parallages me exra arxika mhdenika (p.x. 0555555 = 555555),
            ' xoris na xanametrame osa einai idia me ton skanarismo
            If nMatchesInSheet < 2 Then
                nMatchesInSheet = nMatchesInSheet + CountMatchesInCalcZeroVariant(oTargetSheet, 0, sBarcode)
            End If
            If nMatchesInSheet > 1 Then
                MsgBox "PROSOCHI: TO IDIO BARCODE YPARXEI STO IDIO TIMOLOGIO " & nMatchesInSheet & " FORES!", 48, "Diplo Barcode"
            End If
            
            nInvoicedQty = oTargetSheet.getCellByPosition(1, targetRow).getValue()
            nCurrentFound = oTargetSheet.getCellByPosition(2, targetRow).getValue()
            
            If numInvoiceSheets > 1 Then sTimologioLine = "TIMOLOGIO: " & oTargetSheet.getName() & Chr(10) Else sTimologioLine = ""
            
            sPrompt = "PROION:" & Chr(10) & _
                      sTitle & Chr(10) & _
                      "Kodikos: " & sCode & " | " & sBar1 & Chr(10) & _
                      sTimologioLine & _
                      "TIMI: " & sPrice & Chr(10) & Chr(10) & _
                      "POSOTITA: " & nInvoicedQty & " TMX" & Chr(10) & _
                      "EXOYME:   " & nCurrentFound & " TMX" & Chr(10) & _
                      "----------------------------------------" & Chr(10) & _
                      "Posa temaxia vrikate gia PROSTHESI (+); (Max: " & MAX_QTY & ")"
                      
            sInput = InputBox(sPrompt, "Katametrisi Paralavis")
            
            If Trim(sInput) <> "" Then
                If IsNumeric(sInput) Then
                    nAddedQty = CDbl(sInput)
                    If nAddedQty > MAX_QTY Or nAddedQty < -MAX_QTY Then
                        MsgBox "PROSOCHI! O arithmos (" & sInput & ") einai megaliteros apo " & MAX_QTY & "!", 16, "Akyrwsi"
                    Else
                        nTotalFound = nCurrentFound + nAddedQty
                        oTargetSheet.getCellByPosition(2, targetRow).setValue(nTotalFound)
                        
                        oTargetRow = oTargetSheet.getCellRangeByPosition(0, targetRow, 2, targetRow)
                        If nTotalFound < nInvoicedQty Then
                            oTargetRow.CellBackColor = RGB(255, 120, 120) ' Kokkino
                        ElseIf nTotalFound = nInvoicedQty Then
                            oTargetRow.CellBackColor = RGB(140, 230, 140) ' Prasino
                        Else
                            oTargetRow.CellBackColor = RGB(0, 255, 255)    ' Aqua (allagi 25/09/2026, apo portokali)
                        End If
                    End If
                Else
                    MsgBox "Parakalo eisagete mono egkyro arithmo!", 16, "Lathos"
                End If
            End If
        End If
    Loop
End Sub

' ========================================================
' VOITHITIKES SYNARTISEIS GIA TO LIBREOFFICE CALC
' ========================================================

' Elenxei an to keimeno periexei toulaxiston enan arithmo (Gia na min pianei markes px "KORRES")
Function HasDigit(sText As String) As Boolean
    Dim idx As Long, sChar As String
    For idx = 1 To Len(sText)
        sChar = Mid(sText, idx, 1)
        If sChar >= "0" And sChar <= "9" Then
            HasDigit = True
            Exit Function
        End If
    Next idx
    HasDigit = False
End Function

Sub AddToDict(oDict As Object, sKey As String)
    On Error Resume Next
    If sKey <> "" Then
        If Not oDict.Exists(sKey) Then oDict.Add sKey, True
        ' NEO (25/09/2026): kai i parallagi xoris ta arxika mhdenika (0555555 = 555555)
        Dim sKeyNZ As String
        sKeyNZ = StripZeros(sKey)
        If sKeyNZ <> sKey Then
            If Not oDict.Exists(sKeyNZ) Then oDict.Add sKeyNZ, True
        End If
    End If
End Sub

Function FindLastChar(sText As String, sChar As String) As Long
    Dim idx As Long
    For idx = Len(sText) To 1 Step -1
        If Mid(sText, idx, 1) = sChar Then
            FindLastChar = idx
            Exit Function
        End If
    Next idx
    FindLastChar = 0
End Function

' NEO (29/10/2026): Katharizei to onoma tou fyllou apo mi apodektous xaraktires tou LibreOffice Calc
' (/, \, ?, *, :, [, ], ') kai periorizei to mikos gia asfaleia.
Function CleanCalcSheetName(sRawName As String) As String
    Dim s As String
    s = Trim(sRawName)
    s = Replace(s, "\", "_")
    s = Replace(s, "/", "_")
    s = Replace(s, ":", "_")
    s = Replace(s, "*", "_")
    s = Replace(s, "?", "_")
    s = Replace(s, "[", "_")
    s = Replace(s, "]", "_")
    s = Replace(s, "'", "_")
    If s = "" Then s = "Sheet"
    If Len(s) > 25 Then s = Left(s, 25)
    CleanCalcSheetName = s
End Function

Function GetCleanString(val As Variant) As String
    If VarType(val) = 8 Then
        GetCleanString = Trim(val)
    ElseIf IsNumeric(val) Then
        GetCleanString = Format(val, "0")
    Else
        GetCleanString = ""
    End If
End Function

' FIX (25/09/2026): Elegxei an i stili einai "seiriakos arithmos", dld oi times tis
' ksekinane apo to 1 kai synexizoun 2,3,4... stis prwtes grammes (elegxos mexri 4 times).
' Tetoies stiles eksairevontai stin evresi stilis Posotitas gia na min pianetai
' o seiriakos arithmos grammis os posotita (provlima sta timologia xwris header, px DAP).
Function IsSerialColumn(aData As Variant, nCol As Long, nLastRow As Long) As Boolean
    Dim r As Long, nExpected As Long, qVal As Variant, dQ As Double
    IsSerialColumn = False
    If nLastRow < 0 Then Exit Function
    nExpected = 1
    For r = 0 To 3 ' Elegxos twn protwn 4 grammwn (1,2,3,4)
        If r > nLastRow Then Exit For ' An yparxoun ligoteres grammes, elegxoume oses yparxoun
        qVal = aData(r)(nCol)
        If Not IsNumeric(qVal) Then Exit Function ' Min einai arithmos -> den einai seiriakos
        dQ = CDbl(qVal)
        If dQ <> nExpected Then Exit Function ' Den einai 1,2,3,4... -> den einai seiriakos
        nExpected = nExpected + 1
    Next r
    IsSerialColumn = True ' Oles oi times pou elegksame akinolouthoun ti seira 1,2,3,4...
End Function

' NEO (25/09/2026): Afairei ta mhdenika apo tin arxi enos kwdikou (kratame toulaxiston 1 xaraktira)
Function StripZeros(sText As String) As String
    Dim s As String
    s = sText
    Do While Len(s) > 1 And Left(s, 1) = "0"
        s = Mid(s, 2)
    Loop
    StripZeros = s
End Function

' NEO (25/09/2026): San to FindRowInCalc, alla sygkrinei xoris ta arxika mhdenika.
' Gia periptoseis pou I VASI i TO TIMOLOGIO exoun p.x. 0555555 kai o skanarismos 555555.
Function FindRowInCalcNoZeros(oSheet As Object, nColIndex As Long, sSearchText As String) As Long
    Dim oCursor As Object, nLastRow As Long
    Dim oRange As Object, aData As Variant
    Dim i As Long, sValStr As String, sTarget As String
    
    FindRowInCalcNoZeros = -1
    ' NEO (29/09/2026): UCase gia sygkrisi ANEXARTITA apo kefalaia/mikra grammata
    sTarget = UCase(StripZeros(sSearchText))
    If sTarget = "" Then Exit Function
    
    oCursor = oSheet.createCursor()
    oCursor.gotoEndOfUsedArea(False)
    nLastRow = oCursor.RangeAddress.EndRow
    
    If nLastRow < 0 Then Exit Function
    
    oRange = oSheet.getCellRangeByPosition(nColIndex, 0, nColIndex, nLastRow)
    aData = oRange.getDataArray()
    
    For i = 0 To nLastRow
        If VarType(aData(i)(0)) = 8 Then
            sValStr = Trim(aData(i)(0))
        ElseIf IsNumeric(aData(i)(0)) And Not IsEmpty(aData(i)(0)) Then
            sValStr = Format(aData(i)(0), "0")
        Else
            sValStr = ""
        End If
        
        If sValStr <> "" Then
            If UCase(StripZeros(sValStr)) = sTarget Then
                FindRowInCalcNoZeros = i
                Exit Function
            End If
        End If
    Next i
End Function

' NEO (25/09/2026): Metraei posa kelia tairiazoun me ton kwdiko xoris ta arxika mhdenika,
' XWRIS na metrisei osa einai idia me ton skanarismo (auta ta metraei to CountMatchesInCalc).
' Gia ton elegxo DIPLOU barcode me parallages mhdenikwn (0555555 + 555555 = 2 fores).
Function CountMatchesInCalcZeroVariant(oSheet As Object, nColIndex As Long, sSearchText As String) As Long
    Dim oCursor As Object, nLastRow As Long
    Dim oRange As Object, aData As Variant
    Dim i As Long, sValStr As String, sTarget As String, nCount As Long
    
    nCount = 0
    ' NEO (29/09/2026): UCase gia sygkrisi ANEXARTITA apo kefalaia/mikra grammata
    sTarget = UCase(StripZeros(sSearchText))
    If sTarget = "" Then
        CountMatchesInCalcZeroVariant = 0
        Exit Function
    End If
    
    oCursor = oSheet.createCursor()
    oCursor.gotoEndOfUsedArea(False)
    nLastRow = oCursor.RangeAddress.EndRow
    
    If nLastRow >= 0 Then
        oRange = oSheet.getCellRangeByPosition(nColIndex, 0, nColIndex, nLastRow)
        aData = oRange.getDataArray()
        For i = 0 To nLastRow
            If VarType(aData(i)(0)) = 8 Then
                sValStr = Trim(aData(i)(0))
            ElseIf IsNumeric(aData(i)(0)) And Not IsEmpty(aData(i)(0)) Then
                sValStr = Format(aData(i)(0), "0")
            Else
                sValStr = ""
            End If
            If sValStr <> "" And UCase(sValStr) <> UCase(sSearchText) Then
                If UCase(StripZeros(sValStr)) = sTarget Then nCount = nCount + 1
            End If
        Next i
    End If
    CountMatchesInCalcZeroVariant = nCount
End Function

Function FindRowInCalc(oSheet As Object, nColIndex As Long, sSearchText As String) As Long
    Dim oCursor As Object, nLastRow As Long
    Dim oRange As Object, aData As Variant
    Dim i As Long, sValStr As String
    
    oCursor = oSheet.createCursor()
    oCursor.gotoEndOfUsedArea(False)
    nLastRow = oCursor.RangeAddress.EndRow
    
    If nLastRow < 0 Then
        FindRowInCalc = -1
        Exit Function
    End If
    
    oRange = oSheet.getCellRangeByPosition(nColIndex, 0, nColIndex, nLastRow)
    aData = oRange.getDataArray()
    
    For i = 0 To nLastRow
        If VarType(aData(i)(0)) = 8 Then
            sValStr = Trim(aData(i)(0))
        ElseIf IsNumeric(aData(i)(0)) And Not IsEmpty(aData(i)(0)) Then
            sValStr = Format(aData(i)(0), "0")
        Else
            sValStr = ""
        End If
        
        If UCase(sValStr) = UCase(sSearchText) Then
            FindRowInCalc = i
            Exit Function
        End If
    Next i
    
    FindRowInCalc = -1
End Function

Function CountMatchesInCalc(oSheet As Object, nColIndex As Long, sSearchText As String) As Long
    Dim oCursor As Object, nLastRow As Long
    Dim oRange As Object, aData As Variant
    Dim i As Long, sValStr As String, nCount As Long
    
    nCount = 0
    oCursor = oSheet.createCursor()
    oCursor.gotoEndOfUsedArea(False)
    nLastRow = oCursor.RangeAddress.EndRow
    
    If nLastRow >= 0 Then
        oRange = oSheet.getCellRangeByPosition(nColIndex, 0, nColIndex, nLastRow)
        aData = oRange.getDataArray()
        For i = 0 To nLastRow
            If VarType(aData(i)(0)) = 8 Then
                sValStr = Trim(aData(i)(0))
            ElseIf IsNumeric(aData(i)(0)) And Not IsEmpty(aData(i)(0)) Then
                sValStr = Format(aData(i)(0), "0")
            Else
                sValStr = ""
            End If
            If UCase(sValStr) = UCase(sSearchText) Then nCount = nCount + 1
        Next i
    End If
    CountMatchesInCalc = nCount
End Function

Sub ApplyCalcBorders(oSheet As Object, nStartCol As Long, nStartRow As Long, nEndCol As Long, nEndRow As Long)
    On Error Resume Next
    Dim oRange As Object
    Dim aBorder As New com.sun.star.table.BorderLine
    Dim oTableBorder As New com.sun.star.table.TableBorder
    
    oRange = oSheet.getCellRangeByPosition(nStartCol, nStartRow, nEndCol, nEndRow)
    
    aBorder.Color = 0
    aBorder.OuterLineWidth = 30
    
    With oTableBorder
        .TopLine = aBorder
        .IsTopLineValid = True
        .BottomLine = aBorder
        .IsBottomLineValid = True
        .LeftLine = aBorder
        .IsLeftLineValid = True
        .RightLine = aBorder
        .IsRightLineValid = True
        .HorizontalLine = aBorder
        .IsHorizontalLineValid = True
        .VerticalLine = aBorder
        .IsVerticalLineValid = True
    End With
    
    oRange.TableBorder = oTableBorder
End Sub
