#If VBA7 Then
    Public Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Sub GenerateMLDataset()
    
    Dim minX As Double, maxX As Double
    Dim minY As Double, maxY As Double
    minX = 78.13: maxX = 178.13
    minY = -389.62: maxY = -239.62
    
    Dim boardZ As Double
    boardZ = 8.896
    
    Dim compNames As Variant
    Dim compWidths As Variant
    Dim compHeights As Variant
    
    compNames = Array("MIC25.1", "MIC25.2", "MIC25.3", "Physical Product00213470.1", "SMD220.1", "SMD220.2", "SMD220.3", "SMD220.4", "SMD220.5", "CSDH11.1", "CSDH11.2", "CSDH11.3", "CSDH11.4", "chip.1", "chip.2", "chip.3", "transistor2.1", "transistor2.2", "condensateur.1", "condensateur.2")
    compWidths = Array(7#, 7#, 7#, 40#, 9.2, 9.2, 9.2, 9.2, 9.2, 4.9, 4.9, 4.9, 4.9, 10#, 10#, 10#, 7#, 7#, 6#, 6#)
    compHeights = Array(7#, 7#, 7#, 40#, 9.2, 9.2, 9.2, 9.2, 9.2, 6.86, 6.86, 6.86, 6.86, 25#, 25#, 25#, 12#, 12#, 6#, 6#)
    
    Dim placeOrder As Variant
    placeOrder = Array(3, 13, 14, 15, 4, 5, 6, 7, 8, 16, 17, 0, 1, 2, 18, 19, 9, 10, 11, 12)
    
    Dim clearance As Double
    clearance = 2#
    
    Dim ws As Worksheet
    Set ws = ThisWorkbook.ActiveSheet
    
    ' Écrire les en-têtes uniquement si la ligne 1 est vide
    If ws.Cells(1, 1).Value = "" Then
        ws.Cells(1, 1).Value = "Iteration"
        Dim c As Integer
        For c = LBound(compNames) To UBound(compNames)
            ws.Cells(1, 2 + (c * 2)).Value = compNames(c) & "_X"
            ws.Cells(1, 3 + (c * 2)).Value = compNames(c) & "_Y"
        Next c
    End If
    
    ' Trouver la prochaine ligne vide dans Excel
    Dim nextRow As Integer
    nextRow = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1 ' -4162 = xlUp
    
    Dim CATIA As Object
    Set CATIA = GetObject(, "CATIA.Application")
    
    Dim oProdService As Object
    Set oProdService = CATIA.ActiveEditor.GetService("PLMProductService")
    
    Dim cPLMSimEntities As Object
    Set cPLMSimEntities = oProdService.EditedContent
    
    Dim oRoot As Object
    Set oRoot = cPLMSimEntities.Item(1)
    
    Dim oModel As Object
    On Error Resume Next
    Set oModel = oRoot.Model
    If Err.Number <> 0 Then
        Set oModel = oRoot
        Err.Clear
    End If
    On Error GoTo 0
    
    Dim oInstances As Object
    Set oInstances = oModel.Instances

    Application.StatusBar = "Génération de la configuration n° " & (nextRow - 1)
    ws.Cells(nextRow, 1).Value = nextRow - 1
    
    Dim placedX() As Double, placedY() As Double
    Dim placedW() As Double, placedH() As Double
    ReDim placedX(0 To UBound(compNames))
    ReDim placedY(0 To UBound(compNames))
    ReDim placedW(0 To UBound(compNames))
    ReDim placedH(0 To UBound(compNames))
    
    Dim compMoved As Integer
    compMoved = 0
    
    Dim orderIdx As Integer
    For orderIdx = LBound(placeOrder) To UBound(placeOrder)
        Dim j As Integer
        j = placeOrder(orderIdx)
        Dim targetName As String
        targetName = compNames(j)
        
        Dim i As Integer
        Dim oInst As Object
        Dim found As Boolean
        found = False
        
        For i = 1 To oInstances.Count
            Set oInst = oInstances.Item(i)
            If InStr(1, oInst.Name, targetName, vbTextCompare) > 0 Then
                found = True
                Exit For
            End If
        Next i
        
        If found Then
            Dim matrix(11)
            oInst.Position.GetComponents matrix
            
            Dim w As Double, h As Double
            If Abs(matrix(1)) > 0.5 Then
                w = compHeights(j) + (clearance * 2)
                h = compWidths(j) + (clearance * 2)
            Else
                w = compWidths(j) + (clearance * 2)
                h = compHeights(j) + (clearance * 2)
            End If
            
            Dim newX As Double, newY As Double
            Dim collision As Boolean
            Dim attempts As Integer
            attempts = 0
            
            Do
                collision = False
                newX = minX + (w / 2) + (Rnd * (maxX - minX - w))
                newY = minY + (h / 2) + (Rnd * (maxY - minY - h))
                
                Dim k As Integer
                For k = 0 To compMoved - 1
                    Dim dx As Double, dy As Double
                    dx = Abs(newX - placedX(k))
                    dy = Abs(newY - placedY(k))
                    
                    Dim minDistX As Double, minDistY As Double
                    minDistX = (w + placedW(k)) / 2
                    minDistY = (h + placedH(k)) / 2
                    
                    If (dx < minDistX) And (dy < minDistY) Then
                        collision = True
                        Exit For
                    End If
                Next k
                
                attempts = attempts + 1
                If attempts > 5000 Then
                    MsgBox "Impossible de placer " & oInst.Name & ". La carte est trop remplie !", vbCritical
                    Exit Sub
                End If
            Loop While collision = True
            
            placedX(compMoved) = newX
            placedY(compMoved) = newY
            placedW(compMoved) = w
            placedH(compMoved) = h
            
            ws.Cells(nextRow, 2 + (j * 2)).Value = newX
            ws.Cells(nextRow, 3 + (j * 2)).Value = newY
            
            matrix(9) = newX
            matrix(10) = newY
            matrix(11) = boardZ
            oInst.Position.SetComponents matrix
            
            compMoved = compMoved + 1
        End If
    Next orderIdx
    
    ' Mise à jour visuelle forcée de CATIA
    On Error Resume Next
    CATIA.ActiveWindow.ActiveViewer.Update
    On Error GoTo 0
    
    Application.StatusBar = False
    
    ' Appel de la preuve visuelle dans le 2eme onglet (Optionnel)
    Call DrawDebugLayout(ws, compNames, compWidths, compHeights, minX, maxX, minY, maxY, nextRow)
    
    MsgBox "Configuration n° " & (nextRow - 1) & " générée avec succès !" & vbCrLf & _
           "Vous pouvez maintenant lancer votre simulation manuellement.", vbInformation

End Sub

Sub DrawDebugLayout(ws As Worksheet, names As Variant, widths As Variant, heights As Variant, minX As Double, maxX As Double, minY As Double, maxY As Double, targetRow As Integer)
    ' Cette sous-routine trace les rectangles calculés pour prouver qu'il n'y a pas de collision mathématique
    Dim wsDebug As Worksheet
    On Error Resume Next
    Set wsDebug = ThisWorkbook.Sheets("Preuve_Visuelle")
    If wsDebug Is Nothing Then
        Set wsDebug = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsDebug.Name = "Preuve_Visuelle"
    End If
    On Error GoTo 0
    
    wsDebug.Cells.Clear
    ' Supprimer les formes existantes
    Dim shp As Shape
    For Each shp In wsDebug.Shapes
        shp.Delete
    Next shp
    
    Dim scaleFactor As Double
    scaleFactor = 4 ' Pour agrandir le dessin dans Excel
    
    ' Dessiner la carte
    Dim board As Shape
    Set board = wsDebug.Shapes.AddShape(msoShapeRectangle, 50, 50, (maxX - minX) * scaleFactor, (maxY - minY) * scaleFactor)
    board.Fill.ForeColor.RGB = RGB(200, 200, 200)
    board.TextFrame2.TextRange.Text = "CARTE PCB"
    
    ' Dessiner chaque composant d'après les coordonnées Excel
    Dim j As Integer
    For j = LBound(names) To UBound(names)
        Dim cX As Double, cY As Double
        If ws.Cells(targetRow, 2 + (j * 2)).Value <> "" Then
            cX = CDbl(ws.Cells(targetRow, 2 + (j * 2)).Value)
            cY = CDbl(ws.Cells(targetRow, 3 + (j * 2)).Value)
        Else
            cX = 0
            cY = 0
        End If
        
        If cX <> 0 And cY <> 0 Then
            Dim rectW As Double, rectH As Double
            rectW = widths(j)
            rectH = heights(j)
            
            ' Position relative au coin en haut à gauche de la carte
            Dim drawX As Double, drawY As Double
            drawX = 50 + (cX - minX - (rectW / 2)) * scaleFactor
            drawY = 50 + (maxY - cY - (rectH / 2)) * scaleFactor
            
            Dim compShape As Shape
            Set compShape = wsDebug.Shapes.AddShape(msoShapeRectangle, drawX, drawY, rectW * scaleFactor, rectH * scaleFactor)
            compShape.Fill.ForeColor.RGB = RGB(100, 150, 255)
            compShape.Line.ForeColor.RGB = RGB(0, 0, 0)
            compShape.TextFrame2.TextRange.Text = names(j)
            compShape.TextFrame2.TextRange.Font.Size = 8
        End If
    Next j
End Sub