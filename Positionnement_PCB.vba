Sub ApplyOptimizedLayout()

    Dim filePath As String
    filePath = Application.GetOpenFilename("CSV Files (*.csv), *.csv", , "Sélectionnez le fichier OPTIMAL_PCB_LAYOUT.csv")
    If filePath = "Faux" Then Exit Sub
    

    Dim fileNo As Integer
    fileNo = FreeFile
    Open filePath For Input As #fileNo
    Dim fileContent As String
    fileContent = Input$(LOF(fileNo), fileNo)
    Close #fileNo
    

    fileContent = Replace(fileContent, vbCrLf, vbLf)
    fileContent = Replace(fileContent, vbCr, vbLf)
    
    Dim lines() As String
    lines = Split(fileContent, vbLf)
    
    Dim headerLine As String
    Dim dataLine As String
    headerLine = lines(0)
    dataLine = lines(1)
    
    Dim headers() As String
    Dim values() As String
    headers = Split(headerLine, ",")
    values = Split(dataLine, ",")
    

    Dim CATIA As Object
    Set CATIA = GetObject(, "CATIA.Application")
    Dim oProdService As Object
    Set oProdService = CATIA.ActiveEditor.GetService("PLMProductService")
    Dim oRoot As Object
    Set oRoot = oProdService.EditedContent.Item(1)
    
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
    

    Dim i As Integer
    For i = 0 To UBound(headers)
        If Right(headers(i), 2) = "_X" Then
            Dim compName As String
            compName = Left(headers(i), Len(headers(i)) - 2)
            

            Dim newX As Double, newY As Double
            newX = Val(values(i))
            
            Dim j As Integer
            For j = 0 To UBound(headers)
                If headers(j) = compName & "_Y" Then
                    newY = Val(values(j))
                    Exit For
                End If
            Next j
            

            Dim k As Integer
            For k = 1 To oInstances.Count
                Dim oInst As Object
                Set oInst = oInstances.Item(k)
                If InStr(1, oInst.Name, compName, vbTextCompare) > 0 Then
                    Dim matrix(11)
                    oInst.Position.GetComponents matrix
                    matrix(9) = newX
                    matrix(10) = newY
                    oInst.Position.SetComponents matrix
                    Exit For
                End If
            Next k
        End If
    Next i
    

    CATIA.ActiveWindow.ActiveViewer.Update
End Sub
