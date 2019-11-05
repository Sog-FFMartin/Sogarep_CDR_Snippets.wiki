``Function GetPar(sKey as String)`
   
   `Dim ws as Worksheet: Set ws = ThisWorkbook.Sheets("Parameters")`
   `Dim i as Integer: i = 2`

   `Do Until ws.Cells(i,1) = vbNullString`
      `If ws.Cells(i,1) = sKey Then`
         `GetPar = ws.Cells(i,2)`
         `Exit Function`
      `End If`
      `i = i + 1`
   `Loop`

   `MsgBox("Le paramètre [" & skey & "] n'existe pas")`

`End Function``