Function WriteDate(rowNum As String) As String
ThisWorkbook.Sheets("Sheet1").Range("F" & rowNum).Value = Now
WriteDate = "ok"
End Function
