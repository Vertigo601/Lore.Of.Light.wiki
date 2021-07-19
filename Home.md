Welcome to the Lore.Of.Light wiki!

Public Sub RefreshAllQueries()

' Macro refreshes all queries in current workbook.

    Dim Sheet As Worksheet
    Dim Table As ListObject

        For Each Sheet In ThisWorkbook.Worksheets
            
            For Each Table In Sheet.ListObjects
    
                Table.QueryTable.Refresh BackgroundQuery:=False
    
            Next Table
            
        Next Sheet

End Sub