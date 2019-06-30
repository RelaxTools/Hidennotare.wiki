# ICursor 系コマンドの使い方
```
Sub ICursor_Sample()

    Dim IC As ICursor
    Set IC = Constructor(New SheetCursor, Sheet1, 3, "B")

    Do Until IC.Eof
    
        Debug.Print IC("C")
        Debug.Print IC("D")
        Debug.Print IC("E")
        
        IC.MoveNext
    Loop

End Sub
```