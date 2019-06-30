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
Sheet1の内容

![Sheet1の内容](./ICursor.png)

実行結果
```
A1
B1
C1
A2
B2
C2
A3
B3
C3
```