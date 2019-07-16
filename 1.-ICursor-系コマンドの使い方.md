### ICursor 系のクラス
* CharCursor
* CollectionCursor
* LineCursor
* RangeCursor
* SheetCursor
* TableCursor

### サンプルコードの内容(SheetCursor)

```
Sub ICursor_Sample()

    'ICursor インターフェースを使用する
    Dim IC As ICursor

    '３行目から↓に向かって読む。
    'B列が空文字列("")になったら終了。
    Set IC = Constructor(New SheetCursor, Sheet1, 3, "B") 

    Do Until IC.Eof

        '引数は列を表す文字か列番号を指定する。
        'IC.Item("C").Value でも IC.Item(3).Value でも良い。Rangeを返却。     
        Debug.Print IC("C")
        Debug.Print IC("D")
        Debug.Print IC("E")
        
        IC.MoveNext
    Loop

End Sub
```
### Sheet1の内容

![Sheet1の内容](./image/ICursor.png)

### 実行結果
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