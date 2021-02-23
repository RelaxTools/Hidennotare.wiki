<a name="ICursor インターフェイス"></a>
### 2.2.9 ICursor インターフェイス

**Remarks**

SheetCursor, TableCursor, CharCursor等 Cursor 系の動作を定義したインターフェイス<br>
コントロールブレイク　アルゴリズムに向く。

**Definition**

```
Public Property Get Eof() As Boolean
Public Sub MoveFirst()
Public Sub MoveNext()
Public Property Get Item(Optional ByVal opt As Variant) As Variant
    'Attribute Item.VB_UserMemId = 0
```

**Sample**
```
Dim IC as ICursor

Set IC = TableCursor.NewInstance(WS.ListObjects(1))

Do Until IC.Eof

    Debug.Print IC

    IC.MoveNext
Loop
```
