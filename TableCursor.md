### 2.3.18 TableCursor クラス

**Remarks**

テーブル(ListObject)読み込みクラス

**Implements**

* IConstructor
* ICursor

**Sample**

```
Dim IC Ad ICursor
Set IC = Constructor(New TableCursor, WS.ListObjects(1))
Do Until IC.Eof
    IC("Item").Value = "XXX" '列ヘッダ名が使える
    IC.MoveNext
Loop
```
