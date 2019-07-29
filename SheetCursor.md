### 2.3.13 LineCursor クラス

**Remarks**

シート読み込みクラス

**Implements**

* IConstructor
* ICursor

**Sample**

```
Set IC = Core.Constructor(New SheetCursor, ActiveSheet, 10, "B")

Do Until IC.Eof

    IC("C").Value = "XXX" 'Range

    IC.MoveNext
Loop
```
