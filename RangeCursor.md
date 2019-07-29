### 2.3.11 RangeCursor クラス

**Remarks**

Range読み込みクラス<br>
指定されたRangeから１アイテムずつ処理を行う。<br>

**Implements**

* IConstructor
* ICursor

**Sample**

```
Dim IC As ICursor
Set IC = Constructor(New RangeCursor, Selection)

Do Until IC.Eof

    Debug.Print IC.Item

    IC.MoveNext
Loop
```
