### 2.3.3 CharCursor クラス

**Remarks**

カーソル風文字列読み込みクラス<br>
指定された文字列から１文字ずつ処理を行う。<br>

**Implements**

* IConstructor
* ICursor

**Sample**

```
Dim strBuf As String
strBuf ="123"

Dim IC As ICursor
Set IC = Constructor(New CharCursor, strBuf)

Do Until IC.Eof

    Debug.Print IC.Item '1文字

    IC.MoveNext

Loop
```

**Immediate**
```
1
2
3
```
