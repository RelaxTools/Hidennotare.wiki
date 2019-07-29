### 2.3.14 SheetIterator クラス

**Remarks**

シート読み込みクラス(Iterator)

**Implements**

* IConstructor
* ICursor

**Sample**

```
 Dim IT As IIterator
 Dim r As Range

 Set IT = Constructor(New SheetIterator, ActiveSheet, 7, "D")

 For Each r In IT

     r("E").Value = "XXX"

 Next
```
