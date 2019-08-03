<a name="SheetIterator クラス"></a>
### 2.3.41 SheetIterator クラス

**Remarks**

シート読み込みクラス(Iterator)

**Implements**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

**Sample**

```
 Dim IT As IIterator
 Dim r As Range

 Set IT = Constructor(New SheetIterator, ActiveSheet, 7, "D")

 For Each r In IT

     r("E").Value = "XXX"

 Next
```
