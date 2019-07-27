### 2.1.1 IConstructor インターフェイス

**Remarks**

コンストラクタを生成するインターフェイス<br>
Core.Constructor 関数と併用する。

**Definition**

```
Public Function Instancing(ByRef Args As Collection) As Object
```

**Sample**
```
 Dim lst As IList
 Set lst = Constructor(New ArrayList, コレクション)

```
