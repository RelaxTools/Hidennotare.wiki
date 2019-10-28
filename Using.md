<a name="Using クラス"></a>
### 2.3.53 Using クラス

**Remarks**

開始／終了(With～End With)管理クラス<br>
コンストラクタに指定されたオブジェクトのIUsing I/F を呼び出す。<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [IUsing](https://github.com/RelaxTools/Hidennotare/wiki/IUsing)
* [IUsingParam](https://github.com/RelaxTools/Hidennotare/wiki/IUsingParam)
* [IUsingArgs](https://github.com/RelaxTools/Hidennotare/wiki/IUsingArgs)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="Args"></a>
#### 2.3.53.1 Args(IUsingArgs I/F)

**Syntax**

```
Set col = obj.Args()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|col|Collection|引数に渡されたオブジェクトのコレクション|

**Remarks**

CreteObjectに指定したオブジェクトを参照するためのコレクション<br>
Collectionなので1開始です。<br>

**Example**

* None

**See also**

* None
