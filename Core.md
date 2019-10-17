<a name="Core クラス"></a>
### 2.3.9 Core クラス

**Remarks**

Coreクラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**
基本的な機能を保有する。<br>

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="TryUbound"></a>
#### 2.3.9.1 TryUbound

**Syntax**

```
flg = Core.TryUBound(ary, idx, [dimension = 1])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|ary|必須|Variant|チェックをする配列を指定|
|idx|必須|Long|配列の上限を返却する変数を指定|
|dimension|省略可|Long|省略時１（次元）。テストする次元数を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|正常:True / エラー:False|

**Remarks**

エラー検知付きUBound<br>
テストする配列が１次元の場合に２次元の上限を求めようとすると実行時エラーになる。<br>
そのためエラー検知可能なUboundとして作成。エラーの場合には False が返却される。

**Example**

**See also**

* [Core.TryLBound](https://github.com/RelaxTools/Hidennotare/wiki/Core#TryLBound)

---
<a name="TryLBound"></a>
#### 2.3.9.2 TryLBound

**Syntax**

```
flg = Core.TryLBound(ary, idx, [dimension = 1])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|ary|必須|Variant|チェックをする配列を指定|
|idx|必須|Long|配列の下限を返却する変数を指定|
|dimension|省略可|Long|省略時１（次元）。テストする次元数を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|正常:True / エラー:False|

**Remarks**

エラー検知付きUBound<br>
テストする配列が１次元の場合に２次元の下限を求めようとすると実行時エラーになる。<br>
そのためエラー検知可能なUboundとして作成。エラーの場合には False が返却される。

**Example**

**See also**

* [Core.TryUBound](https://github.com/RelaxTools/Hidennotare/wiki/Core#TryUBound)

---
<a name="Escape"></a>
#### 2.3.9.3 Escape(Core)

**Syntax**

```
ret = Core.Escape(strBuf)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|String|制御文字をエスケープする文字列を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|エスケープ後の文字列|

**Remarks**

文字列のエスケープ（正規表現）<br>

**Example**

* None

**See also**

* [Core.Unescape](https://github.com/RelaxTools/Hidennotare/wiki/Core#Unescape)

---
<a name="Unescape"></a>
#### 2.3.9.4 Unescape(Core)

**Syntax**

```
ret = Core.Unescape(strBuf)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|String|アンエスケープする文字列を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|アンエスケープ後の文字列|

**Remarks**

文字列のアンエスケープ（正規表現）<br>

**Example**

* None

**See also**

* [Core.Escape](https://github.com/RelaxTools/Hidennotare/wiki/Core#Escape)
