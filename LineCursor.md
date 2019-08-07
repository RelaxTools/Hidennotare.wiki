<a name="LineCursor クラス"></a>
### 2.3.17 LineCursor クラス

**Remarks**

カーソル風配列読み込みクラス<br>
指定された配列から１アイテムずつ処理を行う。<br>

**Implements**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

**Sample**

```
Dim arr As Valiant
arr = Array("1","2","3")

Dim IC As ICursor
Set IC = Constructor(New LineCursor, arr)

Do Until IC.Eof

    Debug.Print IC.Item 'コレクションの要素

    IC.MoveNext
Loop
```

**Immediate**
```
1
2
3
```

---
<a name="コンストラクタ"></a>
#### 2.3.17.1 コンストラクタ

**Syntax**

```
Set Return = Constructor(New LineCursor, Array)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Array|必須|String()|２次元の配列を指定(たとえばCRLFで区切られた文字列をSplitしたものを想定)|

**Return Value**

|Name|Data type|Description|
---|---|---
|Return|Object|新しいインスタンス(LineCursor)|

**Remarks**

** このクラスはコンストラクタを使用しないと実行できません。**

**Example**

* None

**See also**

* None

---
<a name="GetCursor"></a>
#### 2.3.17.2 GetCursor(LineCursor)

**Syntax**

```
Set var = expression.GetCursor()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|LineCursor|LineCursorを指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|ICursor|ICursor I/F を返却|

**Remarks**

ICursor インターフェースを取得

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="Eof"></a>
#### 2.3.17.3 Eof(ICursor I/F)

**Syntax**

```
var = expression.Eof()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Boolean|カーソルが終了:True / カーソルが終了していない:False|

**Remarks**

ICursor I/F のプロパティです。<br>
ICursor の Eof プロパティを取得。カーソルの終了を検出します。

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="Item"></a>
#### 2.3.17.4 Item(ICursor I/F)

**Syntax**

```
var = expression.Item()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Variant|カーソル位置の内容を取得します。|

**Remarks**

ICursor I/F のプロパティです。<br>
ICursor の Item プロパティを取得。現在行の内容を取得します。

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="MoveNext"></a>
#### 2.3.17.5 MoveNext(ICursor I/F)

**Syntax**

```
expression.MoveNext()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

* None

**Remarks**

ICursor I/F のメソッドです。<br>
カーソル位置を次に移動します。

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="MoveFirst"></a>
#### 2.3.17.6 MoveFirst(ICursor I/F)

**Syntax**

```
expression.MoveFirst()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

* None

**Remarks**

ICursor I/F のメソッドです。<br>
カーソル位置の初期化を行います。

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
