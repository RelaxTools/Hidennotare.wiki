<a name="RangeCursor クラス"></a>
### 2.3.38 RangeCursor クラス

**Remarks**

Range読み込みクラス<br>
指定されたRangeから１行ずつ処理を行う。<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

- IRangeCursorParam クラス
- ICursor クラス

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-06|Ver.1.0.0|新規作成|
|2019-10-28|Ver.1.0.1|クラスのメンバにCreateObject以外表示されないように修正|

**Sample**

```
Dim IC As ICursor
Set IC = RangeCursor.CreateObject(Selection)

Do Until IC.Eof

    Debug.Print IC.Item

    IC.MoveNext
Loop
```

---
<a name="コンストラクタ"></a>
#### 2.3.38.1 コンストラクタ

**Syntax**

```
Set return = RangeCursor.CreateObject(range)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|range|必須|Range|Rangeオブジェクトを指定(UsedRange/Selection等を想定)|

**Return Value**

|Name|Data type|Description|
---|---|---
|return|Object|新しいインスタンス(ICursor)|

**Remarks**

** このクラスはコンストラクタを使用しないと実行できません。**

**Example**

* None

**See also**

* None

---
<a name="Eof"></a>
#### 2.3.38.2 Eof(ICursor I/F)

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
#### 2.3.38.3 Item(ICursor I/F)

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
#### 2.3.38.4 MoveNext(ICursor I/F)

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
#### 2.3.38.5 MoveFirst(ICursor I/F)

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
