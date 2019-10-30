<a name="TableCursor クラス"></a>
### 2.3.47 TableCursor クラス

**Remarks**

テーブル(ListObject)読み込みクラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

- ITableCursorParam クラス
- ICursor クラス

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-06|Ver.1.0.0|新規作成|
|2019-10-28|Ver.1.0.1|クラスのメンバにCreateObject以外表示されないように修正|

**Sample**

```
Dim IC Ad ICursor
Set IC = TableCursor.CreateObject(WS.ListObjects(1))
Do Until IC.Eof
    IC("Item").Value = "XXX" '列ヘッダ名が使える
    IC.MoveNext
Loop
```

---
<a name="コンストラクタ"></a>
#### 2.3.47.1 コンストラクタ

**Syntax**

```
Set return = TableCursor.CreateObject(listobject)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|listobject|必須|Listobject|処理対象のListObject(テーブル)を指定)|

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
#### 2.3.47.2 Eof(ICursor I/F)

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
#### 2.3.47.3 Item(ICursor I/F)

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
<a name="MoveFirst"></a>
#### 2.3.47.4 MoveFirst(ICursor I/F)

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

---
<a name="MoveNext"></a>
#### 2.3.47.5 MoveNext(ICursor I/F)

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
