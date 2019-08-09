<a name="SheetCursor クラス"></a>
### 2.3.40 SheetCursor クラス

**Remarks**

シート読み込みクラス

**Implements**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

**Sample**

```
Set IC = Constructor(New SheetCursor, ActiveSheet, 10, "B")

Do Until IC.Eof

    IC("C").Value = "XXX" 'Range

    IC.MoveNext
Loop
```

---
<a name="コンストラクタ"></a>
#### 2.3.40.1 コンストラクタ

**Syntax**

```
Set return = Constructor(New SheetCursor,
                         worksheet,
                         StartRow/Column,
                         EOF Row/Column,
                         [Direction = DirectionDown],
                         [EOF String = ""])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|worksheet|必須|Worksheet|処理対象のワークシートを指定)|
|StartRow/Column|必須|Variant|処理対象データが最初の行または列を指定(列の場合にはアルファベットで指定可能)|
|EOF Row/Column|必須|Variant|処理対象の終了を判定する列または行を指定(列の場合にはアルファベットで指定可能)|
|Direction|省略可|SheetCursorConstants|処理を行う方向。下向き:DirectionDown/右向き:DirectionRightデフォルト:DirectionDown|
|EOF String|省略可|String|終了判定する文字列。デフォルト""|

**Return Value**

|Name|Data type|Description|
---|---|---
|return|Object|新しいインスタンス(SheetCursor)|

**Remarks**

** このクラスはコンストラクタを使用しないと実行できません。**

**Example**

* None

**See also**

* None

---
<a name="GetCursor"></a>
#### 2.3.40.2 GetCursor(SheetCursor)

**Syntax**

```
Set var = expression.GetCursor()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|SheetCursor|SheetCursorインスタンスを指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|ICursor|ICursor I/F を返却|

**Remarks**

SheetCursorのメソッドです。<br>
ICursor インターフェースを取得

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="Eof"></a>
#### 2.3.40.3 Eof(ICursor I/F)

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
#### 2.3.40.4 Item(ICursor I/F)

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
#### 2.3.40.5 MoveFirst(ICursor I/F)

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
#### 2.3.40.6 MoveNext(ICursor I/F)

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
