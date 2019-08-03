<a name="TextReader クラス"></a>
### 2.3.49 TextReader クラス

**Remarks**

TextReaderクラス<br>
一度にメモリに読み込むため、巨大なファイルを読むには向かないファイルサイズ10MB以上非推奨。

**Dependent**

* [IConstructor クラス](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor クラス)
* [IReader クラス](https://github.com/RelaxTools/Hidennotare/wiki/IReader クラス)
* [ICursor クラス](https://github.com/RelaxTools/Hidennotare/wiki/ICursor クラス)

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-06|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.49.1 コンストラクタ

**Syntax**

```
Set IC = Constructor(New TextReader,
                     FileName,
                     [NewLineCode = NewLineCodeConstants.CRLF],
                     [Encode = EncodeConstants.CP932])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|FileName|必須|String|ファイル名を設定|
|NewLineCode|省略可|NewLineCodeConstants|読み取り専用の設定。<br>デフォルトCRLF|
|Encode|省略可|EncodeConstants|Applicationオブジェクト。<br>デフォルトCP932|

**Return Value**

|Name|Data type|Description|
---|---|---
|IC|Object|新しいインスタンス(TextReader)|

**Remarks**

コンストラクタ<br>
With で生成した場合、End With でブックの Close をします。<br>

**Example**

1行ずつ読む場合(ICursorインターフェイス)

```
Dim strFile As String
Dim IC As ICursor

strFile = "C:\Test.txt"

Set IC = Constructor(New TextReader, strFile)

Do Until IC.Eof

    Debug.Print IC.Item
    IC.MoveNext
Loop
```

一気に読む場合(IReaderインターフェイス)

```
Dim strFile As String
Dim IR As IReader

strFile = "C:\Test.txt"

Set IR = Constructor(New TextReader, strFile)

Debug.Print IR.ReadAll '改行を指定した場合は配列、指定しなかった場合は文字列
```

**See also**

* None

---
<a name="一括読み込み"></a>
#### 2.3.49.2 一括読み込み

**Syntax**

```
data = obj.ReadAll
```

**Parameters**

* None

**Return Value**

読み込んだデータを返却。<br>
NewLineCodeで改行を指定した場合、改行コードで分割された配列を返却。
NewLineCodeで改行を指定しなかった場合、文字列を返却。

**Remarks**

一括読み込み<br>
ファイルを一度に読み込みます。<br>

**Example**

* None

**See also**

* None

---
<a name="GetCursor"></a>
#### 2.3.49.3 GetCursor(TextReader)

**Syntax**

```
Set var = expression.GetCursor()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|TextReader|TextReaderインスタンスを指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|ICursor|ICursor I/F を返却|

**Remarks**

TextReaderのメソッドです。<br>
ICursor インターフェースを取得

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="Eof"></a>
#### 2.3.49.4 Eof(ICursor I/F)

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
#### 2.3.49.5 Item(ICursor I/F)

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
#### 2.3.49.6 MoveFirst(ICursor I/F)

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
#### 2.3.49.7 MoveNext(ICursor I/F)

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
