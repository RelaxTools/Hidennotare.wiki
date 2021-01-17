<a name="CsvReader クラス"></a>
### 2.3.4 CsvReader クラス

**Remarks**

CSV読込クラス<br>
RFC4180準拠<br>
http://www.kasai.fm/wiki/rfc4180jp<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [IReader](https://github.com/RelaxTools/Hidennotare/wiki/IReader)
* [ICsvReaderParam](https://github.com/RelaxTools/Hidennotare/wiki/ICsvReaderParam)
* [TextReader](https://github.com/RelaxTools/Hidennotare/wiki/TextReader)

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-06|Ver.1.0.0|新規作成|
|2019-10-28|Ver.1.0.1|クラスのメンバにNewInstance以外表示されないように修正|

---
<a name="コンストラクタ"></a>
#### 2.3.4.1 コンストラクタ

**Syntax**

```
Set ret = CsvReader.NewInstance(
                    FileName,
                    [NewLineCode = NewLineCodeConstants.CRLF],
                    [Encode = EncodeConstants.CP932],
                    [Delimiter = ","],
                    [Quotation = False],)
                    [Header = False],)
                    [Skip = 0])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|FileName|必須|String|ファイル名を指定|
|NewLineCode|省略可|String|改行コードを指定。<br>デフォルト(CRLF)|
|Encode|省略可|String|文字コードを指定。<br>デフォルトCP932(SJIS)|
|Delimiter|省略可|String|区切り文字を指定。<br>デフォルト","|
|Quotation|省略可|Boolean|コーテーションの有無を指定。<br>デフォルトFalse|
|Header|省略可|Boolean|ヘッダの有無を指定。指定すると列名が使える<br>デフォルトFalse|
|Skip|省略可|long|先頭から指定行分行をスキップする<br>デフォルト0|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(ICursor)|

**Remarks**

**このクラスはコンストラクタを使用しないと実行できません。**

**Example**

1行ずつ読む場合(ICursorインターフェイス)

```
Dim strFile As String
Dim IC As ICursor

strFile = "C:\Test.csv"

Set IC = CsvReader.NewInstance(strFile)

Do Until IC.Eof

    Debug.Print IC.Item(1) '1列目
    IC.MoveNext
Loop
```

一気に読む場合(IReaderインターフェイス)

```
Dim strFile As String
Dim IR As IReader

strFile = "C:\Test.csv"

Set IR = CsvReader.NewInstance(strFile)

Debug.Print IR.ReadAll '改行を指定した場合は配列、指定しなかった場合は文字列
```

**See also**

* None

---
<a name="ReadAll"></a>
#### 2.3.4.2 ReadAll(IReader I/F)

**Syntax**

```
set ret = expression.ReadAll
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|CsvReader|CsvReaderのインスタンスを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Collection|読み込んだデータを返却|

**Remarks**

一括読み込み<br>
ファイルを一度に読み込みます。<br>

**Example**

* None

**See also**

* None

---
<a name="Eof"></a>
#### 2.3.4.3 Eof(ICursor I/F)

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
#### 2.3.4.4 Item(ICursor I/F)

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
#### 2.3.4.5 MoveFirst(ICursor I/F)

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
#### 2.3.4.6 MoveNext(ICursor I/F)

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
