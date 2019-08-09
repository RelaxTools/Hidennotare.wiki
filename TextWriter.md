<a name="TextWriter クラス"></a>
### 2.3.50 TextWriter クラス

**Remarks**

Textファイル書込みクラス<br>

**Dependent**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)
* [IWriter](https://github.com/RelaxTools/Hidennotare/wiki/IWriter)

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-06|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.50.1 コンストラクタ

**Syntax**

```
Set ret = Constructor(New TextWriter,
                      FileName,
                      [NewLineCode = NewLineCodeConstants.CRLF],
                      [Encode = EncodeConstants.CP932],
                      [Mode = OpenModeConstants.デフォルトOutput],
                      [Bom = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|FileName|必須|String|ファイル名を指定|
|NewLineCode|省略可|String|改行コードを指定。<br>デフォルト(CRLF)|
|Encode|省略可|String|文字コードを指定。CP932/UTF8/UTF16LE<br>デフォルトCP932(SJIS)|
|Mode|省略可|OpenModeConstants|Output:上書きモード/Append:追加モード<br>デフォルトOutput|
|Bom|省略可|String|True:付ける/False:付けない<br>デフォルトFalse|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(TextWriter)|

**Remarks**

** このクラスはコンストラクタを使用しないと実行できません。**

**Example**


```
Dim strFile As String
Dim IW As IWriter

strFile = "C:\Test.txt"

Set IW = Constructor(New TextWriter, strFile)

IW.Append "Hello World!"
IW.Flash

```

**See also**

* None

---
<a name="WriteData"></a>
#### 2.3.50.2 WriteData(IWriter I/F)

**Syntax**

```
expression.WriteData(Args)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|TextWriter|TextWriterオブジェクトを指定します。|
|Args|必須|Variant|テキストを指定|

**Return Value**

* None

**Remarks**

テキストの書込み（改行なし）<br>
指定データをテキストとして出力します。<br>
明示的に保存する際にはFlushメソッドを呼び出すかインスタンスを終了(Set xxx = Nothing)する必要があります。<br>

**Example**

* None

**See also**

* [TextWriter.Flush](https://github.com/RelaxTools/Hidennotare/wiki/TextWriter#Flush)

---
<a name="WriteLine"></a>
#### 2.3.50.3 WriteLine(IWriter I/F)

**Syntax**

```
expression.WriteLine(Args)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|TextWriter|TextWriterオブジェクトを指定します。|
|Args|必須|Variant|テキストを指定|

**Return Value**

* None

**Remarks**

テキストの書込み（改行あり）<br>
指定データをテキストとして出力します（改行あり）。<br>
明示的に保存する際にはFlushメソッドを呼び出すかインスタンスを終了(Set xxx = Nothing)する必要があります。<br>

**Example**

* None

**See also**

* [TextWriter.Flush](https://github.com/RelaxTools/Hidennotare/wiki/TextWriter#Flush)

---
<a name="Flush"></a>
#### 2.3.50.4 Flush(IWriter I/F)

**Syntax**

```
expression.Flush(Args)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|TextWriter|TextWriterオブジェクトを指定します。|

**Return Value**

* None

**Remarks**

強制保存<br>
今までAppendで出力されたデータを強制的に保存します。<br>
インスタンスをモジュールレベルにするなど、長い間Appendしなしなかった場合に確実に保存される保証がありません。<br>
長い間Openしたままにする場合には、定期的にFlushしてください。<br>

**Example**

* None

**See also**

* None

---
<a name="GetIWriter"></a>
#### 2.3.50.5 GetIWriter(TextWriter)

**Syntax**

```
Set i/f = obj.GetIWriter()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|i/f|IWriter|IWriter インターフェース(TextWriter)を返却|

**Remarks**

IWriterインターフェース返却メソッド<br>

**Example**

* None

**See also**

* None
