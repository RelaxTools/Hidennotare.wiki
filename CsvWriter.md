<a name="CsvWriter クラス"></a>
### 2.3.11 CsvWriter クラス

**Remarks**

CSV書込みクラス<br>
RFC4180準拠<br>
http://www.kasai.fm/wiki/rfc4180jp
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)
* [IWriter](https://github.com/RelaxTools/Hidennotare/wiki/IWriter)
* [TextWriter](https://github.com/RelaxTools/Hidennotare/wiki/TextWriter)

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-06|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.11.1 コンストラクタ

**Syntax**

```
Set ret = CsvWriter.CreateObject(FileName,
                                 [NewLineCode = NewLineCodeConstants.CRLF],
                                 [Encode = EncodeConstants.CP932],
                                 [Mode = OpenModeConstants.デフォルトOutput],
                                 [Bom = False],
                                 [Delimiter = ","])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|FileName|必須|String|ファイル名を指定|
|NewLineCode|省略可|String|改行コードを指定。<br>デフォルト(CRLF)|
|Encode|省略可|String|文字コードを指定。CP932/UTF8/UTF16LE<br>デフォルトCP932(SJIS)|
|Mode|省略可|OpenModeConstants|Output:上書きモード/Append:追加モード<br>デフォルトOutput|
|Bom|省略可|String|True:付ける/False:付けない<br>デフォルトFalse|
|Delimiter|省略可|String|区切り文字を指定。<br>デフォルト","|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(CsvWriter)|

**Remarks**

** このクラスはコンストラクタを使用しないと実行できません。**

**Example**


```
Dim strFile As String
Dim IW As IWriter

strFile = "C:\Test.csv"

Set IW = CsvWriter.CreateObject(strFile)

IW.Append Array("a", "b", "c")
IW.Flash

```

**See also**

* None

---
<a name="WriteLine"></a>
#### 2.3.11.2 WriteLine

**Syntax**

```
expression.WriteLine(Args)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|StringBulder|CsvWriterオブジェクトを指定します。|
|Args|必須|Variant|行イメージの配列を指定|

**Return Value**

* None

**Remarks**

行追加<br>
行イメージの配列をCSVとして出力します。<br>
明示的に保存する際にはFlushメソッドを呼び出すかインスタンスを終了(Set xxx = Nothing)する必要があります。<br>

**Example**

* None

**See also**

* [CsvWriter.Flush](https://github.com/RelaxTools/Hidennotare/wiki/CsvWriter#Flush)

---
<a name="Flush"></a>
#### 2.3.11.3 Flush

**Syntax**

```
expression.Flush(Args)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|StringBulder|CsvWriterオブジェクトを指定します。|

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
#### 2.3.11.4 GetIWriter(CsvWriter)

**Syntax**

```
Set i/f = obj.GetIWriter()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|i/f|IWriter|IWriter インターフェース(CsvWriter)を返却|

**Remarks**

IWriterインターフェース返却メソッド<br>

**Example**

* None

**See also**

* None
