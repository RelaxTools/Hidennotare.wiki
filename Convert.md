<a name="Convert クラス"></a>
### 2.3.9 Convert クラス

**Remarks**

変換クラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="FromUTF8"></a>
#### 2.3.9.1 FromUTF8(Convert)

**Syntax**

```
ret = Convert.FromUTF8(bytBuf())
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|bytBuf()|必須|byte()|UTF8からString型に変換|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|String型(UTF16LE)|


**Remarks**

Byte型配列(UTF8)からString型(UTF16LE)に変換<br>

**Example**

* None

**See also**

* [Convert.ToUTF8](https://github.com/RelaxTools/Hidennotare/wiki/Convert#ToUTF8)

---
<a name="ToUTF8"></a>
#### 2.3.9.2 ToUTF8(Convert)

**Syntax**

```
ret() = Convert.ToUTF8(strBuf)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|String|UTF8からString型に変換|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Byte()|byte配列(UTF8)|

**Remarks**

String型(UTF16LE)をByte型配列(UTF8)に変換<br>

**Example**

* None

**See also**

* [Convert.FromUTF8](https://github.com/RelaxTools/Hidennotare/wiki/Convert#FromUTF8)

---
<a name="Escape"></a>
#### 2.3.9.3 Escape(Convert)

**Syntax**

```
ret = Convert.Escape(strBuf)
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

* [Convert.Unescape](https://github.com/RelaxTools/Hidennotare/wiki/Convert#Unescape)

---
<a name="Unescape"></a>
#### 2.3.9.4 Unescape(Convert)

**Syntax**

```
ret = Convert.Unescape(strBuf)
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

* [Convert.Escape](https://github.com/RelaxTools/Hidennotare/wiki/Convert#Escape)

---
<a name="ToHiragana"></a>
#### 2.3.9.5 ToHiragana(Convert)

**Syntax**

```
ret = Convert.ToHiragana(strBuf, [flag = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|カタカナからひらがなに変換|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|ひらがなに変換された文字列|

**Remarks**

UNICODE対応ひらがな→カタカナ変換<br>

**Example**

* None

**See also**

* [Convert.ToKatakana](https://github.com/RelaxTools/Hidennotare/wiki/Convert#ToKatakana)

---
<a name="ToKatakana"></a>
#### 2.3.9.6 ToKatakana(Convert)

**Syntax**

```
string = Convert.ToKatakana(strBuf, [flag = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|ひらがなからカタカナに変換|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|カタカナに変換された文字列|

**Remarks**

UNICODE対応ひらがな→カタカナ変換<br>

**Example**

* None

**See also**

* [Convert.ToHiragana](https://github.com/RelaxTools/Hidennotare/wiki/Convert#ToHiragana)
