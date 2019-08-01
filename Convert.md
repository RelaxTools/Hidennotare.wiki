### 2.3.6 Convert クラス

**Remarks**

変換クラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* StringBuilder
* Message

---
#### 2.3.6.1 FromUTF8(Convert)

**Syntax**

```
string = Convert.FromUTF8(bytBuf())
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|bytBuf()|必須|byte()|UTF8からString型に変換|

**Return Value**

String型(UTF16LE)

**Remarks**

Byte型配列(UTF8)からString型(UTF16LE)に変換<br>

**Example**

* None

**See also**

* Convert.ToUTF8

---
#### 2.3.6.2 ToUTF8(Convert)

**Syntax**

```
byte() = Convert.ToUTF8(strBuf)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|String|UTF8からString型に変換|

**Return Value**

byte配列(UTF8)

**Remarks**

String型(UTF16LE)をByte型配列(UTF8)に変換<br>

**Example**

* None

**See also**

* Convert.FromUTF8

---
#### 2.3.6.3 Escape(Convert)

**Syntax**

```
string = Convert.Escape(strBuf)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|String|制御文字をエスケープする文字列を指定|

**Return Value**

エスケープ後の文字列

**Remarks**

文字列のエスケープ（正規表現）<br>

**Example**

* None

**See also**

* Convert.Unescape

---
#### 2.3.6.4 Unescape(Convert)

**Syntax**

```
string = Convert.Unescape(strBuf)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|String|アンエスケープする文字列を指定|

**Return Value**

アンエスケープ後の文字列

**Remarks**

文字列のアンエスケープ（正規表現）<br>

**Example**

* None

**See also**

* Convert.Escape

---
#### 2.3.6.5 ToHiragana(Convert)

**Syntax**

```
string = Convert.ToHiragana(strBuf, [flag = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|カタカナからひらがなに変換|

**Return Value**

ひらがなに変換された文字列

**Remarks**

UNICODE対応ひらがな→カタカナ変換<br>

**Example**

* None

**See also**

* Convert.ToKatakana

---
#### 2.3.6.6 ToKatakana(Convert)

**Syntax**

```
string = Convert.ToKatakana(strBuf, [flag = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|ひらがなからカタカナに変換|

**Return Value**

カタカナに変換された文字列

**Remarks**

UNICODE対応ひらがな→カタカナ変換<br>

**Example**

* None

**See also**

* Convert.ToHiragana
