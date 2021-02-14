<a name="StringUtils クラス"></a>
### 2.3.47 StringUtils クラス

**Remarks**

文字列連結クラス
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="FromUTF8"></a>
#### 2.3.47.1 FromUTF8(StringUtils)

**Syntax**

```
ret = StringUtils.FromUTF8(bytBuf())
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

* [StringUtils.ToUTF8](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#ToUTF8)

---
<a name="ToUTF8"></a>
#### 2.3.47.2 ToUTF8(StringUtils)

**Syntax**

```
ret() = StringUtils.ToUTF8(strBuf)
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

* [StringUtils.FromUTF8](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#FromUTF8)

---
<a name="ToHiragana"></a>
#### 2.3.47.3 ToHiragana(StringUtils)

**Syntax**

```
ret = StringUtils.ToHiragana(strBuf, [flag = False])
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

* [StringUtils.ToKatakana](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#ToKatakana)

---
<a name="ToKatakana"></a>
#### 2.3.47.4 ToKatakana(StringUtils)

**Syntax**

```
string = StringUtils.ToKatakana(strBuf, [flag = False])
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

* [StringUtils.ToHiragana](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#ToHiragana)

---
<a name="LenEx"></a>
#### 2.3.47.5 LenEx(StringUtils)

**Syntax**

```
length = StringUtils.LenEx(strBuf)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|文字数を検査する文字列を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|length|Long|文字数(サロゲートペアを考慮)|

**Remarks**

サロゲートペア対応Len<br>

**Example**

* None

---
<a name="TrimEx"></a>
#### 2.3.47.6 TrimEx(StringUtils)

**Syntax**

```
ret = StringUtils.TrimEx(strBuf)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
strBuf|必須|文字列|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|左右の空白（全角も含む）を削除した文字列|

**Remarks**

全角対応トリム<br>

**Example**

* None

**See also**

* [StringUtils.ToHiragana](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#ToHiragana)

---
<a name="StartsWith"></a>
#### 2.3.47.7 StartsWith(StringUtils)

**Syntax**

```
ret = StringUtils.StartsWith(string, start)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
string|必須|検査文字列を設定|
start|必須|開始文字列を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Boolean|指定した文字列で始まる場合True|

**Remarks**

開始文字列の判定<br>

**Example**

* None

---
<a name="EndsWith"></a>
#### 2.3.47.8 EndsWith(StringUtils)

**Syntax**

```
ret = StringUtils.StartsWith(string, start)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
string|必須|検査文字列を設定|
start|必須|終了文字列を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Boolean|指定した文字列で終わる場合True|

**Remarks**

終了文字列の判定<br>

**Example**

* None

---
<a name="Escape"></a>
#### 2.3.47.9 Escape(StringUtils)

**Syntax**

```
ret = StringUtils.Escape(strBuf)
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

* [Core.Unescape](https://github.com/RelaxTools/Hidennotare/wiki/Core#Unescape)

---
<a name="Unescape"></a>
#### 2.3.47.10 Unescape(StringUtils)

**Syntax**

```
ret = StringUtils.Unescape(strBuf)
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

* [Core.Escape](https://github.com/RelaxTools/Hidennotare/wiki/Core#Escape)

---
<a name="UByte"></a>
#### 2.3.47.11 UByte(StringUtils)

**Syntax**

```
ret = StringUtils.UByte(value)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
value|必須|Long|16bitの文字コード|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|上位8ビットを返却|

**Remarks**

上位8ビットを返却<br>

**Example**

* None

**See also**

* [StringUtils.LByte](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#LByte)

---
<a name="LByte"></a>
#### 2.3.47.12 LByte(StringUtils)

**Syntax**

```
ret = StringUtils.LByte(value)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
value|必須|Long|16bitの文字コード|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|下位8ビットを返却|

**Remarks**

下位8ビットを返却<br>

**Example**

* None

**See also**

* [StringUtils.UByte](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#UByte)

---
<a name="LShift"></a>
#### 2.3.47.13 LShift(StringUtils)

**Syntax**

```
ret = StringUtils.LShift(value, digit)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
value|必須|Long|16～32bitの文字コード|
digit|必須|Long|左シフトする桁数|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|シフト結果|

**Remarks**

左シフト<br>

**Example**

* None

**See also**

* [StringUtils.RShift](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#RShift)

---
<a name="RShift"></a>
#### 2.3.47.14 RShift(StringUtils)

**Syntax**

```
ret = StringUtils.RShift(value, digit)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
value|必須|Long|16～32bitの文字コード|
digit|必須|Long|右シフトする桁数|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|シフト結果|

**Remarks**

右シフト<br>

**Example**

* None

**See also**

* [StringUtils.LShift](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils#LShift)
