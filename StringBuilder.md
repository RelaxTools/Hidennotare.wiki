<a name="StringBuilder クラス"></a>
### 2.3.44 StringBuilder クラス

**Remarks**

文字列連結クラス

**Implements**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)

**Sample**

```
Dim SB As StringBuilder
Set SB = New StringBuilder

SB.Append "A"
SB.Append "B"
SB.Append "C"

Debug.Print SB.ToString
```

---
<a name="コンストラクタ"></a>
#### 2.3.44.1 コンストラクタ

**Syntax**

```
Set IC = Constructor(New StringBuilder, Number)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Number|必須|Long|初期配列サイズを指定。デフォルト25|

**Return Value**

|Name|Data type|Description|
---|---|---
|IC|Object|新しいインスタンス(StringBuilder)|

**Remarks**

コンストラクタ<br>
初期の配列数を指定。大量データの場合に事前に指定すると効率が良い<br>

**Example**

```
Dim SB As StringBuilder

Set SB = Constructor(New StringBuilder, 3000)

For i = 1 To 3000

    SB.Append i

Next
```

**See also**

* None

---
<a name="Clear"></a>
#### 2.3.44.2 Clear(StringBuilder)

**Syntax**

```
expression.Clear()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|StringBulder|StringBuilderオブジェクトを指定します。|

**Return Value**

* None

**Remarks**

クリアメソッド<br>
文字列バッファをクリアします。<br>

**Example**

* None

**See also**

* None

---
<a name="Append"></a>
#### 2.3.44.3 Append(StringBuilder)

**Syntax**

```
expression.Append(strBuf, [quotation = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|StringBulder|StringBuilderオブジェクトを指定します。|
|strBuf|必須|String|連結を行う文字列を指定します。|
|quotation|省略可|Boolean|Trueの場合、ダブルコーテーションを付加する。デフォルトFalse|

**Return Value**

* None

**Remarks**

文字列を追加するメソッドです。<br>
第２引数をTrueにするとダブルコーテーションで囲みます。

**Example**

半角0～9以外の文字列だったらダブルコーテーションで囲みます。

```
Dim SB As StringBuilder
Dim strBuf As String

Set SB = New StringBuilder

strBuf = "A"

SB.Append strBuf, Not RegExp.Test(strBuf, "[0-9]+")
Debug.Print SB.ToString

```

結果

```
"A"

```

**See also**

* None

---
<a name="ToString"></a>
#### 2.3.44.4 ToString(StringBuilder)

**Syntax**

```
var = expression.ToString([Delimiter = "", Header = "", Footer= ""])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|StringBulder|StringBuilderオブジェクトを指定します。|
|Delimiter|省略可|String|連結を行う際のデリミタを指定しますデフォルト""|
|Header|省略可|String|最初に連結する文字列を指定しますデフォルト""|
|Footer|省略可|String|連最後に連結する文字列を指定しますデフォルト""|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|String|連結後の文字列|

**Remarks**

文字列変換メソッドです。<br>
デリミタ、ヘッダ、フッタを指定可能です。<br>

**Example**

```
Dim SB As StringBuilder
Set SB = New StringBuilder

SB.Append "A"
SB.Append "B"
SB.Append "C"

Debug.Print SB.ToString

```

結果

```
ABC

```

```
Dim SB As StringBuilder
Set SB = New StringBuilder

SB.Append "A"
SB.Append "B"
SB.Append "C"

Debug.Print SB.ToString(",","[","]")

```

結果

```
[A,B,C]

```

**See also**

* None

---
<a name="ToArray"></a>
#### 2.3.44.5 ToArray(StringBuilder)

**Syntax**

```
var = expression.ToArray()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|expression|必須|StringBulder|StringBuilderオブジェクトを指定します。|
|var|String|変換後の配列|

**Remarks**

配列変換メソッド<br>

**Example**

```
Dim SB As StringBuilder
Set SB = New StringBuilder

SB.Append "A"
SB.Append "B"
SB.Append "C"

Debug.Print SB.ToArray(1)

```

結果

```
B

```

**See also**

* None

---
<a name="Length"></a>
#### 2.3.44.6 Length(StringBuilder)

**Syntax**

```
var = expression.Length()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|expression|必須|StringBulder|StringBuilderオブジェクトを指定します。|
|var|Long|文字数を返却|

**Remarks**

文字数取得プロパティ<br>

**Example**

```
Dim SB As StringBuilder
Set SB = New StringBuilder

SB.Append "A"
SB.Append "B"
SB.Append "C"

Debug.Print SB.Length

```

結果

```
3

```

**See also**

* None

---
<a name="Replace"></a>
#### 2.3.44.7 Replace(StringBuilder)

**Syntax**

```
expression.Replace(strFind, strReplace)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|StringBulder|StringBuilderオブジェクトを指定します。|
|strFind|必須|String|置換前の文字列|
|strReplace|必須|String|置換後の文字列|

**Return Value**

* None

**Remarks**

置換メソッド<br>

**Example**

```
Dim SB As StringBuilder
Set SB = New StringBuilder

SB.Append "A"
SB.Append "B"
SB.Replace "B", "C"

Debug.Print SB.ToString

```

結果

```
AC

```

**See also**

* None
