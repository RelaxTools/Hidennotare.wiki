<a name="RegExp クラス"></a>
### 2.3.43 RegExp クラス

**Remarks**

CreateObjectしなくても使える正規表現<br>
VBScript.RegExpをラップしたクラスです。<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [Core](https://github.com/RelaxTools/Hidennotare/wiki/Core)
* [MatchBean](https://github.com/RelaxTools/Hidennotare/wiki/MatchBean)
* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-16|Ver.1.0.0|新規作成|

---
<a name="Test"></a>
#### 2.3.43.1 Test(RegExp)

**Syntax**

```
boolean = RegExp.Test(strText, strExp, [blnIgnoreCase = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|正規表現パターンを指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|マッチ:True / アンマッチ:False|

**Remarks**

文字列の正規表現検索<br>
指定された正規表現文字列を検索し、パターンに一致する文字列が検索されたかどうかを示す<br>
ブール (Boolean) 値を返します。

**Example**

```
If RegExp.Test(strTarget, "[0-9]+") Then
    Debug.Print "Number"
Else
    Debug.Print "Other"
End If
```

**See also**

* [StrSch.Test](https://github.com/RelaxTools/Hidennotare/wiki/StrSch#Test)

---
<a name="Replace"></a>
#### 2.3.43.2 Replace(RegExp)

**Syntax**

```
ret = RegExp.Replace(strText, strExp, strReplace, [blnIgnoreCase = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|正規表現パターンを指定|
|strReplace|必須|String|置換文字列を指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|置換後の文字列|

**Remarks**

文字列の正規表現置換<br>
指定された正規表現文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* [StrSch.Replace](https://github.com/RelaxTools/Hidennotare/wiki/StrSch#Replace)

---
<a name="Execute"></a>
#### 2.3.43.3 Execute(RegExp)

**Syntax**

```
Set ret = RegExp.Execute(strText, strExp, [blnIgnoreCase = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|正規表現パターンを指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Collection<MatchBean>|Collection<MatchBean>を返却|

**Remarks**

文字列の正規表現検索<br>
指定された正規表現文字列を検索し、パターンに一致する文字列が検索されたかどうかを示す<br>
Collectionを返します。

**Example**

```
Dim Col As Collection
Dim m   As MatchBean
Set Col = RegExp.Execute(strTarget, "[0-9]+")

For Each m In Col
    Debug.Print m.Value
    Debug.Print m.Index
    Debug.Print m.Length
Next
```

**See also**

* [StrSch.Execute](https://github.com/RelaxTools/Hidennotare/wiki/StrSch#Execute)

---
<a name="Check"></a>
#### 2.3.43.4 Check(RegExp)

**Syntax**

```
flg = RegExp.Check(strExp)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strExp|必須|String|検索パターンを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|エラー:True/正常:False|

**Remarks**

正規表現のチェック<br>
正規表現をユーザに入力させる場合のチェックに使用<br>
ブール (Boolean) 値を返します。

**Example**

**See also**

* [StrSch.Check](https://github.com/RelaxTools/Hidennotare/wiki/StrSch#Check)

---
<a name="ReplaceShape"></a>
#### 2.3.43.5 ReplaceShape(RegExp)

**Syntax**

```
RegExp.ReplaceShape sh, strText, strExp, strReplace, [blnIgnoreCase = False]
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|sh|必須|Shape|置換を行うShapeを指定|
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|正規表現パターンを指定|
|strReplace|必須|String|置換文字列を指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|

**Return Value**

* None

**Remarks**

ShapeのReplace(書式維持Ver)<br>
指定された正規表現文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* [StrSch.ReplaceShape](https://github.com/RelaxTools/Hidennotare/wiki/StrSch#ReplaceShape)

---
<a name="ReplaceRange"></a>
#### 2.3.43.6 ReplaceRange(RegExp)

**Syntax**

```
RegExp.ReplaceRange rng, strText, strExp, strReplace, [blnIgnoreCase = False]
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|rng|必須|Range|置換を行うRangeを指定|
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|正規表現パターンを指定|
|strReplace|必須|String|置換文字列を指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|

**Return Value**

* None

**Remarks**

RangeのReplace(書式維持Ver)<br>
指定された正規表現文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* [StrSch.ReplaceRange](https://github.com/RelaxTools/Hidennotare/wiki/StrSch#ReplaceRange)
