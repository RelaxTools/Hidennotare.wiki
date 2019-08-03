<a name="StdSch クラス"></a>
### 2.3.44 StdSch クラス

**Remarks**

文字列検索<br>
正規表現検索と互換性を持つ検索クラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [MatchBean クラス](https://github.com/RelaxTools/Hidennotare/wiki/MatchBean クラス)

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-16|Ver.1.0.0|新規作成|

---
<a name="Test"></a>
#### 2.3.44.1 Test(StdSch)

**Syntax**

```
flg = StdSch.Test(strText,
                  strExp,
                  [blnIgnoreCase = False],
                  [blnMatchByte = False],
                  [blnWhole = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|検索パターンを指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|
|blnMatchByte|省略可|Boolean|全角と半角を区別しない場合はTrue、デフォルト値はFalse|
|blnWhole|省略可|Boolean|完全一致の場合True、部分一致の場合はFalse、デフォルト値はFalse|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|マッチ:True / アンマッチ:False|

**Remarks**

文字列の検索<br>
指定された文字列を検索し、パターンに一致する文字列が検索されたかどうかを示す<br>
ブール (Boolean) 値を返します。

**Example**

**See also**

* [RegExp.Test](https://github.com/RelaxTools/Hidennotare/wiki/RegExp#Test)

---
<a name="Replace"></a>
#### 2.3.44.2 Replace(StdSch)

**Syntax**

```
ret = StdSch.Replace(strText,
                     strExp,
                     strReplace,
                     [blnIgnoreCase = False],
                     [blnMatchByte = False],
                     [blnWhole = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|検索パターンを指定|
|strReplace|必須|String|置換文字列を指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|
|blnMatchByte|省略可|Boolean|全角と半角を区別しない場合はTrue、デフォルト値はFalse|
|blnWhole|省略可|Boolean|完全一致の場合True、部分一致の場合はFalse、デフォルト値はFalse|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|置換後の文字列|

**Remarks**

文字列の置換<br>
指定された文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* [RegExp.Replace](https://github.com/RelaxTools/Hidennotare/wiki/RegExp#Replace)

---
<a name="Execute"></a>
#### 2.3.44.3 Execute(StdSch)

**Syntax**

```
Set ret = StdSch.Execute(strText,
                         strExp,
                         [blnIgnoreCase = False],
                         [blnMatchByte = False],
                         [blnWhole = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|パターンを指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|
|blnMatchByte|省略可|Boolean|全角と半角を区別しない場合はTrue、デフォルト値はFalse|
|blnWhole|省略可|Boolean|完全一致の場合True、部分一致の場合はFalse、デフォルト値はFalse|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Collection<MatchBean>|Collection<MatchBean>を返却|

**Remarks**

文字列の検索<br>
指定された文字列を検索し、パターンに一致する文字列が検索されたかどうかを示す<br>
Collectionを返します。

**Example**

* None

**See also**

* [StdSch.Execute](https://github.com/RelaxTools/Hidennotare/wiki/StdSch#Execute)

---
<a name="Check"></a>
#### 2.3.44.4 Check(StdSch)

**Syntax**

```
flg = StdSch.Check(strExp)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strExp|必須|String|検索パターンを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|常にTrueを返却|

**Remarks**

検索文字列のチェック<br>
正規表現(RegExp.Check)との互換性のためのメソッド<br>
ブール (Boolean) 値を返します。

**Example**

**See also**

* [RegExp.Test](https://github.com/RelaxTools/Hidennotare/wiki/RegExp#Test)

---
<a name="ReplaceShape"></a>
#### 2.3.44.5 ReplaceShape(StdSch)

**Syntax**

```
StdSch.ReplaceShape sh,
                    strText,
                    strExp,
                    strReplace,
                    [blnIgnoreCase = False],
                    [blnMatchByte = False],
                    [blnWhole = False]
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|sh|必須|Shape|置換するShepeを指定|
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|検索パターンを指定|
|strReplace|必須|String|置換文字列を指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|
|blnMatchByte|省略可|Boolean|全角と半角を区別しない場合はTrue、デフォルト値はFalse|
|blnWhole|省略可|Boolean|完全一致の場合True、部分一致の場合はFalse、デフォルト値はFalse|

**Return Value**

* None

**Remarks**

ShapeのReplace(書式維持Ver)<br>
指定された文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* [RegExp.ReplaceShape](https://github.com/RelaxTools/Hidennotare/wiki/RegExp#ReplaceShape)

---
<a name="ReplaceRange"></a>
#### 2.3.44.6 ReplaceRange(StdSch)

**Syntax**

```
StdSch.ReplaceRange rng,
                    strText,
                    strExp,
                    strReplace,
                    [blnIgnoreCase = False],
                    [blnMatchByte = False],
                    [blnWhole = False]
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|rng|必須|Range|置換するRangeを指定|
|strText|必須|String|検索ターゲットの文字列を指定|
|strExp|必須|String|検索パターンを指定|
|strReplace|必須|String|置換文字列を指定|
|blnIgnoreCase|省略可|Boolean|大文字と小文字を区別しない場合はTrue、デフォルト値はFalse|
|blnMatchByte|省略可|Boolean|全角と半角を区別しない場合はTrue、デフォルト値はFalse|
|blnWhole|省略可|Boolean|完全一致の場合True、部分一致の場合はFalse、デフォルト値はFalse|

**Return Value**

* None

**Remarks**

RangeのReplace(書式維持Ver)<br>
指定された文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* [RegExp.ReplaceRange](https://github.com/RelaxTools/Hidennotare/wiki/RegExp#ReplaceRange)
