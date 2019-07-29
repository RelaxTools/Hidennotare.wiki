### 2.3.16 StdSch クラス

**Remarks**

文字列検索<br>
正規表現検索と互換性を持つ検索クラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* MatchBean クラス

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-16|Ver.1.0.0|新規作成|

---
#### 2.3.16.1 Test(StdSch)

**Syntax**

```
boolean = StdSch.Test(strText, strExp, [blnIgnoreCase = False, blnMatchByte = False, blnWhole = False])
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

マッチ:True / アンマッチ:False

**Remarks**

文字列の検索<br>
指定された文字列を検索し、パターンに一致する文字列が検索されたかどうかを示す<br>
ブール (Boolean) 値を返します。

**Example**

**See also**

* RegExp.Test

---
#### 2.3.16.2 Replace(StdSch)

**Syntax**

```
string = StdSch.Replace(strText, strExp, strReplace, [blnIgnoreCase = False, blnMatchByte = False, blnWhole = False])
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

置換後の文字列

**Remarks**

文字列の置換<br>
指定された文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* RegExp.Replace

---
#### 2.3.16.3 Execute(StdSch)

**Syntax**

```
Set object = StdSch.Execute(strText, strExp, [blnIgnoreCase = False, blnMatchByte = False, blnWhole = False])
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

Collection<MatchBean>を返却。

**Remarks**

文字列の検索<br>
指定された文字列を検索し、パターンに一致する文字列が検索されたかどうかを示す<br>
Collectionを返します。

**Example**

なし

**See also**

* StdSch.Execute

---
#### 2.3.16.4 Check(StdSch)

**Syntax**

```
boolean = StdSch.Check(strExp)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strExp|必須|String|検索パターンを指定|

**Return Value**

常にTrueを返却

**Remarks**

検索文字列のチェック<br>
正規表現(RegExp.Check)との互換性のためのメソッド<br>
ブール (Boolean) 値を返します。

**Example**

**See also**

* RegExp.Test

---
#### 2.3.16.5 ReplaceShape(StdSch)

**Syntax**

```
StdSch.ReplaceShape sh, strText, strExp, strReplace, [blnIgnoreCase = False, blnMatchByte = False, blnWhole = False]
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

なし

**Remarks**

ShapeのReplace(書式維持Ver)<br>
指定された文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* RegExp.ReplaceShape

---
#### 2.3.16.6 ReplaceRange(StdSch)

**Syntax**

```
StdSch.ReplaceRange rng, strText, strExp, strReplace, [blnIgnoreCase = False, blnMatchByte = False, blnWhole = False]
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

なし

**Remarks**

RangeのReplace(書式維持Ver)<br>
指定された文字列を検索し、パターンに一致する文字列が指定文字列で置換<br>

**Example**

**See also**

* RegExp.ReplaceRange
