### 2.2.8 StdSch クラス

**Remarks**

文字列検索<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* MatchBean クラス

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-16|Ver.1.0.0|新規作成|

---
#### 2.2.8.1 Test(StdSch)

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

文字列の検索d<br>
指定された文字列を検索し、パターンに一致する文字列が検索されたかどうかを示す<br>
ブール (Boolean) 値を返します。

**Example**

**See also**

* RegExp.Test
