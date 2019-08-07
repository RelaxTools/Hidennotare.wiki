<a name="MatchBean クラス"></a>
### 2.3.25 MatchBean クラス

**Remarks**

Executeメソッド結果保持クラス
RegExpクラスとStdSchクラスのExecuteメソッドの戻り値を保持します。<br>

**Dependent**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.25.1 コンストラクタ

**Syntax**

```
Set ret = Constructor(New MatchBean,
                      index,
                      length,
                      value)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|index|必須|Long|開始場所を指定|
|length|必須|Long|文字数を指定|
|value|必須|String|検索結果を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(MatchBean)|

**Remarks**

** このクラスはコンストラクタを使用しないと実行できません。**

**Example**

* None

**See also**

* None

