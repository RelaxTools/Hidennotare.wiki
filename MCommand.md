<a name="MCommand クラス"></a>
### 2.3.23 MCommand クラス

**Remarks**

MCommand<br>
Power Query M Language Command Class<br>
M言語をVBAで組み立てる際に便利なクラス<br>

**Dependent**

* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)
* [MTable](https://github.com/RelaxTools/Hidennotare/wiki/MTable)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="AliasName"></a>
#### 2.3.23.1 AliasName(MCommand)

**Syntax**

```
expression.AliasName() = value
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MCommand|MCommandインスタンスを指定|
|value|String|テーブルの別名|

**Return Value**

* None

**Remarks**

テーブルの別名<br>

**See also**

* None

---
<a name="Append"></a>
#### 2.3.23.2 Append(MCommand)

**Syntax**

```
expression.Append(table, [aliasName = ""])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MCommand|MCommandインスタンスを指定|
|table|必須|MTable|追加するテーブルを指定|
|aliasName|省略可|String|テーブルの別名を指定可能。デフォルト""|

**Return Value**

* None

**Remarks**

テーブル追加メソッド<br>
デリミタ、ヘッダ、フッタを指定可能です。<br>

**Example**

* None

**See also**

* None

---
<a name="Table"></a>
#### 2.3.23.3 Table(MCommand)

**Syntax**

```
var = expression.Table()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MCommand|MCommandインスタンスを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|String|テーブルの別名|

**Remarks**

テーブル別名取得プロパティ<br>
最後に追加したテーブルを取得<br>

**See also**

* None

---
<a name="ToString"></a>
#### 2.3.23.4 ToString(MCommand)

**Syntax**

```
var = expression.ToString()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MCommand|MCommandインスタンスを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|String|MCommandに追加されたテーブルをM言語を生成|

**Remarks**

M言語変換メソッド<br>
追加されたテーブルの順に別名で連結、M言語を生成する<br>

**See also**

* None
