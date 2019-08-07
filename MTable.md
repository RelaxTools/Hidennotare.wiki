<a name="MTable クラス"></a>
### 2.3.24 MTable クラス

**Remarks**

MTable<br>
Power Query M Language Table Class<br>
M言語をVBAで組み立てる際に便利なクラス<br>


**Dependent**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="PromoteHeaders"></a>
#### 2.3.24.1 PromoteHeaders(MFile)

**Syntax**

```
set ret = expression.PromoteHeaders(table, [option])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MTable|MTableインスタンスを指定|
|table|必須|MTable|対象のテーブルを指定|
|option|省略可|String|オプションを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|MTable|テーブルを返却|

**Remarks**

Contentsメソッド<br>

**See also**

* None

---
<a name="InsertRows"></a>
#### 2.3.24.2 InsertRows(MTable)

**Syntax**

```
set ret = expression.InsertRows(table, offset, list)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MTable|MTableインスタンスを指定|
|table|必須|MTable|対象のテーブルを指定|
|offset|必須|Long|行追加を行う位置を指定|
|list|必須|Mlist|リストを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|MTable|テーブルを返却|

**Remarks**

InsertRowsメソッド<br>

**See also**

* None

---
<a name="TransformColumnTypes"></a>
#### 2.3.24.3 TransformColumnTypes(MTable)

**Syntax**

```
set ret = expression.TransformColumnTypes(table, list)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MTable|MTableインスタンスを指定|
|table|必須|MTable|対象のテーブルを指定|
|list|必須|Mlist|リストを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|MTable|テーブルを返却|

**Remarks**

TransformColumnTypesメソッド<br>

**See also**

* None

---
<a name="Skip"></a>
#### 2.3.24.4 Skip(MTable)

**Syntax**

```
set ret = expression.Skip(table, list)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MTable|MTableインスタンスを指定|
|countOrCondition|必須|Long|スキップする行数を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|MTable|テーブルを返却|

**Remarks**

Skipメソッド<br>

**See also**

* None

---
<a name="ToString"></a>
#### 2.3.24.5 ToString(MTable)

**Syntax**

```
var = expression.ToString()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MTable|MTableインスタンスを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|String|MTableに追加されたテーブルをM言語を生成|

**Remarks**

M言語変換メソッド<br>
追加されたテーブルのM言語を生成する<br>

**See also**

* None
