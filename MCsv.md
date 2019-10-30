<a name="MCsv クラス"></a>
### 2.3.22 MCsv クラス

**Remarks**

MCsv<br>
Power Query M Language Csv Class<br>
M言語をVBAで組み立てる際に便利なクラス<br>

**Dependent**

* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)
* [MTable](https://github.com/RelaxTools/Hidennotare/wiki/MTable)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="Document"></a>
#### 2.3.22.1 Document(MCsv)

**Syntax**

```
Set var = expression.Document(source, [opt])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|MCsv|MCsvインスタンスを指定|
|source|必須|String|データソースを指定|
|opt|必須|String|オプション文字列を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|MTable|テーブルオブジェクト|

**Remarks**

Documentメソッド<br>

**See also**

* None
