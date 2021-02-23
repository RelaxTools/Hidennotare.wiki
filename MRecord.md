<a name="MRecord クラス"></a>
### 2.3.24 MRecord クラス

**Remarks**

MRecord<br>
Power Query M Language Record Class<br>
M言語をVBAで組み立てる際に便利なクラス<br>


**Example**

```
Dim dic As IDictionary
Set dic = New MRecord

dic.Add Key, Value
```

**Dependent**

* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|
|2020-05-20|Ver.1.0.1|NewEnumの実装をコレクションを作成するのではなく、CallByNameで取得する方法に修正|

---
<a name="コンストラクタ"></a>
#### 2.3.24.1 コンストラクタ

**Syntax**

```
Set obj = MRecord.NewInstance()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|MRecord|必須|MRecord|MRecordを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|obj|IDictionary|新しいインスタンス(IDictionary)|

**Remarks**

 MRecord を生成する場合

**Example**

* None

**See also**

* None

---