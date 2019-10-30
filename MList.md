<a name="MList クラス"></a>
### 2.3.24 MList クラス

**Remarks**

MList<br>
Power Query M Language List Class<br>
M言語をVBAで組み立てる際に便利なクラス<br>


**Example**

```
Dim lst As IList
Set lst = MList.CreateObject()

lst.Add Value
```

**Dependent**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.24.1 コンストラクタ(1) Collection

**Syntax**

```
Set ret = MList.CreateObject(collection)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|collection|必須|Collection|生成したコレクションをArrayListの初期値として設定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(IList)|

**Remarks**

コレクションから MList を生成する場合

**Example**

* None

**See also**

* None

---
<a name="コンストラクタ"></a>
#### 2.3.24.2 コンストラクタ(2) Array

**Syntax**

```
Set ret = MList.CreateObject(Array)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Array|必須|配列|配列を元にArrayListの初期値として設定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(IList)|

**Remarks**

配列から MList を生成する場合

**Example**

* None

**See also**

* None
