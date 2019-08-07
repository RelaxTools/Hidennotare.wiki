<a name="JSON クラス"></a>
### 2.3.16 JSON クラス

**Remarks**

JSON文字列からオブジェクトをパースするクラスです。<br>
ArrayListやDictionaryからJSONに変換するには各クラスのToStringメソッドで。<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [Message](https://github.com/RelaxTools/Hidennotare/wiki/Message)
* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)
* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)
* [StringHelper](https://github.com/RelaxTools/Hidennotare/wiki/StringHelper)
* [Convert](https://github.com/RelaxTools/Hidennotare/wiki/Convert)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [CharCursor](https://github.com/RelaxTools/Hidennotare/wiki/CharCursor)
* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)

---
<a name="ParseJSON"></a>
#### 2.3.16.1 ParseJSON(JSON)

**Syntax**

```
Set ret = JSON.ParseJSON(strJSON, [obj = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strJSON|必須|String|JSON文字列を指定|
|obj|省略可|object/Collection|オブジェクト（省略可）省略した場合、Object = Dictionary, Array = ArrayList でパースされます。<br>JSON文字列がネストされており、復元するオブジェクトを指定したい場合、Collection にインスタンスを設定したものを指定する。|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|変換後のオブジェクト|

**Remarks**

JSON文字列からDictionary(OrderedDictionary/SortedDictionary) または ArrayList を復元する機能。<br>
ICompatibleProperty(I/F)とINewInstance(I/F)に対応すれば、通常のクラスにも復元可能。

**Example**

複数指定する場合、Collectionに詰めて指定する

```
    Dim col As Collection
    Set col = new Collection

    col.Add New OrderdDictionary  'ネストの1レベル目に使用されるオブジェクト
    col.Add New ArrayList         'ネストの2レベル目に使用されるオブジェクト
    col.Add New CustomPerson      'ネストの3レベル目に使用されるオブジェクト

    Set dic = JSON.ParseJSON(strJSON, col)
```

単数指定する場合、Collection を用いず直接指定する

```
    Set dic = JSON.ParseJSON(strJSON, New CustomPerson)
```

**See also**

* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [OrderdDictionary](https://github.com/RelaxTools/Hidennotare/wiki/OrderdDictionary)
* [SortedDictionary](https://github.com/RelaxTools/Hidennotare/wiki/SortedDictionary)
