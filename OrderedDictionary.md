<a name="OrderedDictionary クラス"></a>
### 2.3.33 OrderedDictionary クラス

**Remarks**

DictionaryのKeyの追加順を保証します。<br>
Dictionary クラスをコンポジット（移譲）したクラス。<br>
使用方法についてはDictionaryを参照。
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

- IDictionary I/F を使用する必要がある。
- Orderd なので追加順を維持するため削除のパフォーマンスは悪いので注意。

**Implements**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

**Dependent**

* [Message](https://github.com/RelaxTools/Hidennotare/wiki/Message)
* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)
* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)
* [StringUtils](https://github.com/RelaxTools/Hidennotare/wiki/StringUtils)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

**Sample**

```
Dim dic As IDictionary
Set dic = New OrderedDictionary

dic.Add Key, Value
```

---
<a name="コンストラクタ"></a>
#### 2.3.33.1 コンストラクタ

**Syntax**

```
Set obj = OrderdDictionary.NewInstance()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|OrderdDictionary|必須|OrderdDictionary|OrderdDictionaryを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|obj|IDictionary|新しいインスタンス(IDictionary)|

**Remarks**

 OrderdDictionary を生成する場合

**Example**

* None

**See also**

* None

---