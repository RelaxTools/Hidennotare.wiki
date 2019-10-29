<a name="CoreEx クラス"></a>
### 2.3.10 CoreEx クラス

**Remarks**

CoreExクラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**
ArrayList/Dictionary等のオブジェクトに依存する便利メソッド等<br>

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="CastICompatibleProperty"></a>
#### 2.3.10.1 CastICompatibleProperty

**Syntax**

```
Set obj = Convert.CastICompatibleProperty(inObj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|ICompatiblePropertyに対応したオブジェクト|

**Return Value**

ICompatiblePropertyにキャストされたオブジェクト

**Remarks**

ICompatibleProperty変換<br>

**Example**

* None

**See also**

* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="IlistToListbox"></a>
#### 2.3.10.2 IlistToListbox(CoreEx)

**Syntax**

```
CoreEx.IListToListbox list, objList
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|list|必須|IList|copy元のIList I/F を指定|
|objList|必須|Object|copyする ListBox or ComboBox を指定|

**Return Value**

* None

**Remarks**

ListBox/ComboBox へコピー<br>
ArrayList/LinkedListの内容をListBox/ComboBoxにコピーする。<br>
ListBox/ComboBoxのTagにArrayListのレコードを対応づけるフィールド名リスト（カンマ区切り）が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
    'これはコードではなくプロパティウィンドウで設定しても良い
    lstFavorite.Tag = "No,Name,Address"

    CoreEx.IListToListbox list, lstFavorite

```

**See also**

* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [LinkedList](https://github.com/RelaxTools/Hidennotare/wiki/LinkedList)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="IListToListObject"></a>
#### 2.3.10.3 IListToListObject(CoreEx)

**Syntax**

```
CoreEx.IListToListObject list, objList
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|list|必須|Ilist|copy元のIList I/F を指定|
|objList|必須|Object|copyする ListBox or ComboBox を指定|

**Return Value**

* None

**Remarks**

ListObject(テーブル機能)へコピー<br>
ArrayListの内容をListobjectにコピーする。<br>
ListobjectにArrayListのレコードを対応づける列名が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**See also**

* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [LinkedList](https://github.com/RelaxTools/Hidennotare/wiki/LinkedList)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="IListToRange"></a>
#### 2.3.10.4 IListToRange(CoreEx)

**Syntax**

```
CoreEx.IListToRange list, objct
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|list|必須|IList|copy元のIList I/F を指定|
|object|必須|Range|copyするシートの範囲(Range)の左上を指定|

**Return Value**

* None

**Remarks**

ArrayListをシートへ貼り付ける<br>
指定されたRangeを起点にArrayListの内容を貼り付ける<br>

**Example**

* None

**See also**

* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [LinkedList](https://github.com/RelaxTools/Hidennotare/wiki/LinkedList)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="IDictionaryToListbox"></a>
#### 2.3.10.5 IDictionaryToListbox(CoreEx)

**Syntax**

```
CoreEx.IDictionaryToListbox dic, objList
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|dic|必須|Object|copy元のIDictionary I/Fを指定|
|objList|必須|Object|copyする ListBox or ComboBox を指定|

**Return Value**

* None

**Remarks**

ListBox/ComboBox へコピー<br>
ArrayListの内容をListBox/ComboBoxにコピーする。<br>
ListBox/ComboBoxのTagにDictionaryのレコードを対応づけるフィールド名リスト（カンマ区切り）が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
    'これはコードではなくプロパティウィンドウで設定しても良い
    lstFavorite.Tag = "No,Name,Address"

    CoreEx.IDictionaryToListbox dic, lstFavorite

```

**See also**

* [Dictionary.ParseFromListbox](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary#ParseFromListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="IDictionaryToListObject"></a>
#### 2.3.10.6 IDictionaryToListObject(CoreEx)

**Syntax**

```
CoreEx.IDictionaryToListObject dic, objList
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|dic|必須|Object|copy元のIDictionary I/Fを指定|
|objList|必須|Object|copyする ListBox or ComboBox を指定|

**Return Value**

* None

**Remarks**

ListObject(テーブル機能)へコピー<br>
ArrayListの内容をListobjectにコピーする。<br>
ListobjectにDictionaryのレコードを対応づける列名が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**See also**

* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [OrderdDictionary](https://github.com/RelaxTools/Hidennotare/wiki/OrderdDictionary)
* [SortedDictionary](https://github.com/RelaxTools/Hidennotare/wiki/SortedDictionary)
* [MRecord](https://github.com/RelaxTools/Hidennotare/wiki/MRecord)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)
