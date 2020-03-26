<a name="Arrays クラス"></a>
### 2.3.2 Arrays クラス

**Remarks**

Arraysクラス<br>
配列に関係する操作を行うクラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="ToCollection"></a>
#### 2.3.2.1 ToCollection

**Syntax**

```
Set col = Arrays.ToCollection(args)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|args|必須|Variant|チェックをする配列を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|col|Collection|Collectionを返却する|

**Remarks**

配列またはParamArrayをCollectionに変換<br>

**Example**

---
<a name="ToList"></a>
#### 2.3.2.2 ToList

**Syntax**

```
Set col = Arrays.ToList(args)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|args|必須|Variant|変換する配列またはCollectionを指定|
|obj|任意|INewInstance|変換後のIList I/F 省略した場合、ArrayList|

**Return Value**

|Name|Data type|Description|
---|---|---
|col|Collection|Collectionを返却する|

**Remarks**

配列またはCollectionをArrayListに変換<br>

**Example**

---
<a name="TryUbound"></a>
#### 2.3.2.3 TryUbound

**Syntax**

```
flg = Arrays.TryUBound(ary, idx, [dimension = 1])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|ary|必須|Variant|チェックをする配列を指定|
|idx|必須|Long|配列の上限を返却する変数を指定|
|dimension|省略可|Long|省略時１（次元）。テストする次元数を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|正常:True / エラー:False|

**Remarks**

エラー検知付きUBound<br>
テストする配列が１次元の場合に２次元の上限を求めようとすると実行時エラーになる。<br>
そのためエラー検知可能なUboundとして作成。エラーの場合には False が返却される。

**Example**

**See also**

* [Arrays.TryLBound](https://github.com/RelaxTools/Hidennotare/wiki/Arrays#TryLBound)

---
<a name="TryLBound"></a>
#### 2.3.2.4 TryLBound

**Syntax**

```
flg = Arrays.TryLBound(ary, idx, [dimension = 1])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|ary|必須|Variant|チェックをする配列を指定|
|idx|必須|Long|配列の下限を返却する変数を指定|
|dimension|省略可|Long|省略時１（次元）。テストする次元数を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|正常:True / エラー:False|

**Remarks**

エラー検知付きUBound<br>
テストする配列が１次元の場合に２次元の下限を求めようとすると実行時エラーになる。<br>
そのためエラー検知可能なUboundとして作成。エラーの場合には False が返却される。

**Example**

**See also**

* [Arrays.TryUBound](https://github.com/RelaxTools/Hidennotare/wiki/Arrays#TryUBound)

---
<a name="Length"></a>
#### 2.3.2.5 Length

**Syntax**

```
length = Arrays.Length(ary)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|ary|必須|Variant|チェックをする配列を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|length|Long|配列サイズを返却|

**Remarks**

配列のサイズを調べる<br>
指定された配列のサイズを返却する<br>

**Example**

**See also**

* [Arrays.TryLBound](https://github.com/RelaxTools/Hidennotare/wiki/Arrays#TryLBound)
* [Arrays.TryUBound](https://github.com/RelaxTools/Hidennotare/wiki/Arrays#TryUBound)

---
<a name="CopyToListbox"></a>
#### 2.3.2.6 CopyToListbox(Arrays)

**Syntax**

```
Arrays.CopyToListbox list, obj, Fields
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|list|必須|IList|copy元のIList I/F を指定|
|obj|必須|Object|copyする ListBox or ComboBox を指定|
|Fields|必須|フィールド名リスト（配列またはコレクションまたはIList）|

**Return Value**

* None

**Remarks**

ListBox/ComboBox へコピー<br>
ArrayList/LinkedListの内容をListBox/ComboBoxにコピーする。<br>
ListBox/ComboBoxのTagにArrayListのレコードを対応づけるフィールド名リストが必須。<br>
レコードに使用するオブジェクトは INewInstance と IValueObject を Implements したクラスであること。

**Example**

```

    Arrays.CopyToListbox list, lstFavorite, Array(No, Name, Address)

```

**See also**

* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [LinkedList](https://github.com/RelaxTools/Hidennotare/wiki/LinkedList)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [IValueObject](https://github.com/RelaxTools/Hidennotare/wiki/IValueObject)

---
<a name="CopyToListObject"></a>
#### 2.3.2.7 CopyToListObject(Arrays)

**Syntax**

```
Arrays.CopyToListObject list, objList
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
レコードに使用するオブジェクトは INewInstance と IValueObject を Implements したクラスであること。

**See also**

* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [LinkedList](https://github.com/RelaxTools/Hidennotare/wiki/LinkedList)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="CopyToRange"></a>
#### 2.3.2.8 CopyToRange(Arrays)

**Syntax**

```
Arrays.CopyToRange list, range
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|list|必須|IList|copy元のIList I/F を指定|
|range|必須|Range|copyするシートの範囲(Range)の左上を指定|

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
<a name="CopyToListView"></a>
#### 2.3.2.9 CopyToListView(Arrays)

**Syntax**

```
Arrays.CopyToListView list, obj, Fields
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|list|必須|IList|copy元のIList I/F を指定|
|obj|必須|Object|copyする ListView を指定|
|Fields|必須|フィールド名リスト（配列またはコレクションまたはIList）|

**Return Value**

* None

**Remarks**

ListView へコピー<br>
ArrayList/LinkedListの内容をListViewにコピーする。<br>
ArrayListの中のIDictionay/IValueObjectに対応づけるフィールド名リストが必須。<br>
レコードに使用するオブジェクトは INewInstance と IValueObject を Implements したクラスであること。

**Example**

```

    Arrays.CopyToListView list, lvwFavorite, Array(No, Name, Address)

```

**See also**

* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [LinkedList](https://github.com/RelaxTools/Hidennotare/wiki/LinkedList)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [IValueObject](https://github.com/RelaxTools/Hidennotare/wiki/IValueObject)

---
<a name="ArrayMove"></a>
#### 2.3.2.10 ArrayMove(Arrays)

**Syntax**

```
Arrays.ArrayMove src, srcPos, dstPos, length
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|src|必須|処理を行う配列を指定|
|srcPos|必須|コピー元のIndexを指定|
|dstPos|必須|コピー先のIndexを指定|
|length|必須|コピーする配列の数|

**Return Value**

* None

**Remarks**

配列内のデータ移動<br>
ArrayListのInsertやRemoveAtで配列を詰めなおすときなどに用いる<br>
配列が重なっていても動作。移動して空いた場所にはEmptyが設定される。<br>

**See also**

* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
