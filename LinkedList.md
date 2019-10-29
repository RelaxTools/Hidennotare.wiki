<a name="LinkedList クラス"></a>
### 2.3.21 LinkedList クラス

**Remarks**

- Collection をベースに実装しているが、添字は0からなので注意。
- 行途中の追加、削除に強いですが、添え字によるランダムアクセスの弱いです。
- 通常使用するメソッドはほとんど IList インターフェイス側にあるので IList の変数に代入して使うことになります。
- ICursor インターフェースに対応しており他の ICursor I/F と同様にループ可能。
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Collection と LinkedList との比較**

|No.|Property/Method|Collection|LinkedList(本クラス)|
|---|---|---|---|
|1|Add|〇|AddとInsertに分割|
|2|Item|〇|〇|
|3|Remove|〇|RemoveAt|
|4|Count|〇|〇|
|5|Sort|×|〇|
|6|ToArray|×|〇|
|7|ToCollection|×|〇|
|8|ToString|×|〇|

**Implements**
* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

**Sample**
```
 intUbound = LinkedList.TryUBound(aray)

 Dim list As IList
 Set list = New LinkedList

 Dim list As IList
 Set list = LinkedList.CreateObject(コレクション)

 Dim list As IList
 Set list = LinkedList.CreateObject(１次元配列)
```
**Dependent**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

**History**

|Date|Version|Note|
|---|---|---|
|2019-08-08|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.21.1 コンストラクタ(1) Collection

**Syntax**

```
Set ret = LinkedList.CreateObject(collection)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|collection|必須|Collection|生成したコレクションをLinkedListの初期値として設定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(LinkedList)|

**Remarks**

コレクションから LinkedList を生成する場合

**Example**

* None

**See also**

* None

---
<a name="コンストラクタ"></a>
#### 2.3.21.2 コンストラクタ(2) Array

**Syntax**

```
Set ret = LinkedList.CreateObject(Array)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Array|必須|配列|配列を元にLinkedListの初期値として設定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(LinkedList)|

**Remarks**

配列から LinkedList を生成する場合

**Example**

* None

**See also**

* None

---
<a name="Clear"></a>
#### 2.3.21.3 Clear(IList I/F)

**Syntax**

```
expression.Clear
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList I/F|IList I/Fのインスタンス|

**Return Value**

* None

**Remarks**

IList I/F のメソッドです。<br>
LinkedListの全項目をクリアします。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Add"></a>
#### 2.3.21.4 Add(IList I/F)

**Syntax**

```
expression.Add(var)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|
|var|必須|Variant|追加する変数を指定します。|

**Return Value**

* None

**Remarks**

IList I/F のメソッドです。<br>
LinkedList に項目を追加する。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Insert"></a>
#### 2.3.21.5 Insert(IList I/F)

**Syntax**

```
expression.Insert(index, var)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|
|index|必須|long|追加する位置を指定します。|
|var|必須|Variant|追加する変数を指定します。|

**Return Value**

* None

**Remarks**

IList I/F のメソッドです。<br>
LinkedList の指定位置に項目を追加する。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Count"></a>
#### 2.3.21.6 Count(IList I/F)

**Syntax**

```
var = expression.Count
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Long|LinkedListの要素数を返却|

**Remarks**

IList I/F のプロパティです。<br>
LinkedList 要素数を返却

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Item"></a>
#### 2.3.21.7 Item(IList I/F)

**Syntax**

```
var = expression.Item(idx)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|
|idx|必須|IList|Long|取得する項目の位置を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Variant|LinkedList の指定位置の項目|

**Remarks**

IList I/F のプロパティです。<br>
LinkedList の指定位置の項目を取得

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="RemoveAt"></a>
#### 2.3.21.8 RemoveAt(IList I/F)

**Syntax**

```
expression.RemoveAt(idx)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|
|idx|必須|IList|Long|削除する項目の位置を指定します。|

**Return Value**

* None

**Remarks**

IList I/F のメソッドです。<br>
LinkedList の指定位置の項目を削除

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Sort"></a>
#### 2.3.21.9 Sort(IList I/F)

**Syntax**

```
expression.Sort([cp = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|
|CP|省略可|IComparer|ソート条件を指定します。省略時はBinaryCompareです。|

**Return Value**

* None

**Remarks**

IList I/F のメソッドです。<br>
LinkedList の指定位置の項目を削除

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="ToArray"></a>
#### 2.3.21.10 ToArray(IList I/F)

**Syntax**

```
var = expression.ToArray()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Variant|配列を返却|

**Remarks**

IList I/F のメソッドです。<br>
LinkedList を１～２次元配列に変換

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="ToCollection"></a>
#### 2.3.21.11 ToCollection(IList I/F)

**Syntax**

```
var = expression.ToCollection()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Collection|Collectionを返却|

**Remarks**

IList I/F のメソッドです。<br>
LinkedList をCollectionに変換

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="ToString"></a>
#### 2.3.21.12 ToString(IList I/F)

**Syntax**

```
var = expression.ToString()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|String|JSON文字列を返却|

**Remarks**

IList I/F のメソッドです。<br>
LinkedList をJSONに変換

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="GetCursor"></a>
#### 2.3.21.13 GetCursor(IList I/F)

**Syntax**

```
Set var = expression.GetCursor()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|ICursor|ICursor I/F を返却|

**Remarks**

IList I/F のメソッドです。<br>
ICursor インターフェースを取得

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="Eof"></a>
#### 2.3.21.14 Eof(ICursor I/F)

**Syntax**

```
var = expression.Eof()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Boolean|カーソルが終了:True / カーソルが終了していない:False|

**Remarks**

ICursor I/F のプロパティです。<br>
ICursor の Eof プロパティを取得。カーソルの終了を検出します。

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="Item"></a>
#### 2.3.21.15 Item(ICursor I/F)

**Syntax**

```
var = expression.Item()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Variant|カーソル位置の内容を取得します。|

**Remarks**

ICursor I/F のプロパティです。<br>
ICursor の Item プロパティを取得。現在行の内容を取得します。

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="MoveFirst"></a>
#### 2.3.21.16 MoveFirst(ICursor I/F)

**Syntax**

```
expression.MoveFirst()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

* None

**Remarks**

ICursor I/F のメソッドです。<br>
カーソル位置の初期化を行います。

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="MoveNext"></a>
#### 2.3.21.17 MoveNext(ICursor I/F)

**Syntax**

```
expression.MoveNext()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

* None

**Remarks**

ICursor I/F のメソッドです。<br>
カーソル位置を次に移動します。

**Example**

* None

**See also**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="NewInstance"></a>
#### 2.3.21.18 NewInstance(INewInstance I/F)

**Syntax**

```
Set var = expression.NewInstance()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|INewInstance I/F を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Object|新しいLinkedListのインスタンス(IList I/F)|

**Remarks**

INewInstance I/F のメソッドです。<br>
新しいインスタンス(IList I/F)を生成して返却します。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
