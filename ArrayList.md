<a name="ArrayList クラス"></a>
### 2.3.1 ArrayList クラス

**Remarks**

- Collectionと異なり、添え字は0から始まるので注意。
- 行の途中の追加、削除のパフォーマンスが悪いです。添え字によるランダムアクセスに強いです。
- 通常使用するメソッドはほとんど IList インターフェイス側にあるので IList の変数に代入して使うことになります。
- ICursor インターフェースに対応しており他の ICursor I/F と同様にループ可能。
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Collection と ArrayList との比較**

|No.|Property/Method|Collection|ArrayList(本クラス)|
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
 Dim list As IList
 Set list = New ArrayList

 Dim list As IList
 Set list = ArrayList.CreateObject(コレクション)

 Dim list As IList
 Set list = ArrayList.CreateObject(１次元配列)
```
**Dependent**

* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.1.1 コンストラクタ(1) Collection

**Syntax**

```
Set ret = ArrayList.CreateObject(collection)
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

コレクションから ArrayList を生成する場合

**Example**

* None

**See also**

* None

---
<a name="コンストラクタ"></a>
#### 2.3.1.2 コンストラクタ(2) Array

**Syntax**

```
Set ret = ArrayList.CreateObject(Array)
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

配列から ArrayList を生成する場合

**Example**

* None

**See also**

* None

---
<a name="Add"></a>
#### 2.3.1.3 Add(IList I/F)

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
ArrayList に項目を追加する。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Clear"></a>
#### 2.3.1.4 Clear(IList I/F)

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
ArrayListの全項目をクリアします。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Count"></a>
#### 2.3.1.5 Count(IList I/F)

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
|var|Long|ArrayListの要素数を返却|

**Remarks**

IList I/F のプロパティです。<br>
ArrayList 要素数を返却

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="GetCursor"></a>
#### 2.3.1.6 GetCursor(IList I/F)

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
<a name="Insert"></a>
#### 2.3.1.7 Insert(IList I/F)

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
ArrayList の指定位置に項目を追加する。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Item"></a>
#### 2.3.1.8 Item(IList I/F)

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
|var|Variant|ArrayList の指定位置の項目|

**Remarks**

IList I/F のプロパティです。<br>
ArrayList の指定位置の項目を取得

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="RemoveAt"></a>
#### 2.3.1.9 RemoveAt(IList I/F)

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
ArrayList の指定位置の項目を削除

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Sort"></a>
#### 2.3.1.10 Sort(IList I/F)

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
ArrayList の指定位置の項目を削除

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="ToArray"></a>
#### 2.3.1.11 ToArray(IList I/F)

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
ArrayList を１～２次元配列に変換

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="ToCollection"></a>
#### 2.3.1.12 ToCollection(IList I/F)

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
ArrayList をCollectionに変換

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="ToString"></a>
#### 2.3.1.13 ToString(IList I/F)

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
ArrayList をJSONに変換

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="Eof"></a>
#### 2.3.1.14 Eof(ICursor I/F)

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
#### 2.3.1.15 Item(ICursor I/F)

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
<a name="MoveNext"></a>
#### 2.3.1.16 MoveNext(ICursor I/F)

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
<a name="MoveFirst"></a>
#### 2.3.1.17 MoveFirst(ICursor I/F)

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
<a name="NewInstance"></a>
#### 2.3.1.18 NewInstance(INewInstance I/F)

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
|var|Object|新しいArrayListのインスタンス(IList I/F)|

**Remarks**

INewInstance I/F のメソッドです。<br>
新しいインスタンス(IList I/F)を生成して返却します。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

---
<a name="CopyToListbox"></a>
#### 2.3.1.19 CopyToListbox(ArrayList)

**Syntax**

```
ArrayList.CopyToListbox objList
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Object|copyする ListBox or ComboBox を指定|

**Return Value**

* None

**Remarks**

ListBox/ComboBox へコピー<br>
ArrayListの内容をListBox/ComboBoxにコピーする。<br>
ListBox/ComboBoxのTagにArrayListのレコードを対応づけるフィールド名リスト（カンマ区切り）が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
    'これはコードではなくプロパティウィンドウで設定しても良い
    lstFavorite.Tag = "No,Name,Address"

    ArrayList.CopyToListbox lstFavorite

```

**See also**

* [ArrayList.ParseFromListbox](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList#ParseFromListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="CopyToListObject"></a>
#### 2.3.1.20 CopyToListObject(ArrayList)

**Syntax**

```
ArrayList.CopyToListObject objList
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Object|copyする ListBox or ComboBox を指定|

**Return Value**

* None

**Remarks**

ListObject(テーブル機能)へコピー<br>
ArrayListの内容をListobjectにコピーする。<br>
ListobjectにArrayListのレコードを対応づける列名が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
Sub ArrayList_ParseFromListObject_Sample()

    Dim lst As IList
    Dim dic As IDictionary
    Dim Key As Variant

    Set lst = ArrayList.ParseFromListObject(ActiveSheet.ListObjects(1))

    For Each dic In lst

        For Each Key In dic.Keys

            Debug.Print dic.Item(Key)

        Next

    Next

    Dim a As ArrayList

    Set a = lst

    a.CopyToListObject ActiveSheet.ListObjects(2)

End Sub
```

**See also**

* [ArrayList.ParseFromListbox](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList#ParseFromListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="CopyToRange"></a>
#### 2.3.1.21 CopyToRange(ArrayList)

**Syntax**

```
ArrayList.CopyToRange objct
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|object|必須|Range|copyするシートの範囲(Range)の左上を指定|

**Return Value**

* None

**Remarks**

ArrayListをシートへ貼り付ける<br>
指定されたRangeを起点にArrayListの内容を貼り付ける<br>
ListobjectにArrayListのレコードを対応づける列名が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

* None

**See also**

* [ArrayList.ParseFromListbox](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList#ParseFromListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="GetIList"></a>
#### 2.3.1.22 GetIList(ArrayList)

**Syntax**

```
 Set obj = ArrayList.GetIList()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|object|必須|Object|IList I/F に対応するクラス|

**Return Value**

|Name|Data type|Description|
---|---|---
|obj|IList|現在のインスタンス(IList I/F)|

**Remarks**

IList I/F を取得する。

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
