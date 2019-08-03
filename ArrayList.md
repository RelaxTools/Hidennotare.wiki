<a name="#ArrayList クラス"></>### 2.3.1 ArrayList クラス

**Remarks**

* このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。
* [Collection をベースに実装しているが、添字は0からなので注意](https://github.com/RelaxTools/Hidennotare/wiki/Collection をベースに実装しているが、添字は0からなので注意)
* 通常使用するメソッドはほとんど IList インターフェイス側にあるので IList の変数に代入して使うことになります。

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
* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

**Sample**
```
 intUbound = ArrayList.TryUBound(aray)

 Dim list As IList
 Set list = New ArrayList

 Dim list As IList
 Set list = Constructor(New ArrayList, コレクション)

 Dim list As IList
 Set list = Constructor(New ArrayList, １次元配列)
```
**Dependent**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="#コンストラクタ"></>#### 2.3.1.1 コンストラクタ(1) Collection

**Syntax**

```
Set ret = Constructor(New ArrayList, collection)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|collection|必須|Collection|生成したコレクションをArrayListの初期値として設定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(ArrayList)|

**Remarks**

コレクションから ArrayList を生成する場合

**Example**

* None

**See also**

* None

---
<a name="#コンストラクタ"></>#### 2.3.1.2 コンストラクタ(2) Array

**Syntax**

```
Set ret = Constructor(New ArrayList, Array)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Array|必須|配列|配列を元にArrayListの初期値として設定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(ArrayList)|

**Remarks**

配列から ArrayList を生成する場合

**Example**

* None

**See also**

* None

---
<a name="#IsArray"></>#### 2.3.1.3 IsArray(ArrayList)

**Syntax**

```
flg = ArrayList.IsArray(v)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|v|必須|Variant|配列かどうかチェックしたい変数を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|配列である:True / 配列ではないまたはエラー:False|

**Remarks**

空配列対応 IsArray<br>
配列の場合 True を配列じゃない場合またはエラーが発生した場合は Falseを戻します。<br>
そもそもの話ですが、Dim v As Variant で v = Array() で初期値を指定すれば通常のIsArrayで事足ります。

**Example**

* None

**See also**

* None

---
<a name="#TryUbound"></>#### 2.3.1.4 TryUbound(ArrayList)

**Syntax**

```
flg = ArrayList.TryUBound(ary, idx, [dimension = 1])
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

* [ArrayList.TryLBound](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList#TryLBound)

---
<a name="#TryLBound"></>#### 2.3.1.5 TryLBound(ArrayList)

**Syntax**

```
flg = ArrayList.TryLBound(ary, idx, [dimension = 1])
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

* [ArrayList.TryUBound](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList#TryUBound)

---
<a name="#ParseFromListbox"></>#### 2.3.1.6 ParseFromListbox(ArrayList)

**Syntax**

```
Set ret = ArrayList.ParseFromListbox(objList,[obj = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Object|Parseする ListBox or ComboBox を指定|
|obj|省略可|Object|レコードに使用するオブジェクトを指定。省略時は Dictionary |

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Boolean|新しいインスタンス(ArrayList)|


**Remarks**

ListBox/ComboBox パース<br>
ListBox/ComboBoxからArrayList(レコードはDictionary)を生成する。<br>
Tagにレコードを生成するためのフィールド名リスト（カンマ区切り）が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
    lstFavorite.Tag = "No,Name,Address" 'これはコードではなくプロパティウィンドウで設定しても良い

    Dim lst As IList
    Set lst = ArrayList.ParseFromListbox(lstFavorite, New FavoriteBean)

```

**See also**

* [ArrayList.CopyToListbox](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList#CopyToListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="#CopyToListbox"></>#### 2.3.1.7 CopyToListbox(ArrayList)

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
    lstFavorite.Tag = "No,Name,Address" 'これはコードではなくプロパティウィンドウで設定しても良い

    ArrayList.CopyToListbox lstFavorite

```

**See also**

* [ArrayList.ParseFromListbox](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList#ParseFromListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="#ParseFromListObject"></>#### 2.3.1.8 ParseFromListObject(ArrayList)

**Syntax**

```
Set ret = ArrayList.ParseFromListObject(objList,[obj = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Listobject|Parseする Listobject を指定|
|obj|省略可|Object|レコードに使用するオブジェクトを指定。省略時は Dictionary |

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Boolean|新しいインスタンス(ArrayList)|

**Remarks**

ListObject パース<br>
ListobjectからArrayList(レコードはDictionary)を生成する。<br>
ListObject(テーブル)の列ヘッダの情報が必須<br>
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

* [ArrayList.CopyToListObject](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList#CopyToListObject)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="#CopyToListObject"></>#### 2.3.1.9 CopyToListObject(ArrayList)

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
<a name="#CopyToRange"></>#### 2.3.1.10 CopyToRange(ArrayList)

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
<a name="#GetIList"></>#### 2.3.1.11 GetIList(ArrayList)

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

---
<a name="#Clear"></>#### 2.3.1.12 Clear(IList I/F)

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
<a name="#Add"></>#### 2.3.1.13 Add(IList I/F)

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
<a name="#Insert"></>#### 2.3.1.14 Insert(IList I/F)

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
<a name="#Count"></>#### 2.3.1.15 Count(IList I/F)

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
<a name="#Item"></>#### 2.3.1.16 Item(IList I/F)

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
<a name="#RemoveAt"></>#### 2.3.1.17 RemoveAt(IList I/F)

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
<a name="#Sort"></>#### 2.3.1.18 Sort(IList I/F)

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
<a name="#ToArray"></>#### 2.3.1.19 ToArray(IList I/F)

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
<a name="#ToCollection"></>#### 2.3.1.20 ToCollection(IList I/F)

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
<a name="#ToString"></>#### 2.3.1.21 ToString(IList I/F)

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
<a name="#GetCursor"></>#### 2.3.1.22 GetCursor(IList I/F)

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
<a name="#Eof"></>#### 2.3.1.23 Eof(ICursor I/F)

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
<a name="#Item"></>#### 2.3.1.24 Item(ICursor I/F)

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
<a name="#MoveFirst"></>#### 2.3.1.25 MoveFirst(ICursor I/F)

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
<a name="#MoveNext"></>#### 2.3.1.26 MoveNext(ICursor I/F)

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
<a name="#NewInstance"></>#### 2.3.1.27 NewInstance(INewInstance I/F)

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
