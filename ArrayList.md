### 2.2.1 ArrayList クラス

**Remarks**

* このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。
* Collection をベースに実装しているが、添字は0からなので注意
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
* IList
* ICursor
* IConstructor
* INewInstance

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

---
#### 2.2.1.1 コンストラクタ(1) Collection

**Syntax**

```
Set list = Constructor(New ArrayList, コレクション)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|コレクション|必須|Collection|生成したコレクションをArrayListの初期値として設定|

**Return Value**

新しいインスタンス(ArrayList)

**Remarks**

コレクションから ArrayList を生成する場合

**Example**

* None

**See also**

* None

---
#### 2.2.1.2 コンストラクタ(2) Array

**Syntax**

```
Set list = Constructor(New ArrayList, Array)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Array|必須|配列|配列を元にArrayListの初期値として設定|

**Return Value**

新しいインスタンス(ArrayList)

**Remarks**

配列から ArrayList を生成する場合

**Example**

* None

**See also**

* None

---
#### 2.2.1.3 IsArray(ArrayList)

**Syntax**

```
boolean = ArrayList.IsArray(v)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|v|必須|Variant|配列かどうかチェックしたい変数を指定|

**Return Value**

配列である:True / 配列ではないまたはエラー:False

**Remarks**

空配列対応 IsArray<br>
配列の場合 True を配列じゃない場合またはエラーが発生した場合は Falseを戻します。<br>
そもそもの話ですが、Dim v As Variant で v = Array() で初期値を指定すれば通常のIsArrayで事足ります。

**Example**

* None

**See also**

* None

---
#### 2.2.1.4 TryUbound(ArrayList)

**Syntax**

```
boolean = ArrayList.TryUBound(ary, idx, [dimension = 1])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|ary|必須|Variant|チェックをする配列を指定|
|idx|必須|Long|配列の上限を返却する変数を指定|
|dimension|省略可|Long|省略時１（次元）。テストする次元数を指定|

**Return Value**

正常:True / エラー:False

**Remarks**

エラー検知付きUBound<br>
テストする配列が１次元の場合に２次元の上限を求めようとすると実行時エラーになる。<br>
そのためエラー検知可能なUboundとして作成。エラーの場合には False が返却される。

**Example**

**See also**

* ArrayList.TryLBound

---
#### 2.2.1.5 TryLBound(ArrayList)

**Syntax**

```
boolean = ArrayList.TryLBound(ary, idx, [dimension = 1])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|ary|必須|Variant|チェックをする配列を指定|
|idx|必須|Long|配列の下限を返却する変数を指定|
|dimension|省略可|Long|省略時１（次元）。テストする次元数を指定|

**Return Value**

正常:True / エラー:False

**Remarks**

エラー検知付きUBound<br>
テストする配列が１次元の場合に２次元の下限を求めようとすると実行時エラーになる。<br>
そのためエラー検知可能なUboundとして作成。エラーの場合には False が返却される。

**Example**

**See also**

* ArrayList.TryUBound

---
#### 2.2.1.6 ParseFromListbox(ArrayList)

**Syntax**

```
Set IList = ArrayList.ParseFromListbox(objList,[obj = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Object|Parseする ListBox or ComboBox を指定|
|obj|省略可|Object|レコードに使用するオブジェクトを指定。省略時は Dictionary |

**Return Value**

ArrayList

**Remarks**

ListBox/ComboBox パース<br>
ListBox/ComboBoxからArrayList(レコードはDictionary)を生成する。<br>
Tagにレコードを生成するためのフィールド名リスト（カンマ区切り）が必須。<br>
レコードに使用するオブジェクトは INewInstance と IDictionaryAccessor を Implements したクラスであること。

**Example**

```
    lstFavorite.Tag = "No,Name,Address" 'これはコードではなくプロパティウィンドウで設定しても良い

    Dim lst As IList
    Set lst = ArrayList.ParseFromListbox(lstFavorite, New FavoriteBean)

```

**See also**

* ArrayList.CopyToListbox
* Dictionary クラス
* INewInstance インターフェース
* IDictionaryAccessor インターフェース

---
#### 2.2.1.7 CopyToListbox(ArrayList)

**Syntax**

```
ArrayList.CopyToListbox objList
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Object|copyする ListBox or ComboBox を指定|

**Return Value**

なし

**Remarks**

ListBox/ComboBox へコピー<br>
ArrayListの内容をListBox/ComboBoxにコピーする。<br>
ListBox/ComboBoxのTagにArrayListのレコードを対応づけるフィールド名リスト（カンマ区切り）が必須。<br>
レコードに使用するオブジェクトは INewInstance と IDictionaryAccessor を Implements したクラスであること。

**Example**

```
    lstFavorite.Tag = "No,Name,Address" 'これはコードではなくプロパティウィンドウで設定しても良い

    ArrayList.CopyToListbox lstFavorite

```

**See also**

* ArrayList.ParseFromListbox
* Dictionary クラス
* INewInstance インターフェース
* IDictionaryAccessor インターフェース

---
#### 2.2.1.8 ParseFromListObject(ArrayList)

**Syntax**

```
Set IList = ArrayList.ParseFromListObject(objList,[obj = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Listobject|Parseする Listobject を指定|
|obj|省略可|Object|レコードに使用するオブジェクトを指定。省略時は Dictionary |

**Return Value**

ArrayList

**Remarks**

ListObject パース<br>
ListobjectからArrayList(レコードはDictionary)を生成する。<br>
ListObject(テーブル)の列ヘッダの情報が必須<br>
レコードに使用するオブジェクトは INewInstance と IDictionaryAccessor を Implements したクラスであること。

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

* ArrayList.CopyToListObject
* Dictionary クラス
* INewInstance インターフェース
* IDictionaryAccessor インターフェース

---
#### 2.2.1.9 CopyToListObject(ArrayList)

**Syntax**

```
ArrayList.CopyToListObject objList
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Object|copyする ListBox or ComboBox を指定|

**Return Value**

なし

**Remarks**

ListObject(テーブル機能)へコピー<br>
ArrayListの内容をListobjectにコピーする。<br>
ListobjectにArrayListのレコードを対応づける列名が必須。<br>
レコードに使用するオブジェクトは INewInstance と IDictionaryAccessor を Implements したクラスであること。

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

* ArrayList.ParseFromListbox
* Dictionary クラス
* INewInstance インターフェース
* IDictionaryAccessor インターフェース

---
#### 2.2.1.10 CopyToRange(ArrayList)

**Syntax**

```
ArrayList.CopyToRange objct
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|object|必須|Range|copyするシートの範囲(Range)の左上を指定|

**Return Value**

なし

**Remarks**

ArrayListをシートへ貼り付ける<br>
指定されたRangeを起点にArrayListの内容を貼り付ける<br>
ListobjectにArrayListのレコードを対応づける列名が必須。<br>
レコードに使用するオブジェクトは INewInstance と IDictionaryAccessor を Implements したクラスであること。

**Example**

なし

**See also**

* ArrayList.ParseFromListbox
* Dictionary クラス
* INewInstance インターフェース
* IDictionaryAccessor インターフェース

---
#### 2.2.1.11 GetIList(ArrayList)

**Syntax**

```
 Set obj = ArrayList.GetIList()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|object|必須|Object|ToIDictionaryAccessor I/F に対応するクラス|

**Return Value**

IList I/F

**Remarks**

IList I/F を取得する。

**Example**

* None

**See also**

* IList インターフェース

---
#### 2.2.1.12 Clear(IList I/F)

**Syntax**

```
expression.Clear
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|Range|IList I/F|

**Return Value**

なし

**Remarks**

IList I/F のメソッドです。<br>
ArrayListの全項目をクリアします。

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.13 Add(IList I/F)

**Syntax**

```
expression.Add(var)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|
|var|必須|Variant|追加する変数を指定します。|

**Return Value**

なし

**Remarks**

IList I/F のメソッドです。<br>
ArrayList に項目を追加する。

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.14 Insert(IList I/F)

**Syntax**

```
expression.Insert(index, var)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|
|index|必須|long|追加する位置を指定します。|
|var|必須|Variant|追加する変数を指定します。|

**Return Value**

なし

**Remarks**

IList I/F のメソッドです。<br>
ArrayList の指定位置に項目を追加する。

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.15 Count(IList I/F)

**Syntax**

```
var = expression.Count
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|

**Return Value**

ArrayListの要素数を返却

**Remarks**

IList I/F のプロパティです。<br>
ArrayList 要素数を返却

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.16 Item(IList I/F)

**Syntax**

```
var = expression.Item(idx)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|
|idx|必須|IList|Long|取得する項目の位置を指定します。|

**Return Value**

ArrayList の指定位置の項目

**Remarks**

IList I/F のプロパティです。<br>
ArrayList の指定位置の項目を取得

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.17 RemoveAt(IList I/F)

**Syntax**

```
var = expression.RemoveAt(idx)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|
|idx|必須|IList|Long|削除する項目の位置を指定します。|

**Return Value**

ArrayList の指定位置の項目

**Remarks**

IList I/F のメソッドです。<br>
ArrayList の指定位置の項目を削除

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.18 Sort(IList I/F)

**Syntax**

```
var = expression.Sort([cp = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|
|CP|省略可|IComparer|ソート条件を指定します。省略時はBinaryCompareです。|

**Return Value**

ArrayList の指定位置の項目

**Remarks**

IList I/F のメソッドです。<br>
ArrayList の指定位置の項目を削除

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.19 ToArray(IList I/F)

**Syntax**

```
var = expression.ToArray()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|

**Return Value**

配列を返却

**Remarks**

IList I/F のメソッドです。<br>
ArrayList を１～２次元配列に変換

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.20 ToCollection(IList I/F)

**Syntax**

```
var = expression.ToCollection()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|

**Return Value**

Collectionを返却

**Remarks**

IList I/F のメソッドです。<br>
ArrayList をCollectionに変換

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.21 ToString(IList I/F)

**Syntax**

```
var = expression.ToString()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|

**Return Value**

JSON文字列を返却

**Remarks**

IList I/F のメソッドです。<br>
ArrayList をJSONに変換

**Example**

なし

**See also**

* IList インターフェース

---
#### 2.2.1.22 GetCursor(IList I/F)

**Syntax**

```
Set var = expression.GetCursor()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IList|IList I/F を指定します。|

**Return Value**

ICursor I/F を返却

**Remarks**

IList I/F のメソッドです。<br>
ArrayList の ICursor インターフェースを取得

**Example**

なし

**See also**

* IList インターフェース
* ICursor インターフェース

---
#### 2.2.1.23 Eof(ICursor I/F)

**Syntax**

```
Set var = expression.Eof()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

カーソルが終了:True / カーソルが終了していない:False

**Remarks**

ICursor I/F のプロパティです。<br>
ICursor の Eof プロパティを取得。カーソルの終了を検出します。

**Example**

なし

**See also**

* ICursor インターフェース

---
#### 2.2.1.24 Item(ICursor I/F)

**Syntax**

```
Set var = expression.Item()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

カーソル位置の内容を取得します。

**Remarks**

ICursor I/F のプロパティです。<br>
ICursor の Item プロパティを取得。ArrayListの内容を取得します。

**Example**

なし

**See also**

* ICursor インターフェース

---
#### 2.2.1.25 MoveFirst(ICursor I/F)

**Syntax**

```
expression.MoveFirst()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

なし

**Remarks**

ICursor I/F のメソッドです。<br>
カーソル位置の初期化を行います。

**Example**

なし

**See also**

* ICursor インターフェース

---
#### 2.2.1.26 MoveNext(ICursor I/F)

**Syntax**

```
expression.MoveNext()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|ICursor I/F を指定します。|

**Return Value**

なし

**Remarks**

ICursor I/F のメソッドです。<br>
カーソル位置を次に移動します。

**Example**

なし

**See also**

* ICursor インターフェース

---
#### 2.2.1.27 NewInstance(INewInstance I/F)

**Syntax**

```
expression.NewInstance()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICursor|INewInstance I/F を指定します。|

**Return Value**

新しいArrayListのインスタンス(IList I/F)

**Remarks**

INewInstance I/F のメソッドです。<br>
新しいインスタンス(IList I/F)を生成して返却します。

**Example**

なし

**See also**

* IList インターフェース
* INewInstance インターフェース

