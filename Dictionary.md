<a name="Dictionary クラス"></a>
### 2.3.11 Dictionary クラス

**Remarks**

Scripting.Dictionary のコンポジット（移譲）クラス。

- IDictionary I/F を使用する必要がある。
- 本家と異なる点。For Each を使う場合には XX.Keys を省略できません。

**Scripting.Dictionaryとの比較**

|No.|Property/Method|Scripting.Dictionary|Dictionary(本クラス)|
|---|---|---|---|
|1|Add|〇|〇|
|2|Exists|〇|ContainsKey|
|3|Items|〇|なし|
|4|Keys|〇|〇|
|5|Remove|〇|〇|
|6|RemoveAll|〇|Clear|
|7|CompareMode|〇|なし(BinaryCompare固定)|
|8|Count|〇|〇|
|9|Item|〇|〇|
|10|Key|〇|〇|
|11|ToString|×|〇|

**Sample**

```
Dim dic As IDictionary
Set dic = New Dictionary

dic.Add Key, Value
```

**Dependent**

* [Message](https://github.com/RelaxTools/Hidennotare/wiki/Message)
* [StringBuilder](https://github.com/RelaxTools/Hidennotare/wiki/StringBuilder)
* [ArrayList](https://github.com/RelaxTools/Hidennotare/wiki/ArrayList)
* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)
* [Convert](https://github.com/RelaxTools/Hidennotare/wiki/Convert)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="GetIDictionary"></a>
#### 2.3.11.1 GetIDictionary(Dictionary)

**Syntax**

```
 Set obj = Dictionary.GetIDictionary()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|obj|IDictionary|現在のインスタンス(IDictionary I/F)|

**Remarks**

IDictionary I/F を取得する。

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="ParseFromListbox"></a>
#### 2.3.11.2 ParseFromListbox(Dictionary)

**Syntax**

```
Set ret = Dictionary.ParseFromListbox(objList, Key, [obj = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Object|Parseする ListBox or ComboBox を指定|
|Key|必須|String|行全体のキーとなる項目名を指定(DBMSの主キーに相当)|
|obj|省略可|Object|レコードに使用するオブジェクトを指定。省略時は Dictionary |

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Dictionary|新しいインスタンス(Dictionary)|


**Remarks**

ListBox/ComboBox パース<br>
ListBox/ComboBoxからDictionary(レコードはDictionary)を生成する。<br>
Tagにレコードを生成するためのフィールド名リスト（カンマ区切り）が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
    'これはコードではなくプロパティウィンドウで設定しても良い
    lstFavorite.Tag = "No,Name,Address"

    Dim dic As IDictionary
    Set dic = Dictionary.ParseFromListbox(lstFavorite, "Key", New FavoriteBean)

```

**See also**

* [Dictionary.CopyToListbox](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary#CopyToListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="CopyToListbox"></a>
#### 2.3.11.3 CopyToListbox(Dictionary)

**Syntax**

```
Dictionary.CopyToListbox objList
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
ListBox/ComboBoxのTagにDictionaryのレコードを対応づけるフィールド名リスト（カンマ区切り）が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
    'これはコードではなくプロパティウィンドウで設定しても良い
    lstFavorite.Tag = "No,Name,Address"

    Dictionary.CopyToListbox lstFavorite

```

**See also**

* [Dictionary.ParseFromListbox](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary#ParseFromListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="ParseFromListObject"></a>
#### 2.3.11.4 ParseFromListObject(Dictionary)

**Syntax**

```
Set ret = Dictionary.ParseFromListObject(objList, KeyField, [obj = Nothing])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|objList|必須|Listobject|Parseする Listobject を指定|
|KeyField|必須|String|行全体のキーとなる項目名を指定(DBMSの主キーに相当)|
|obj|省略可|Object|レコードに使用するオブジェクトを指定。省略時は Dictionary |

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Dictionary|新しいインスタンス(Dictionary)|

**Remarks**

ListObject パース<br>
ListobjectからDictionary(レコードはDictionary)を生成する。<br>
ListObject(テーブル)の列ヘッダの情報が必須<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
Sub Dictionary_ParseFromListObject_Sample()

    Dim lst As IDictionary
    Dim dic As IDictionary
    Dim Key As Variant

    Set lst = Dictionary.ParseFromListObject(ActiveSheet.ListObjects(1), "Key")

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

* [Dictionary.CopyToListObject](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary#CopyToListObject)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="CopyToListObject"></a>
#### 2.3.11.5 CopyToListObject(Dictionary)

**Syntax**

```
Dictionary.CopyToListObject objList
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
ListobjectにDictionaryのレコードを対応づける列名が必須。<br>
レコードに使用するオブジェクトは INewInstance と ICompatibleProperty を Implements したクラスであること。

**Example**

```
Sub Dictionary_ParseFromListObject_Sample()

    Dim lst As IDictionary
    Dim dic As IDictionary
    Dim Key As Variant

    Set lst = Dictionary.ParseFromListObject(ActiveSheet.ListObjects(1))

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

* [Dictionary.ParseFromListbox](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary#ParseFromListbox)
* [Dictionary](https://github.com/RelaxTools/Hidennotare/wiki/Dictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="Add"></a>
#### 2.3.11.6 Add(IDictionary I/F)

**Syntax**

```
expression.Add(Key, obj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|
|Key|必須|Variant|キーを指定|
|obj|必須|Variant|追加するオブジェクトを指定|

**Return Value**

* None

**Remarks**

IDictionary I/F のメソッドです。<br>
Dictionary に項目を追加する。

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="ContainsKey"></a>
#### 2.3.11.7 ContainsKey(IDictionary I/F)

**Syntax**

```
bool = expression.ContainsKey(Key)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|
|Key|必須|Variant|キー項目|

**Return Value**

|Name|Data type|Description|
---|---|---
|bool|Boolean|キーが存在する場合:True/キーが存在しない場合:False|

**Remarks**

IDictionary I/F のメソッドです。<br>
Dictionary のキーの存在チェック

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="Keys"></a>
#### 2.3.11.8 Keys(IDictionary I/F)

**Syntax**

```
var = expression.Keys()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Variant|キー配列を返却|

**Remarks**

IDictionary I/F のメソッドです。<br>
Dictionary のキー情報を返却

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="Count"></a>
#### 2.3.11.9 Count(IDictionary I/F)

**Syntax**

```
var = expression.Count
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Long|Dictionaryの要素数を返却|

**Remarks**

IDictionary I/F のプロパティです。<br>
Dictionary 要素数を返却

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="Item"></a>
#### 2.3.11.10 Item(IDictionary I/F)

**Syntax**

```
var = expression.Item(idx)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|
|Key|必須|Variant|取得する項目のキーを指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Variant|Dictionary の指定位置の項目|

**Remarks**

IDictionary I/F のGetプロパティです。<br>
Dictionary の指定位置の項目を取得

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="Item"></a>
#### 2.3.11.11 Item(IDictionary I/F)

**Syntax**

```
Let expression.Item(Key) = value
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|
|Key|必須|Variant|取得する項目のキーを指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|value|Variant|新しい設定項目|

**Remarks**

IDictionary I/F のLetプロパティです。<br>
Dictionary の指定キーの項目を設定

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="Item"></a>
#### 2.3.11.12 Item(IDictionary I/F)

**Syntax**

```
Set expression.Item(Key) = value
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|
|Key|必須|Variant|取得する項目のキーを指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|value|Variant|新しい設定項目|

**Remarks**

IDictionary I/F のSetプロパティです。<br>
Dictionary の指定キーの項目を設定

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="Remove"></a>
#### 2.3.11.13 Remove(IDictionary I/F)

**Syntax**

```
expression.Remove(Key)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|
|Key|必須|Variant|削除する項目のキーを指定します。|

**Return Value**

* None

**Remarks**

IDictionary I/F のメソッドです。<br>
Dictionary の指定位置の項目を削除

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="Clear"></a>
#### 2.3.11.14 Clear(IDictionary I/F)

**Syntax**

```
expression.Clear()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|

**Return Value**

* None

**Remarks**

IDictionary I/F のメソッドです。<br>
Dictionary の項目を全削除

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="ToString"></a>
#### 2.3.11.15 ToString(IDictionary I/F)

**Syntax**

```
var = expression.ToString()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|String|JSON文字列を返却|

**Remarks**

IDictionary I/F のメソッドです。<br>
Dictionary をJSONに変換

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="GetCursor"></a>
#### 2.3.11.16 GetCursor(IDictionary I/F)

**Syntax**

```
Set var = expression.GetCursor()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IDictionary|IDictionary I/F を指定します。|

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

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)

---
<a name="Eof"></a>
#### 2.3.11.17 Eof(ICursor I/F)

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
#### 2.3.11.18 Item(ICursor I/F)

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
#### 2.3.11.19 MoveFirst(ICursor I/F)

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
#### 2.3.11.20 MoveNext(ICursor I/F)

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
#### 2.3.11.21 NewInstance(INewInstance I/F)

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
|var|Object|新しいDictionaryのインスタンス(IDictionary I/F)|

**Remarks**

INewInstance I/F のメソッドです。<br>
新しいインスタンス(IDictionary I/F)を生成して返却します。

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

---
<a name="SetProperty"></a>
#### 2.3.11.22 SetProperty(ICompatibleProperty I/F)

**Syntax**

```
expression.SetProperty(property, value)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICompatibleProperty|ICompatibleProperty I/F を指定します。|
|property|必須|Variant|プロパティ名を指定|
|value|必須|Variant|値を設定|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Object|新しいDictionaryのインスタンス(IDictionary I/F)|

**Remarks**

SetProperty I/F のメソッドです。<br>
指定プロパティキーに値を設定する。

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)

---
<a name="GetProperty"></a>
#### 2.3.11.23 GetProperty(ICompatibleProperty I/F)

**Syntax**

```
Set var = expression.GetProperty()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|ICompatibleProperty|ICompatibleProperty I/F を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|Object|新しいDictionaryのインスタンス(IDictionary I/F)|

**Remarks**

GetProperty I/F のメソッドです。<br>
指定プロパティキーの値を取得する。

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)
