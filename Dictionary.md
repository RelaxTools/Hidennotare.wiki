<a name="Dictionary クラス"></a>
### 2.3.12 Dictionary クラス

**Remarks**

Scripting.Dictionary のコンポジット（移譲）クラス。

* [IDictionary I/F を使用する必要がある。](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary I/F を使用する必要がある。)
* 本家と異なる点。For Each を使う場合には XX.Keys を省略できません。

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
<a name="GetCursor"></a>
#### 2.3.12.1 GetCursor(IDictionary I/F)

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
#### 2.3.12.2 Eof(ICursor I/F)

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
#### 2.3.12.3 Item(ICursor I/F)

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
#### 2.3.12.4 MoveFirst(ICursor I/F)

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
#### 2.3.12.5 MoveNext(ICursor I/F)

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
