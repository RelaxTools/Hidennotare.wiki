<a name="Objects クラス"></a>
### 2.3.31 Objects クラス

**Remarks**

Objectsクラス<br>
オブジェクトの操作に関係する処理をまとめたクラスです。<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="SetWith"></a>
#### 2.3.31.1 SetWith(Objects)

**Syntax**

```
Objects.SetWith(inObj) = obj
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|Variant|代入先のオブジェクトまたは変数|
obj|必須|Variant|代入元のオブジェクトまたは変数|

**Return Value**

VBAではプリミティブ型とオブジェクト型の変数の設定方法が異なる。<br>
プリミティブ型では Let オブジェクト型なら Set をつけなければならないが<br>
プロパティ内で隠蔽可能。<br>

**Remarks**

Set/Letプロパティ<br>
VBA 個人的汎用処理 https://qiita.com/nukie_53/items/bde16afd9a6ca789949d<br>
@nukie_53<br>
Set/Letを隠蔽するプロパティ<br>

**Example**

* None

**See also**

* [IValueObject](https://github.com/RelaxTools/Hidennotare/wiki/IValueObject)

---
<a name="AsIValueObject"></a>
#### 2.3.31.2 AsIValueObject(Objects)

**Syntax**

```
Set obj = Objects.AsIValueObject(inObj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|IValueObjectに対応したオブジェクト|

**Return Value**

IValueObjectにキャストされたオブジェクト

**Remarks**

IValueObject変換<br>

**Example**

* None

**See also**

* [IValueObject](https://github.com/RelaxTools/Hidennotare/wiki/IValueObject)

---
<a name="AsINewInstance"></a>
#### 2.3.31.3 AsINewInstance(Objects)

**Syntax**

```
Set obj = Objects.AsINewInstance(inObj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|INewInstanceに対応したオブジェクト|

**Return Value**

INewInstanceにキャストされたオブジェクト

**Remarks**

INewInstance変換<br>

**Example**

* None

**See also**

* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

---
<a name="AsIList"></a>
#### 2.3.31.4 AsIList(Objects)

**Syntax**

```
Set obj = Objects.AsIList(inObj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|IListに対応したオブジェクト|

**Return Value**

IListにキャストされたオブジェクト

**Remarks**

IList変換<br>

**Example**

* None

**See also**

* [IList](https://github.com/RelaxTools/Hidennotare/wiki/IList)

---
<a name="AsIDictionary"></a>
#### 2.3.31.5 AsIDictionary(Objects)

**Syntax**

```
Set obj = Objects.AsIDictionary(inObj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|IDictionaryに対応したオブジェクト|

**Return Value**

IDictionaryにキャストされたオブジェクト

**Remarks**

IDictionaryキャスト<br>

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="InstanceOfIDictionary"></a>
#### 2.3.31.6 InstanceOfIDictionary(Objects)

**Syntax**

```
ret = Objects.InstanceOfIDictionary(inObj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|Boolean|検査するオブジェクトト|

**Return Value**

True:対応/False:未対応

**Remarks**

IDictionary I/F に対応するクラスか判定する<br>

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="InstanceOfIList"></a>
#### 2.3.31.7 InstanceOfIList(Objects)

**Syntax**

```
ret = Objects.InstanceOfIList(inObj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|Boolean|検査するオブジェクトト|

**Return Value**

True:対応/False:未対応

**Remarks**

IList I/F に対応するクラスか判定する<br>

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)

---
<a name="InstanceOfIValueObject"></a>
#### 2.3.31.8 InstanceOfIValueObject(Objects)

**Syntax**

```
ret = Objects.InstanceOfIValueObject(inObj)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
inObj|必須|Boolean|検査するオブジェクト|

**Return Value**

True:対応/False:未対応

**Remarks**

IValueObject I/F に対応するクラスか判定する<br>

**Example**

* None

**See also**

* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
