<a name="Registry クラス"></a>
### 2.3.38 Registry クラス

**Remarks**

レジストリ管理<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-16|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.38.1 コンストラクタ

**Syntax**

```
Set objct = Registry.NewInstance(appInfo)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Registry|必須|Registry|InFileクラスを指定|
|appInfo|必須|IAppinfo|IAppInfo I/F のインスタンスを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|objct|IRegistry|新しいインスタンス(IRegistry)|

**Remarks**

コンストラクタ<br>

**Example**

* None

**See also**

* None

---
<a name="GetSetting"></a>
#### 2.3.38.2 GetSetting(IRegistry I/F)

**Syntax**

```
ret = expression.GetSetting(Section, Key, [Default])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IRegistry|IRegistry I/F のインスタンス|
|Section|必須|String|値を取得するカテゴリ|
|Key|必須|String|値を取得するキー|
|Defalut|任意|String|キーが存在しなかった場合のデフォルトを指定|

**Return Value**

|Name|Data type|Description|
---|---|---|---
|ret|String|レジストリに保存されている設定値|

**Remarks**

 IRegistry I/F のメソッドです。<br>
 レジストリ読み込み

**Example**

* None

**See also**

* [IRegistry](https://github.com/RelaxTools/Hidennotare/wiki/IRegistry)
* [IniFile](https://github.com/RelaxTools/Hidennotare/wiki/IniFile)

---
<a name="SaveSetting"></a>
#### 2.3.38.3 SaveSetting(IRegistry I/F)

**Syntax**

```
expression.SaveSetting(Section, Key, Value)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IRegistry|IRegistry I/F のインスタンス|
|Section|必須|String|値を設定するカテゴリ|
|Key|必須|String|値を設定するキー|
|Value|必須|String|設定する値を指定|

**Return Value**

* None

**Remarks**

 IRegistry I/F のメソッドです。<br>
 レジストリ書き込み

**Example**

* None

**See also**

* [IRegistry](https://github.com/RelaxTools/Hidennotare/wiki/IRegistry)
* [IniFile](https://github.com/RelaxTools/Hidennotare/wiki/IniFile)

---
<a name="DeleteSetting"></a>
#### 2.3.38.4 DeleteSetting(IRegistry I/F)

**Syntax**

```
expression.DeleteSetting(Section, [Key])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IRegistry|IRegistry I/F のインスタンス|
|Section|必須|String|削除するカテゴリ|
|Key|任意|String|削除するキー|

**Return Value**

* None

**Remarks**

 IRegistry I/F のメソッドです。<br>
 レジストリの削除

**Example**

* None

**See also**

* [IRegistry](https://github.com/RelaxTools/Hidennotare/wiki/IRegistry)
* [IniFile](https://github.com/RelaxTools/Hidennotare/wiki/IniFile)

---
<a name="Export"></a>
#### 2.3.38.5 Export(IRegistry I/F)

**Syntax**

```
expression.Export()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|IRegistry|IRegistry I/F のインスタンス|

**Return Value**

* None

**Remarks**

 IRegistry I/F のメソッド<br>
 レジストリのExport
 UTF-16 LE にてレジストリの内容を出力する

**Example**

* None

**See also**

* [IRegistry](https://github.com/RelaxTools/Hidennotare/wiki/IRegistry)
* [IniFile](https://github.com/RelaxTools/Hidennotare/wiki/IniFile)
