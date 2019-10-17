<a name="Zip クラス"></a>
### 2.3.55 Zip クラス

**Remarks**

Zip クラス<br>
Zip ファイルの操作が可能(PowerShellを利用。.NetFramework 4.5以上必須)<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

- None

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-06|Ver.1.0.0|新規作成|

---
<a name="CompressArchive"></a>
#### 2.3.55.1 CompressArchive(Zip)

**Syntax**

```
Zip.CompressArchive(col, zipfile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Zip|必須|Zip|Zipオブジェクトを指定します。|
|col|必須|Collection|圧縮するファイルをCollectionで指定|
|zipfile|必須|String|作成するZipファイルを指定|

**Return Value**

* None

**Remarks**

Zip圧縮<br>
指定されたファイルを圧縮して、Zipファイルを作成します。<br>

**Example**

* None

**See also**

* [Zip.ExpandArchive](https://github.com/RelaxTools/Hidennotare/wiki/Zip#ExpandArchive)

---
<a name="ExpandArchive"></a>
#### 2.3.55.2 ExpandArchive(Zip)

**Syntax**

```
Zip.ExpandArchive(zipfile, path)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Zip|必須|Zip|Zipオブジェクトを指定します。|
|zipfile|必須|Collection|Zipファイル指定|
|path|必須|String|展開するフォルダを指定|

**Return Value**

* None

**Remarks**

Zip展開<br>
Zipファイルを指定されたフォルダに展開します。<br>

**Example**

* None

**See also**

* [Zip.CompressArchive](https://github.com/RelaxTools/Hidennotare/wiki/Zip#CompressArchive)
