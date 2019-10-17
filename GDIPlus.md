<a name="GDIPlus クラス"></a>
### 2.3.18 GDIPlus クラス

**Remarks**

グラフィクス(GDI+)の処理をまとめたクラスです。<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [Registry](https://github.com/RelaxTools/Hidennotare/wiki/Registry)

**History**

|Date|Version|Note|
|---|---|---|
|2019-08-26|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.18.1 コンストラクタ

**Syntax**

```
Set ret = GDIPlus.CreateObject(GDIPlusConstants.GDIPlusCreateFile,
                               FileName)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|mode|必須|GDIPlusConstants|GDIPlusCreateFileを指定|
|FileName|必須|String|ファイル名を指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(GDIPlus)|

**Remarks**

画像ファイルを読み込みます。(BMP, GIF, JPEG, PNG, TIFF, Exif, WMF, and EMF)

**Example**


```
Dim strFile As String
Dim GP As GDIPlus

strFile = "C:\image.png"

Set GP = GDIPlus.CreateObject(
                     GDIPlusConstants.GDIPlusCreateFile,
                     strFile)

Image1.Picture = GP.ToPicture


```

**See also**

* None
