<a name="Graphics クラス"></a>
### 2.3.16 Graphics クラス

**Remarks**

PNG形式の読み込み書き込みが行えるクラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2019-09-04|Ver.1.0.0|新規作成|

---
<a name="LoadPicture"></a>
#### 2.3.16.1 LoadPicture(Graphics)

**Syntax**

```
Set var = Graphics.LoadPicture(filename)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Graphics|必須|Graphics|Graphicsクラスを指定します。|
|filename|必須|String|ロードする画像ファイル名を指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|IPicture|VBAで使用可能なピクチャ形式|

**Remarks**

画像ファイルをVBAで表示できるPicture形式に変換します。<br>
対応フォーマット:BMP, GIF, JPEG, PNG, TIFF, Exif, WMF, and EMF

**See also**

* [SavePicture](https://github.com/RelaxTools/Hidennotare/wiki/SavePicture)

---
<a name="SavePicture"></a>
#### 2.3.16.2 SavePicture(Graphics)

**Syntax**

```
Graphics.SavePicture(picture, filename)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Graphics|必須|Graphics|Graphicsクラスを指定します。|
|picture|必須|IPictureDisp|保存する画像のPictureプロパティを指定します。|
|filename|必須|String|保存する画像ファイル名を指定します。|

**Return Value**

* None

**Remarks**

指定されたPictureをPNG形式で保存します。<br>
他、保存形式を使用したい場合にはGDIPlusクラスを利用すること。<br>

**See also**

* [LoadPicture](https://github.com/RelaxTools/Hidennotare/wiki/LoadPicture)
