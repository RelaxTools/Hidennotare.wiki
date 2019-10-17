<a name="Icon クラス"></a>
### 2.3.20 Icon クラス

**Remarks**

Iconの取得を行うクラスです。<br>

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2019-09-03|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.20.1 コンストラクタ

**Syntax**

```
Set ret = Icon.CreateObject(FileName,
                            [size = IconConstants.IconSmall])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|FileName|必須|String|ファイル名を設定|
|size|省略可|IconConstants|アイコンサイズの設定(IconSmall/IconLarge)。デフォルト小(16×16)|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Icon|Iconオブジェクト|

**Remarks**

コンストラクタ<br>
指定したファイル名のアイコンを取得してピクチャ形式に変換します。<br>

**Sample**

```

    'ImageList に ファイルのアイコンを設定する例

    Dim Key As String
    Dim Ext As String

    Ext =  UCase(FileIO.GetExtensionName(FileName))

    If Ext = "EXE" Then
        Key = FileIO.GetFileName(FileName)
    Else
        Key = Ext
    End If

    ImageList1.ListImages.Add , Key, Icon.CreateObject(FileName).ToPicture


```

**See also**

* None

---
<a name="ToPicture"></a>
#### 2.3.20.2 ToPicture(Icon)

**Syntax**

```
var = expression.ToString()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|Icon|Iconオブジェクトを指定します。|

**Return Value**

|Name|Data type|Description|
---|---|---
|var|IPicture|VBAで使用可能なピクチャ形式|

**Remarks**

ピクチャ変換メソッドです。<br>
VBAで使用可能なピクチャ形式に変換します。<br>

**See also**

* None
