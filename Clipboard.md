<a name="Clipboard クラス"></a>
### 2.3.6 Clipboard クラス

**Remarks**

Clipboard に関するクラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [Registry](https://github.com/RelaxTools/Hidennotare/wiki/Registry)

**History**

|Date|Version|Note|
|---|---|---|
|2018-12-16|Ver.1.0.0|新規作成|
|2018-12-18|Ver.1.0.1|GetClipText 上限の 4096バイトを撤廃|
|2018-12-19|Ver.1.0.2|GetClipText CF_UNICODETEXT に変更<br>SetClipText CF_UNICODETEXT に変更<br>GetFileNameFromCliをUnicode対応<br>SetCopyClipTextをUnicode対応|

---
<a name="getObjectLink"></a>
#### 2.3.6.1 getObjectLink(Clipboard)

**Syntax**

```
ret = Clipboard.getObjectLink()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|Excelのコピー元アドレス|

**Remarks**

コピー元アドレスの取得<br>
Excelでコピーした時のハイライトの範囲を取得できる。<br>

**Example**

* None

**See also**

* None

---
<a name="ClearClipboard"></a>
#### 2.3.6.2 ClearClipboard(Clipboard)

**Syntax**

```
String = Clipboard.ClearClipboard()
```

**Parameters**

* None

**Return Value**

* None

**Remarks**

クリップボードのクリア<br>
クリップボードをクリアします。<br>

**Example**

* None

**See also**

* None

---
<a name="CreatePictureFromClipboard"></a>
#### 2.3.6.3 CreatePictureFromClipboard(Clipboard)

**Syntax**

```
Set ret = Clipboard.CreatePictureFromClipboard(Object)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|Object|必須|Object|ピクチャ化したいシェイプを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|StdPicture|StdPicture オブジェクト|

**Remarks**

Picture オブジェクト生成<br>
クリップボードのビットマップデータから Picture オブジェクトを作成する。<br>

**Example**

* None

**See also**

* None

---
<a name="GetCopyClipText"></a>
#### 2.3.6.4 GetCopyClipText(Clipboard)

**Syntax**

```
ret = Clipboard.GetCopyClipText()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|クリップボードの改行(vbCrLf)で区切られたファイル情報を返却|

**Remarks**

エクスプローラコピー情報取得<br>
エクスプローラからのコピー情報を<br>

**Example**

```
Dim strBuf As String
Dim v As Variant

strBuf = Clipboard.GetCopyClipText()

v = Split(strBuf, vbCrLf)

```

**See also**

* None

---
<a name="SetClipText"></a>
#### 2.3.6.5 SetClipText(Clipboard)

**Syntax**

```
Clipboard.SetClipText strData
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strData|必須|String|改行で区切られたファイル情報|

**Return Value**

* None

**Remarks**

テキスト書き込み<br>
クリップボードにテキストデータを書き込むプロシージャ<br>

**Example**

* None

**See also**

* None

---
<a name="GetClipText"></a>
#### 2.3.6.6 GetClipText(Clipboard)

**Syntax**

```
ret = Clipboard.GetClipText()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|クリップボードのテキストデータを返却|


**Remarks**

テキストデータ取得<br>
クリップボードからテキストデータを取得するプロシージャ(Unicode対応)<br>

**Example**

* None

**See also**

* None

---
<a name="SetCopyClipText"></a>
#### 2.3.6.7 SetCopyClipText(Clipboard)

**Syntax**

```
Clipboard.SetCopyClipText strBuf()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strBuf()|必須|String配列|ファイル情報の配列|

**Return Value**

* None

**Remarks**

ファイル情報書き込み<br>
クリップボードにファイル情報を書き込むプロシージャ<br>
エクプローラのコピーやアウトルックの添付が可能<br>

**Example**

* None

**See also**

* None
