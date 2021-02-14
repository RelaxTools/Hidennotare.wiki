<a name="FileIO クラス"></a>
### 2.3.13 FileIO クラス

**Remarks**

CreateObject しなくても使える FileSystemObject<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="FileExists"></a>
#### 2.3.13.1 FileExists(FileIO)

**Syntax**

```
flg = FileIO.FileExists(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|存在チェックを行うファイルを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|存在する場合:True / 存在しない場合:False|


**Remarks**

ファイル存在チェック<br>
指定されたファイルの存在チェックを行う

**Example**

* None

**See also**

* [FileIO.FolderExists](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#FolderExists)

---
<a name="FolderExists"></a>
#### 2.3.13.2 FolderExists(FileIO)

**Syntax**

```
boolean = FileIO.FolderExists(strFolder)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFolder|必須|String|存在チェックを行うフォルダを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|flg|Boolean|存在する場合:True / 存在しない場合:False|

**Remarks**

フォルダ存在チェック<br>
指定されたフォルダルの存在チェックを行う

**Example**

* None

**See also**

* [FileIO.FileExists](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#FileExists)

---
<a name="GetFile"></a>
#### 2.3.13.3 GetFile(FileIO)

**Syntax**

```
Set ret = FileIO.GetFile(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|ファイルを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|Scripting.FileSystemObject の FileObject|

**Remarks**

ファイルオブジェクト取得

**Example**

* None

**See also**

* [FileIO.GetFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetFolder)

---
<a name="GetFolder"></a>
#### 2.3.13.4 GetFolder(FileIO)

**Syntax**

```
Set ret = FileIO.GetFolder(strFolder)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFolder|必須|String|フォルダを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|Scripting.FileSystemObject の FolderObject|

**Remarks**

フォルダオブジェクト取得

**Example**

* None

**See also**

* [FileIO.GetFile](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetFile)

---
<a name="TempFolder"></a>
#### 2.3.13.5 TempFolder(FileIO)

**Syntax**

```
ret = FileIO.TempFolder()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|テンポラリフォルダのパス|

**Remarks**

テンポラリフォルダ取得

**Example**

* None

**See also**

* [FileIO.AppDataFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#AppDataFolder)

---
<a name="PrivateTempFolder"></a>
#### 2.3.13.6 PrivateTempFolder(FileIO)

**Syntax**

```
ret = FileIO.PrivateTempFolder()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|テンポラリフォルダのパス|

**Remarks**

テンポラリフォルダ取得

**Example**

* None

**See also**

* [FileIO.AppDataFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#AppDataFolder)

---
<a name="GetTempName"></a>
#### 2.3.13.7 GetTempName(FileIO)

**Syntax**

```
ret = FileIO.GetTempName()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|テンポラリファイル名|

**Remarks**

テンポラリファイル名取得

**Example**

* None

**See also**

* [FileIO.TempFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#TempFolder)

---
<a name="AppDataFolder"></a>
#### 2.3.13.8 AppDataFolder(FileIO)

**Syntax**

```
folder = FileIO.AppDataFolder()
```

**Parameters**

* None

**Return Value**

アプリケーションフォルダのパス

**Remarks**

|Name|Data type|Description|
---|---|---
|ret|String|アプリケーションフォルダ取得|

**Example**

* None

**See also**

* [FileIO.TempFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#TempFolder)

---
<a name="FileSearch"></a>
#### 2.3.13.9 FileSearch(FileIO)

**Syntax**

```
FileIO.FileSearch strPath,
                  varPatterns,
                  Col,
                  [SubDir = True],
                  [NaturalSort = True]
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|検索するフォルダを指定|
|varPatterns|必須|Variant|ファイルのパターン|
|Col|必須|Collection|検索したファイル一覧を返却する。|
|SubDir|省略可|Boolean|Trueの場合サブフォルダを検索する。|
|NaturalSort|省略可|NaturalSort|Trueの場合、自然数ソートを行う。省略時True|

**Return Value**

* None

**Remarks**

ファイル検索<br>
FileSearchExの方が高速で多機能です。<br>

**Example**

* None

**See also**

* [FileIO.FileSearch](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#FileSearch)
* [FileIO.FileSearchEx](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#FileSearchEx)
* [FileIO.SearchTreeForFile](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SearchTreeForFile)

---
<a name="FileSearchEx"></a>
#### 2.3.13.10 FileSearchEx(FileIO)

**Syntax**

```
FileIO.FileSearchEx strPath,
                    varPatterns,
                    Col,
                    [SubDir = True],
                    [ReturnFind = False],
                    [NaturalSort = True],
                    [varExcludedFolder = ""]
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|検索するフォルダを指定|
|varPatterns|必須|Variant|ファイルのパターンを指定。複数の場合には配列で指定。ワイルドカードが使用可能。|
|Col|必須|Collection|検索したファイル一覧を返却する。|
|SubDir|省略可|Boolean|True(-1):制限なし/False(0):指定フォルダのみ/階数:指定階数まで検索|
|ReturnFind|省略可|Boolean|Trueの場合、ファイルが見つかった時点で即リターン。省略時True|
|NaturalSort|省略可|Boolean|Trueの場合、自然数ソートを行う。省略時True|
|varExcludedFolder|省略可|除外フォルダを指定。複数の場合には配列で指定。|

**Return Value**

* None

**Remarks**

ファイル一覧取得(フィルタ高速版)<br>
FileSystemObject は便利だが、フィルタがかけられず、全部のファイルを列挙するためファイル検索が遅い問題がある。<br>
VBA.DIRは3桁以上の拡張子非対応、UNC非対応のため、Winddows API にて実装<br>

**Example**

* None

**See also**

* [FileIO.FileSearch](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#FileSearch)
* [FileIO.SearchTreeForFile](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SearchTreeForFile)

---
<a name="SearchTreeForFile"></a>
#### 2.3.13.11 SearchTreeForFile(FileIO)

**Syntax**

```
ret = FileIO.SearchTreeForFile(strPath, strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|検索するフォルダを指定|
|strFile|必須|String|ファイルのパターンを指定。ワイルドカードが使用可能。|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|検索したファイル名|

**Remarks**

ファイル検索<br>
指定のファイルがファイルが見つかったら即リターンします。<br>

**Example**

* None

**See also**

* [FileIO.FileSearch](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#FileSearch)
* [FileIO.FileSearchEx](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#FileSearchEx)
* [FileIO.SearchTreeForFile](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SearchTreeForFile)

---
<a name="BuildPath"></a>
#### 2.3.13.12 BuildPath(FileIO)

**Syntax**

```
ret = FileIO.BuildPath(strPath, elements())
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|結合するフォルダを指定|
|elements|必須|ParamArray|結合ファイルを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|結合したファイル名|

**Remarks**

ファイルパス結合<br>
パラメータに指定された文字列をファイルの区切り文字の有無をチェックして結合します。<br>

**Example**

* None

**See also**

* None

---
<a name="DeleteFile"></a>
#### 2.3.13.13 DeleteFile(FileIO)

**Syntax**

```
FileIO.DeleteFile(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|削除するファイルを指定|

**Return Value**

* None

**Remarks**

ファイル削除<br>
指定ファイルを削除<br>

**Example**

* None

**See also**

* [FileIO.TruncateFile](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#TruncateFile)

---
<a name="TruncateFile"></a>
#### 2.3.13.14 TruncateFile(FileIO)

**Syntax**

```
FileIO.TruncateFile(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|クリアするファイルを指定|

**Return Value**

* None

**Remarks**

ファイル内容のクリア<br>
ファイルを削除するのではなく内容のクリア<br>

**Example**

* None

**See also**

* [FileIO.DeleteFile](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#DeleteFile)

---
<a name="DeleteFolder"></a>
#### 2.3.13.15 DeleteFolder(FileIO)

**Syntax**

```
FileIO.DeleteFolder(strPath)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|削除するフォルダを指定|

**Return Value**

* None

**Remarks**

フォルダ削除<br>
指定フォルダを以下を含む、フォルダ自体を削除<br>

**Example**

* None

**See also**

* [FileIO.ClearFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#ClearFolder)

---
<a name="ClearFolder"></a>
#### 2.3.13.16 ClearFolder(FileIO)

**Syntax**

```
FileIO.ClearFolder(strPath)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|クリアするフォルダを指定|

**Return Value**

* None

**Remarks**

指定フォルダ以下ファイル＆フォルダ削除<br>
指定フォルダは消さずにそれ以下を消すことに注意<br>
ワークフォルダのクリアに向く<br>

**Example**

* None

**See also**

* [FileIO.DeleteFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#DeleteFolder)

---
<a name="ClearPrivateTempFolder"></a>
#### 2.3.13.17 ClearPrivateTempFolder(FileIO)

**Syntax**

```
FileIO.ClearPrivateTempFolder()
```

**Parameters**

* None

**Return Value**

* None

**Remarks**

テンポラリフォルダ以下ファイル＆フォルダ削除<br>
テンポラリフォルダは消さずにそれ以下を消すことに注意<br>

**Example**

* None

**See also**

* [FileIO.PrivateTempFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#PrivateTempFolder)

---
<a name="CreateFolder"></a>
#### 2.3.13.18 CreateFolder(FileIO)

**Syntax**

```
FileIO.CreateFolder(strPath)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|作成するフォルダを指定|

**Return Value**

* None

**Remarks**

フォルダ作成<br>
上位フォルダが無い場合、再帰で作成する。<br>

**Example**

* None

**See also**

* None

---
<a name="GetFileName"></a>
#### 2.3.13.19 GetFileName(FileIO)

**Syntax**

```
ret = FileIO.GetFileName(strPath)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|ファイルを含むフォルダを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|ファイル名のみを返却|

**Remarks**

ファイル名取得<br>
パス情報からファイル名を取得<br>

**Example**

* None

**See also**

* [FileIO.GetExtensionName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetExtensionName)
* [FileIO.GetBaseName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetBaseName)
* [FileIO.GetParentFolderName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetParentFolderName)

---
<a name="GetExtensionName"></a>
#### 2.3.13.20 GetExtensionName(FileIO)

**Syntax**

```
ret = FileIO.GetExtensionName(strPath)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|ファイルを含むフォルダを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|拡張子のみを返却|

**Remarks**

拡張子取得<br>
パス情報又はファイルから拡張子を取得<br>

**Example**

* None

**See also**

* [FileIO.GetFileName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetFileName)
* [FileIO.GetBaseName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetBaseName)
* [FileIO.GetParentFolderName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetParentFolderName)

---
<a name="GetBaseName"></a>
#### 2.3.13.21 GetBaseName(FileIO)

**Syntax**

```
ret = FileIO.GetBaseName(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|ファイルを含むフォルダを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|拡張子を除いたファイル名のみを返却|


**Remarks**

ファイル名取得（拡張子除く）<br>
拡張子を除いたファイル名のみを取得<br>

**Example**

* None

**See also**

* [FileIO.GetFileName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetFileName)
* [FileIO.GetExtensionName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetExtensionName)
* [FileIO.GetParentFolderName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetParentFolderName)

---
<a name="GetParentFolderName"></a>
#### 2.3.13.22 GetParentFolderName(FileIO)

**Syntax**

```
ret = FileIO.GetParentFolderName(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strPath|必須|String|ファイルを含むフォルダを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|上位パスのみを返却|

**Remarks**

パス情報取得<br>
指定ファイルの上位パスを返却する。<br>

**Example**

* None

**See also**

* [FileIO.GetFileName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetFileName)
* [FileIO.GetExtensionName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetExtensionName)
* [FileIO.GetBaseName](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#GetBaseName)

---
<a name="SetMyDocument"></a>
#### 2.3.13.23 SetMyDocument(FileIO)

**Syntax**

```
FileIO.SetMyDocument(strFile)
```

**Parameters**

* None

**Return Value**

* None

**Remarks**

マイドキュメントフォルダ移動<br>
カレントフォルダをマイドキュメントに移動する。<br>

**Example**

* None

**See also**

* None

---
<a name="DriveToUNC"></a>
#### 2.3.13.24 DriveToUNC(FileIO)

**Syntax**

```
ret = FileIO.DriveToUNC(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|ドライブを含むファイル／フォルダを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|String|UNCパスを返却|

**Remarks**

ドライブ名→UNC名変換<br>
ドライブ名(J:等)を指定。エラーの場合ドライブ名をそのまま返却<br>

**Example**

* None

**See also**

* None

---
<a name="OpenFolder"></a>
#### 2.3.13.25 OpenFolder(FileIO)

**Syntax**

```
FileIO.OpenFolder(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFolder|必須|String|開くフォルダを指定|

**Return Value**

* None

**Remarks**

フォルダを開く<br>
指定フォルダをエクスプローラで開く<br>

**Example**

* None

**See also**

* [FileIO.OpenFileOnExplorer](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#OpenFileOnExplorer)

---
<a name="OpenFileOnExplorer"></a>
#### 2.3.13.26 OpenFileOnExplorer(FileIO)

**Syntax**

```
FileIO.OpenFileOnExplorer(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|開くファイルを指定|

**Return Value**

* None

**Remarks**

ファイルをエクスプローラーで開いて選択<br>
初心者忘備録<br>
https://www.ka-net.org/blog/?p=9180<br>
指定したファイルをエクスプローラーで開いて選択するVBAマクロ<br>

**Example**

* None

**See also**

* [FileIO.OpenFolder](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#OpenFolder)

---
<a name="CopyFile"></a>
#### 2.3.13.27 CopyFile(FileIO)

**Syntax**

```
FileIO.CopyFile(source,
                destination,
                [keepTimestamp = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|source|必須|String|コピー元|
|destination|必須|コピー先|
|keepTimestamp|必須|True:タイムスタンプを維持する/False:維持しない。デフォルトFalse|

**Return Value**

* None

**Remarks**

ファイルコピー<br>
タイムスタンプ維持＆読み取り専用の上書きコピー対応＆対象ファイル無でもエラーにならない<br>

**Example**

* None

**See also**

* None

---
<a name="SetCreationTime"></a>
#### 2.3.13.28 SetCreationTime(FileIO)

**Syntax**

```
FileIO.SetCreationTime(stFilePath, dtCreateTime)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|stFilePath|必須|String|作成日付を設定するファイルを指定|
|dtCreateTime|必須|作成日付を設定|

**Return Value**

* None

**Remarks**

ファイル／フォルダの作成日時設定<br>

**Example**

* None

**See also**

* [FileIO.SetLastWriteTime](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SetLastWriteTime)
* [FileIO.SetLastAccessTime](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SetLastAccessTime)

---
<a name="SetLastWriteTime"></a>
#### 2.3.13.29 SetLastWriteTime(FileIO)

**Syntax**

```
FileIO.SetLastWriteTime(stFilePath, dtCreateTime)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|stFilePath|必須|String|更新日付を設定するファイルを指定|
|dtCreateTime|必須|更新日付を設定|

**Return Value**

* None

**Remarks**

ファイル／フォルダの更新日時設定<br>

**Example**

* None

**See also**

* [FileIO.SetCreationTime](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SetCreationTime)
* [FileIO.SetLastAccessTime](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SetLastAccessTime)

---
<a name="SetLastAccessTime"></a>
#### 2.3.13.30 SetLastAccessTime(FileIO)

**Syntax**

```
FileIO.SetLastAccessTime(stFilePath, dtCreateTime)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|stFilePath|必須|String|アクセス日付を設定するファイルを指定|
|dtCreateTime|必須|アクセス日付を設定|

**Return Value**

* None

**Remarks**

ファイル／フォルダのアクセス日時設定<br>

**Example**

* None

**See also**

* [FileIO.SetCreationTime](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SetCreationTime)
* [FileIO.SetLastWriteTime](https://github.com/RelaxTools/Hidennotare/wiki/FileIO#SetLastWriteTime)

---
<a name="CreateFolderImage"></a>
#### 2.3.13.31 CreateFolderImage(FileIO)

**Syntax**

```
FileIO.CreateFolderImage(source, destination)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|source|必須|String|コピー元|
|destination|必須|コピー先|

**Return Value**

* None

**Remarks**

フォルダイメージコピー<br>
元フォルダと同じ構成のフォルダを作成する。<br>

**Example**

* None

**See also**

* None

---
<a name="MoveFolder"></a>
#### 2.3.13.32 MoveFolder(FileIO)

**Syntax**

```
FileIO.MoveFolder(source, destination)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|source|必須|String|移動元フォルダ|
|destination|必須|移動先フォルダ|

**Return Value**

* None

**Remarks**

フォルダの移動<br>
指定フォルダを移動する<br>

**Example**

* None

**See also**

* None
