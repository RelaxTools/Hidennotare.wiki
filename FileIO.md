### 2.3.4 FileIO クラス

**Remarks**

CreateObject しなくても使える FileSystemObject<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**


---
#### 2.3.4.1 FileExists(FileIO)

**Syntax**

```
boolean = FileIO.FileExists(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|存在チェックを行うファイルを指定|

**Return Value**

存在する場合:True / 存在しない場合:False

**Remarks**

ファイル存在チェック<br>
指定されたファイルの存在チェックを行う

**Example**

* None

**See also**

* FileIO.FolderExists

---
#### 2.3.4.2 FolderExists(FileIO)

**Syntax**

```
boolean = FileIO.FolderExists(strFolder)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFolder|必須|String|存在チェックを行うフォルダを指定|

**Return Value**

存在する場合:True / 存在しない場合:False

**Remarks**

フォルダ存在チェック<br>
指定されたフォルダルの存在チェックを行う

**Example**

* None

**See also**

* FileIO.FileExists

---
#### 2.3.4.3 GetFile(FileIO)

**Syntax**

```
Set Object = FileIO.GetFile(strFile)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|ファイルを指定|

**Return Value**

Scripting.FileSystemObject の FileObject 。

**Remarks**

ファイルオブジェクト取得

**Example**

* None

**See also**

* FileIO.GetFolder

---
#### 2.3.4.4 GetFolder(FileIO)

**Syntax**

```
Set Object = FileIO.GetFolder(strFolder)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFolder|必須|String|フォルダを指定|

**Return Value**

Scripting.FileSystemObject の FolderObject

**Remarks**

フォルダーオブジェクト取得

**Example**

* None

**See also**

* FileIO.GetFile

---
#### 2.3.4.5 TempFolder(FileIO)

**Syntax**

```
folder = FileIO.TempFolder()
```

**Parameters**

なし

**Return Value**

テンポラリフォルダのパス

**Remarks**

テンポラリフォルダ取得

**Example**

* None

**See also**

* None

---
#### 2.3.4.6 AppDataFolder(FileIO)

**Syntax**

```
folder = FileIO.AppDataFolder()
```

**Parameters**

なし

**Return Value**

アプリケーションフォルダのパス

**Remarks**

アプリケーションフォルダ取得

**Example**

* None

**See also**

* None
