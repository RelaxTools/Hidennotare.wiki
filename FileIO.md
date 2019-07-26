### 2.2.7 FileIO クラス

**Remarks**

CreateObject しなくても使える FileSystemObject<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**


---
#### 2.2.7.1 FileExists(FileIO)

**Syntax**

```
boolean = FileIO.FileExists(strFile)
```

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|存在チェックを行うファイルをフルパスで指定してください。|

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
#### 2.2.7.2 FolderExists(FileIO)

**Syntax**

```
boolean = FileIO.FolderExists(strFolder)
```

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFolder|必須|String|存在チェックを行うフォルダを指定してください。|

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
#### 2.2.7.3 GetFile(FileIO)

**Syntax**

```
Set Object = FileIO.GetFile(strFile)
```

|Name|Required/Optional|Data type|Description|
---|---|---|---
|strFile|必須|String|ファイルを指定してください。|

**Return Value**

Scripting.FileSystemObject の FileObject 。

**Remarks**

ファイルオブジェクト取得

**Example**

* None

**See also**

* FileIO.GetFolder

---
#### 2.2.7.4 GetFile(FileIO)

**Syntax**

```
Set Object = FileIO.GetFile(strFolder)
```

|Name|Required/Optional|Data type|Description|
---|---|---|---
|FileIO|必須。FileIOを指定してください。|
|strFile|必須|String|ファイルを指定してください。|

**Return Value**

Scripting.FileSystemObject の FolderObject

**Remarks**

フォルダーオブジェクト取得

**Example**

* None

**See also**

* FileIO.GetFolder

