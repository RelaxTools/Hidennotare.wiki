### 2.2.7 FileIO クラス

**Remarks**

CreateObject しなくても使える FileSystemObject<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**


---
#### 2.2.7.1 ファイル存在チェック

**Syntax**

```
boolean = FileIO.FileExists(strFile)
```

|Part|Description|
---|---|---|---
|FileIO|必須。FileIOを指定してください。|
|strFile|必須。 存在チェックを行うファイルをフルパスで指定してください。|

**Remarks**

指定されたファイルの存在チェックを行い、存在する場合には True を存在しない場合には Falseを戻します。

**Example**

* None

**See also**

* FileIO.FolderExists

---
#### 2.2.7.2 フォルダ存在チェック

**Syntax**

```
boolean = FileIO.FolderExists(strFolder)
```

|Part|Description|
---|---|---|---
|FileIO   |必須。FileIOを指定してください。|
|strFolder|必須。 存在チェックを行うフォルダを指定してください。|

**Remarks**

指定されたフォルダの存在チェックを行い、存在する場合には True を存在しない場合には Falseを戻します。

**Example**

* None

**See also**

* FileIO.FileExists

---
#### 2.2.7.3 ファイルオブジェクト取得

**Syntax**

```
Set Object = FileIO.GetFile(strFile)
```

|Part|Description|
---|---|---|---
|FileIO|必須。FileIOを指定してください。|
|strFile|必須。ファイルを指定してください。|

**Remarks**

Scripting.FileSystemObject の FileObject を返却します。

**Example**

* None

**See also**

* FileIO.GetFolder

---
#### 2.2.7.4 フォルダーオブジェクト取得

**Syntax**

```
Set Object = FileIO.GetFile(strFolder)
```

|Part|Description|
---|---|---|---
|FileIO|必須。FileIOを指定してください。|
|strFile|必須。 フォルダを指定してください。|

**Remarks**

Scripting.FileSystemObject の FolderObject を返却します。

**Example**

* None

**See also**

* FileIO.GetFolder

