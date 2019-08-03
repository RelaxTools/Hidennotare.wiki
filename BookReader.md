<a name="BookReader クラス"></a>
### 2.3.2 BookReader クラス

**Remarks**

ブック参照／編集クラス<br>
With で使用しブックのオープン。End With でクローズ。<br>
別プロセスのExcelで使用する場合はApplicationオブジェクトを渡す。<br>
With Constructor(New BookReader, ファイル名, 読み取り専用, Applicationオブジェクト)<br>

**Sample**

```
Dim WS As Worksheet

With Constructor(New BookReader, ファイル名, 読み取り専用, Applicationオブジェクト)

    Set WS = .VisibleSheets(1)

End With
```

**Dependent**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.2.1 コンストラクタ

**Syntax**

```
Set ret Constructor(New BookReader, FileName, [Readonly = True, Application = Excel.Application])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|FileName|必須|String|ファイル名を設定|
|Readonly|省略可|Boolean|読み取り専用の設定。デフォルトTrue|
|Application|省略可|Object|Applicationオブジェクト。デフォルトApplication|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|BookReader|新しいインスタンス(BookReader)|

**Remarks**

コンストラクタ<br>
With で生成した場合、End With でブックの Close をします。<br>

**Example**

```
Dim strFile As String
Dim WS As Worksheet

strFile = "C:\Test.xlsx"

With Constructor(New BookReader, strFile)

    For Each WS In .VisibleSheets

        Debug.Print WS.Name

    Next

End With
```

**See also**

* None

---
<a name="VisibleSheets"></a>
#### 2.3.2.2 VisibleSheets

**Syntax**

```
Set col = object.VisibleSheets()
```

**Parameters**

* None

**Return Value**

|Name|Data type|Description|
---|---|---
|col|Collection|表示シートのコレクションを返却|

**Remarks**

表示シートCollection<br>
表示シートのみのコレクションを返却する。<br>

**Example**

* None

**See also**

* None

---
<a name="Save"></a>
#### 2.3.2.3 Save

**Syntax**

```
object.Save([opt = BookReaderConstants.None])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|opt|必須|String|保存時にカーソルをA1にする。:BookReaderConstants.SetA1に設定<br>なし:BookReaderConstants.None<br>デフォルト:なし|

**Return Value**

* None

**Remarks**

現在のブックを保存する。<br>

**Example**

* None

**See also**

* None
