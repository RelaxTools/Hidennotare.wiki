<a name="BookReader クラス"></a>
### 2.3.2 BookReader クラス

**Remarks**

ブック参照／編集クラス<br>
With で使用しブックのオープン。End With でクローズ。<br>
別プロセスのExcelで使用する場合はApplicationオブジェクトを渡す。<br>
With BookReader.CreateObject(ファイル名, 読み取り専用, Applicationオブジェクト)<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [IBookReader](https://github.com/RelaxTools/Hidennotare/wiki/IBookReader)
* [IBookReaderParam](https://github.com/RelaxTools/Hidennotare/wiki/IBookReaderParam)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|
|2019-10-28|Ver.1.0.1|クラスのメンバにCreateObject以外表示されないように修正|

---
<a name="コンストラクタ"></a>
#### 2.3.2.1 コンストラクタ

**Syntax**

```
Set objct = BookReader.CreateObject(FileName,
                                   [Readonly = True],
                                   [Application = Excel.Application])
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
|objct|IBookReader|新しいインスタンス(IBookReader)|

**Remarks**

コンストラクタ<br>
With で生成した場合、End With でブックの Close をします。<br>

**Example**

```
Dim strFile As String
Dim WS As Worksheet

strFile = "C:\Test.xlsx"

With BookReader.CreateObject(strFile)

    For Each WS In .VisibleSheets

        Debug.Print WS.Name

    Next

End With
```

**See also**

* None

---
<a name="VisibleSheets"></a>
#### 2.3.2.2 VisibleSheets(IBookReader I/F)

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
#### 2.3.2.3 Save(IBookReader I/F)

**Syntax**

```
object.Save([opt = False])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|opt|必須|String|保存時にカーソルをA1にする。:True<br>なし:False<br>デフォルト:なし|

**Return Value**

* None

**Remarks**

現在のブックを保存する。<br>

**Example**

* None

**See also**

* None
