<a name="IList インターフェイス"></a>
### 2.2.15 IList インターフェイス

**Remarks**

ArrayList等List系の動作を定義したインターフェイス

**Definition**

```
Public Sub Clear()
Public Sub Add(obj As Variant)
Public Sub Insert(idx As Long, v As Variant)
Public Function NewEnum() As stdole.IUnknown
    'Attribute NewEnum.VB_UserMemId = -4
Public Property Get Count() As Long
Public Property Get Item(idx As Long) As Variant
    'Attribute Item.VB_UserMemId = 0
Public Sub RemoveAt(idx As Long)
Public Sub Sort(Optional ByVal CP As IComparer = Nothing)
Public Function ToArray() As Variant
Public Function ToCollection() As Collection
Public Function ToString() As String
Public Property Get GetCursor() As ICursor
```

**Sample**
```
Dim lst As IList

Set lst = ArrayList.NewInstance()

lst.Add "Data"

```
