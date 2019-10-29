<a name="IStringBuilder インターフェイス"></a>
### 2.2.10 IStringBuilder インターフェイス

**Remarks**

文字列を組み立てるインターフェイス

**Definition**

```
Public Sub Clear()
Public Sub Append(ByVal s As String, Optional ByVal Quotation As Boolean = False)
Public Function ToString(Optional ByVal Delimiter As String = "", Optional ByVal Header As String = "", Optional ByVal Footer As String = "")
Public Function ToArray() As String()
Public Property Get Length() As Long
Public Sub Replace(ByVal strFind As String, ByVal strReplace As String)
```

**Sample**

* None
