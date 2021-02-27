<a name="IRegistry インターフェイス"></a>
### 2.2.14 IRegistry インターフェイス

**Remarks**

IRegistry のインターフェイス

**Definition**

```
Public Function GetSetting(ByVal Section As String, ByVal key As String, Optional ByVal Default As String = "") As String
Public Sub SaveSetting(ByVal Section As String, ByVal key As String, ByVal Value As String)
Public Sub DeleteSetting(ByVal Section As String, Optional ByVal key As String = "")
Public Sub Export()
```

**Sample**

* None
