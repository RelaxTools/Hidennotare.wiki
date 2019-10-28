<a name="IFileParameter インターフェイス"></a>
### 2.2.9 IFileParameter インターフェイス

**Remarks**

ファイル操作に関するパラメータを受け渡すインターフェイス

**Definition**

```
Public Property Let FileName(v As String)
Public Property Let NewLineCode(v As NewLineCodeConstants)
Public Property Let Encode(v As EncodeConstants)
Public Property Let Mode(v As OpenModeConstants)
Public Property Let Bom(v As Boolean)
Public Property Let Delimiter(v As String)
Public Property Let Quotation(v As Boolean)
Public Sub Init()
```

**Sample**

* None
