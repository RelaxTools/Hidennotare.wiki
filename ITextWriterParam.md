<a name="ITextWriterParam インターフェイス"></a>
### 2.2.21 ITextWriterParam インターフェイス

**Remarks**

TextWriter のクラス内部のパラメータ受け渡しを隠蔽するインターフェイス

**Definition**

```
Public Property Let FileName(v As String)
Public Property Let NewLineCode(v As NewLineCodeConstants)
Public Property Let Encode(v As EncodeConstants)
Public Property Let Mode(v As OpenModeConstants)
Public Property Let Bom(v As Boolean)
Public Sub Init()
```

**Sample**

* None
