<a name="IFormManager インターフェイス"></a>
### 2.2.11 IFormManager インターフェイス

**Remarks**

IFormManager

**Definition**

```
Public Property Get IsCancel() As Boolean
Public Property Get IsRunning() As Boolean
Public Sub StartRunning()
Public Sub StopRunning()
Public Sub DispGuidance(ByVal strValue As String)
Public Sub StartGauge(ByVal lngValue As Long)
Public Sub DisplayGauge(ByVal lngValue As Long)
Public Sub doCancel()
Public Sub SetHistory(c As ComboBox, ByVal strHistory As String)
Public Function CreateHistory(c As ComboBox, Optional ByVal Max As Long = 10) As String
```

**Sample**

* None

