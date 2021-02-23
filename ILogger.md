<a name="ILogger インターフェイス"></a>
### 2.2.16 ILogger インターフェイス

**Remarks**

ILogger のインターフェイス

**Definition**

```
Public Sub LogTrace(m As String, ParamArray p())
Public Sub LogInfo(m As String, ParamArray p())
Public Sub LogWarn(m As String, ParamArray p())
Public Sub LogFatal(m As String, ParamArray p())
Public Sub LogBegin(lvl As LogLevel, m As String, ParamArray p())
Public Sub LogFinish(lvl As LogLevel, m As String, ParamArray p())
Public Sub LogFlash()
```

**Sample**

* None
