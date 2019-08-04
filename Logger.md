<a name="Logger クラス"></a>
### 2.3.19 Logger クラス

**Remarks**

ログ出力クラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [Registry](https://github.com/RelaxTools/Hidennotare/wiki/Registry)
* [ITrunslate](https://github.com/RelaxTools/Hidennotare/wiki/ITrunslate)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="LogTrace"></a>
#### 2.3.19.1 LogTrace(Logger)

**Syntax**

```
Logger.LogTrace(message, [param])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|ログに出力するメッセージを指定|
|param|必須|ParamArray|パラメータ文字列を指定|

**Return Value**

* None

**Remarks**

トレースログ出力<br>

**See also**

* None

---
<a name="LogInfo"></a>
#### 2.3.19.2 LogInfo(Logger)

**Syntax**

```
Logger.LogInfo(message, [param])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|ログに出力するメッセージを指定|
|param|必須|ParamArray|パラメータ文字列を指定|

**Return Value**

* None

**Remarks**

情報ログ出力<br>

**See also**

* None

---
<a name="LogWarn"></a>
#### 2.3.19.3 LogWarn(Logger)

**Syntax**

```
Logger.LogWarn(message, [param])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|ログに出力するメッセージを指定|
|param|必須|ParamArray|パラメータ文字列を指定|

**Return Value**

* None

**Remarks**

ワーニングログ出力<br>

**See also**

* None

---
<a name="LogFatal"></a>
#### 2.3.19.4 LogFatal(Logger)

**Syntax**

```
Logger.LogFatal(message, [param])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|ログに出力するメッセージを指定|
|param|必須|ParamArray|パラメータ文字列を指定|

**Return Value**

* None

**Remarks**

エラーログ出力<br>

**See also**

* None

---
<a name="LogBegin"></a>
#### 2.3.19.5 LogBegin(Logger)

**Syntax**

```
Logger.LogBegin(level, message, [param])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|level|必須|LogLevel|出力するログレベルを指定|
|message|必須|String|ログに出力するメッセージを指定|
|param|必須|ParamArray|パラメータ文字列を指定|

**Return Value**

* None

**Remarks**

開始ログ出力<br>

**See also**

* None

---
<a name="LogFinish"></a>
#### 2.3.19.6 LogFinish(Logger)

**Syntax**

```
Logger.LogFinish(level, message, [param])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|level|必須|LogLevel|出力するログレベルを指定|
|message|必須|String|ログに出力するメッセージを指定|
|param|必須|ParamArray|パラメータ文字列を指定|

**Return Value**

* None

**Remarks**

終了ログ出力<br>

**See also**

* None

---
<a name="LogFlash"></a>
#### 2.3.19.7 LogFlash(Logger)

**Syntax**

```
Logger.LogFlash()
```

**Parameters**

* None

**Return Value**

* None

**Remarks**

終了ログ出力<br>

**See also**

* None

---
<a name="Level"></a>
#### 2.3.19.8 Level(Logger)

**Syntax**

```
Logger.Level = value
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|value|必須|LogLevel|出力するログレベルを指定|

**Return Value**

* None

**Remarks**

ログレベルの設定<br>

**See also**

* None
