<a name="Logger クラス"></a>
### 2.3.19 Logger クラス

**Remarks**

ログ出力クラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* [Registry](https://github.com/RelaxTools/Hidennotare/wiki/Registry)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|
|2021-02-23|Ver.1.0.1|アプリケーション設定値を指定できるようにした|

---
<a name="コンストラクタ"></a>
#### 2.3.19.1 コンストラクタ

**Syntax**

```
Set ret = Logger.NewInstance(appInfo)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|appInfo|必須|IAppInfo|アプリケーション設定値 I/F|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|ILogger|新しいインスタンス(ILogger I/F)|

**Remarks**

 アプリケーション固有の設定を元にLoggerを生成する

**Example**

* None

**See also**

* None

---
<a name="LogTrace"></a>
#### 2.3.19.2 LogTrace(ILogger I/F)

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
#### 2.3.19.3 LogInfo(ILogger I/F)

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
#### 2.3.19.4 LogWarn(ILogger I/F)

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
#### 2.3.19.5 LogFatal(ILogger I/F)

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
#### 2.3.19.6 LogBegin(ILogger I/F)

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
#### 2.3.19.7 LogFinish(ILogger I/F)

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
#### 2.3.19.8 LogFlash(ILogger I/F)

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
#### 2.3.19.9 Level(ILogger I/F)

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
