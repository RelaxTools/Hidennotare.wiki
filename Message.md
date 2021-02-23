---
<a name="AppInfo"></a>
#### 2.3.27.1 AppInfo(Message)

**Syntax**

```
Message.AppInfo = ThisWorkBook
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|title|必須|IAppInfo|アプリケーション情報I/F|

**Return Value**

* なし

**Remarks**

メッセージボックスに表示するアプリケーション名を設定<br>

**Example**

```
Debug.Print Message.Information("あなたは{0}座です。", "いて")
```

**See also**

* [Message.Information](https://github.com/RelaxTools/Hidennotare/wiki/Message#Information)
* [Message.Error](https://github.com/RelaxTools/Hidennotare/wiki/Message#Error)
* [Message.Critical](https://github.com/RelaxTools/Hidennotare/wiki/Message#Critical)
* [Message.Question](https://github.com/RelaxTools/Hidennotare/wiki/Message#Question)

---
<a name="Information"></a>
#### 2.3.27.2 Information(Message)

**Syntax**

```
Message.Information(message, parameter)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|プレースホルダを含むメッセージ|
|parameter|必須|String|置換文字列|

**Return Value**

* なし

**Remarks**

情報メッセージ<br>
情報アイコンのメッセージを表示します。プレースホルダ{0}が使用可能です。<br>

**Example**

```
Debug.Print Message.Information("あなたは{0}座です。", "いて")
```

**See also**

* [Message.Error](https://github.com/RelaxTools/Hidennotare/wiki/Message#Error)
* [Message.Critical](https://github.com/RelaxTools/Hidennotare/wiki/Message#Critical)
* [Message.Question](https://github.com/RelaxTools/Hidennotare/wiki/Message#Question)

---
<a name="Error"></a>
#### 2.3.27.3 Error(Message)

**Syntax**

```
Message.Error(message, parameter)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|プレースホルダを含むメッセージ|
|parameter|必須|String|置換文字列|

**Return Value**

* なし

**Remarks**

警告メッセージ<br>
警告アイコンのメッセージを表示します。プレースホルダ{0}が使用可能です。<br>

**Example**

```
Debug.Print Message.Error("あなたは{0}座です。", "いて")
```

**See also**

* [Message.Information](https://github.com/RelaxTools/Hidennotare/wiki/Message#Information)
* [Message.Critical](https://github.com/RelaxTools/Hidennotare/wiki/Message#Critical)
* [Message.Question](https://github.com/RelaxTools/Hidennotare/wiki/Message#Question)

---
<a name="Critical"></a>
#### 2.3.27.4 Critical(Message)

**Syntax**

```
Message.Critical(message, parameter)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|プレースホルダを含むメッセージ|
|parameter|必須|String|置換文字列|

**Return Value**

* なし

**Remarks**

異常終了メッセージ<br>
異常終了アイコンのメッセージを表示します。プレースホルダ{0}が使用可能です。<br>

**Example**

```
Debug.Print Message.Critical("あなたは{0}座です。", "いて")
```

**See also**

* [Message.Information](https://github.com/RelaxTools/Hidennotare/wiki/Message#Information)
* [Message.Error](https://github.com/RelaxTools/Hidennotare/wiki/Message#Error)
* [Message.Question](https://github.com/RelaxTools/Hidennotare/wiki/Message#Question)

---
<a name="Question"></a>
#### 2.3.27.5 Question(Message)

**Syntax**

```
Message.Question(message, parameter)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|プレースホルダを含むメッセージ|
|parameter|必須|String|置換文字列|

**Return Value**

* なし

**Remarks**

ステータスメッセージ<br>
ステータスバーにメッセージを表示します。プレースホルダ{0}が使用可能です。<br>

**Example**

```
Message.Question("あなたは{0}座です。", "いて")
```

**See also**

* [Message.Information](https://github.com/RelaxTools/Hidennotare/wiki/Message#Information)
* [Message.Error](https://github.com/RelaxTools/Hidennotare/wiki/Message#Error)
* [Message.Critical](https://github.com/RelaxTools/Hidennotare/wiki/Message#Critical)

---
<a name="StatusBar"></a>
#### 2.3.27.6 StatusBar(Message)

**Syntax**

```
Message.StatusBar(message, parameter)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|message|必須|String|プレースホルダを含むメッセージ|
|parameter|必須|String|置換文字列|

**Return Value**

* なし

**Remarks**

ステータスメッセージ<br>
ステータスバーにメッセージを表示します。プレースホルダ{0}が使用可能です。<br>

**Example**

```
Message.StatusBar("あなたは{0}座です。", "いて")
```

**See also**

* [Message.StatusBarClear](https://github.com/RelaxTools/Hidennotare/wiki/Message#StatusBarClear)

---
<a name="StatusBarClear"></a>
#### 2.3.27.7 StatusBarClear(Message)

**Syntax**

```
Message.StatusBarClear()
```

**Parameters**

* なし

**Return Value**

* なし

**Remarks**

ステータスメッセージのクリア<br>
ステータスバーのメッセージをクリアします。<br>

**See also**

* [Message.StatusBarClear](https://github.com/RelaxTools/Hidennotare/wiki/Message#StatusBarClear)
