<a name="FormManager クラス"></a>
### 2.3.16 FormManager クラス

**Remarks**

フォーム管理クラス<br>
フォーム１枚で実行中表示、中断ボタン表示、コンボの履歴表示を行う画面用フレームワーク<br>
IUsing I/F にて 処理開始/終了を自動化可能。<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

コントロールのTagプロパティに設定した文字列により実行を制御する。

- e : 実行中でも活性化するコントロール
- g : ゲージの役割をするラベル
- m : メッセージ兼ゲージの背景の役割をするラベル
- c : 処理の中断を行うボタン。実行中は活性となりキャプションが「中断」になる。

**Dependent**

* [IUsing](https://github.com/RelaxTools/Hidennotare/wiki/IUsing)
* [IFormManager](https://github.com/RelaxTools/Hidennotare/wiki/IFormManager)
* [IFormManagerParam](https://github.com/RelaxTools/Hidennotare/wiki/IFormManagerParam)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="コンストラクタ"></a>
#### 2.3.16.1 コンストラクタ

**Syntax**

```
Set ret = FormManager.CreateObject(
                    frm,
                    [ButtonCaption])
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|frm|必須|UserForm|処理を行うUserFormを指定|
|ButtonCaption|省略可|中断ボタンのキャプションを指定|

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|Object|新しいインスタンス(FormManager)|

**Remarks**

**このクラスはコンストラクタを使用しないと実行できません。**

---
<a name="IsCancel"></a>
#### 2.3.16.2 IsCancel

**Syntax**

```
bool = expression.IsCancel()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|bool|Boolean|中断ボタンが押された:True/左記以外:False|

**Remarks**

中断ボタン(Tagに"c"が設定されたボタン）が<br>
押された際にTruenになります。

**Example**

* None

**See also**

* None

---
<a name="IsRunning"></a>
#### 2.3.16.3 IsRunning

**Syntax**

```
bool = expression.IsRunning()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|

**Return Value**

|Name|Data type|Description|
---|---|---
|bool|Boolean|処理が実行されている場合:True/左記以外:False|

**Remarks**

StartRunning/StopRunning または Using I/F で実行中になっているかどうかを<br>
確認するプロパティです。

**Example**

* None

**See also**

* None

---
<a name="StartRunning"></a>
#### 2.3.16.4 StartRunning

**Syntax**

```
expression.StartRunning()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|

**Return Value**

* None

**Remarks**

Formでの処理の実行開始を宣言するメソッド。<br>
画面を非活性(Disable)j状態にします。<br>
Using I/F を使用すると簡略化が可能です。

**Example**

* None

**See also**

* None

---
<a name="StopRunning"></a>
#### 2.3.16.5 StopRunning

**Syntax**

```
expression.StopRunning()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|

**Return Value**

* None

**Remarks**

Formでの処理の実行終了を宣言するメソッド。<br>
画面を非活性(Disable)j状態を元に戻します。<br>
Using I/F を使用すると簡略化が可能です。

**Example**

* None

**See also**

* None

---
<a name="DispGuidance"></a>
#### 2.3.16.6 DispGuidance

**Syntax**

```
expression.DispGuidance()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|
|Value|必須|String|ガイダンスラベルに表示するメッセージを指定|

**Return Value**

* None

**Remarks**

ガイダンスラベルにメッセージを表示するメソッド<br>

**Example**

* None

**See also**

* None

---
<a name="StartGauge"></a>
#### 2.3.16.7 StartGauge

**Syntax**

```
expression.StartGauge(Value)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|
|Value|必須|Long|処理を行う数の最大を指定|

**Return Value**

* None

**Remarks**

ゲージラベルの表示を開始します。<br>

**Example**

* None

**See also**

* None

---
<a name="DisplayGauge"></a>
#### 2.3.16.8 DisplayGauge

**Syntax**

```
expression.DisplayGauge(Value)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|
|Value|必須|Long|処理を行った数を指定|

**Return Value**

* None

**Remarks**

ゲージラベルの処理状況を更新します。<br>

**Example**

* None

**See also**

* None

---
<a name="doCancel"></a>
#### 2.3.16.9 doCancel

**Syntax**

```
expression.doCancel()
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|

**Return Value**

* None

**Remarks**

中断ボタンの押下をFormMangerに通知します。<br>

**Example**

* None

**See also**

* None

---
<a name="SetHistory"></a>
#### 2.3.16.10 SetHistory

**Syntax**

```
expression.SetHistory(obj, history)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|
|obj|必須|ComboBox|履歴情報を設定するコンボボックス|
|history|必須|String|履歴情報をTab区切で設定（CreateHistoryの返却値）|

**Return Value**

* None

**Remarks**

ComboBoxに履歴を表示する。<br>

**Example**

* None

**See also**

* None

---
<a name="CreateHistory"></a>
#### 2.3.16.11 CreateHistory

**Syntax**

```
history = expression.CreateHistory(obj, max)
```

**Parameters**

|Name|Required/Optional|Data type|Description|
---|---|---|---
|expression|必須|FormManager|FormManager のインスタンス|
|obj|必須|ComboBox|履歴情報を設定するコンボボックス|
|max|省略可|Long|保存するコンボボックスの履歴数を指定。規定値は10|

**Return Value**

|Name|Data type|Description|
---|---|---
|history|String|コンボボックスに表示されている文字をTab区切で返却|

**Remarks**

コンボボックスの内容を指定された数分、文字列に変換する。<br>

**Example**

* None

**See also**

* None
