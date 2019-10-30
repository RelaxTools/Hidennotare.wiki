<a name="PairLogger クラス"></a>
### 2.3.34 PairLogger クラス

**Remarks**

開始終了ログ出力(Trace)<br>
関数の開始／終了のメッセージを１行で出力するためのクラス<br>
Traceレベルで出力する。
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**


**Example**

```
Dim PL As PairLogger
Set PL = PairLogger.CreateObject(TypeName(Me) & ".FileSearchEx")
```

**Dependent**

* [Logger](https://github.com/RelaxTools/Hidennotare/wiki/Logger)
* [IPairLoggerParam](https://github.com/RelaxTools/Hidennotare/wiki/IPairLoggerParam)

**History**

|Date|Version|Note|
|---|---|---|
|2019-05-22|Ver.1.0.0|新規作成|
|2019-10-28|Ver.1.0.1|クラスのメンバにCreateObject以外表示されないように修正|
