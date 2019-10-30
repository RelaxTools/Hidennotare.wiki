<a name="PairLoggerInfo クラス"></a>
### 2.3.35 PairLoggerInfo クラス

**Remarks**

開始終了ログ出力(Info)<br>
関数の開始／終了のメッセージを１行で出力するためのクラス<br>
Infoレベルで出力する。
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**


**Example**

```
Dim PL As PairLoggerInfo
Set PL = PairLoggerInfo.CreateObject(TypeName(Me) & ".FileSearchEx")
```

**Dependent**

* [Logger](https://github.com/RelaxTools/Hidennotare/wiki/Logger)
* [PairLoggerInfo](https://github.com/RelaxTools/Hidennotare/wiki/PairLoggerInfo)

**History**

|Date|Version|Note|
|---|---|---|
|2019-05-22|Ver.1.0.0|新規作成|
|2019-10-28|Ver.1.0.1|クラスのメンバにCreateObject以外表示されないように修正|
