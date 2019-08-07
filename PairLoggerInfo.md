<a name="PairLoggerInfo クラス"></a>
### 2.3.33 PairLoggerInfo クラス

**Remarks**

開始終了ログ出力(Info)<br>
関数の開始／終了のメッセージを１行で出力するためのクラス<br>
Infoレベルで出力する。


**Example**

```
Dim PL As PairLoggerInfo
Set PL = Constructor(New PairLoggerInfo,
                     TypeName(Me) & ".FileSearchEx")
```

**Dependent**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)
* [Logger](https://github.com/RelaxTools/Hidennotare/wiki/Logger)

**History**

|Date|Version|Note|
|---|---|---|
|2019-05-22|Ver.1.0.0|新規作成|
