<a name="PairLogger クラス"></a>
### 2.3.33 PairLogger クラス

**Remarks**

開始終了ログ出力(Trace)<br>
関数の開始／終了のメッセージを１行で出力するためのクラス<br>
Traceレベルで出力する。


**Example**

```
Dim PL As PairLogger
Set PL = Constructor(New PairLogger,
                     TypeName(Me) & ".FileSearchEx")
```

**Dependent**

* [IConstructor](https://github.com/RelaxTools/Hidennotare/wiki/IConstructor)
* [Logger](https://github.com/RelaxTools/Hidennotare/wiki/Logger)

**History**

|Date|Version|Note|
|---|---|---|
|2019-05-22|Ver.1.0.0|新規作成|
