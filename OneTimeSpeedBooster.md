<a name="OneTimeSpeedBooster クラス"></a>
### 2.3.32 OneTimeSpeedBooster クラス

**Remarks**

マクロ高速化<br>
マクロの高速化に寄与するプロパティを設定する｡

t-hom’s diary<br>
VBA マクロの高速化のためのApplication設定をクラスモジュールにまとめる<br>
https://thom.hateblo.jp/entry/2017/03/19/113657<br>

**Example**

```
With Using.CreateObject(New OneTimeSpeedBooster)

   'メイン処理

End With
```

**Dependent**

* [IUsing](https://github.com/RelaxTools/Hidennotare/wiki/IUsing)

**History**

|Date|Version|Note|
|---|---|---|
|2019-05-22|Ver.1.0.0|新規作成|
|2019-08-19|Ver.1.0.1|ブックが存在しない場合にCalculationの指定でエラーになる不具合を修正|
