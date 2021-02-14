<a name="NewPowerPoint クラス"></a>
### 2.3.28 NewPowerPoint クラス

**Remarks**

別プロセスPowerPoint起動<br>
起動時ではなく最初の参照時にPowerPointを起動するため注意。<br>

**Example**

```
With Using.NewInstance(PowerPoint.NewInstance())
   .Args(1).GetInstance
End With
```

**Dependent**

* [IUsing](https://github.com/RelaxTools/Hidennotare/wiki/IUsing)

**History**

|Date|Version|Note|
|---|---|---|
|2019-05-22|Ver.1.0.0|新規作成|

