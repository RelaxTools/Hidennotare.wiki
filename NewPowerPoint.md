<a name="NewPowerPoint クラス"></a>
### 2.3.29 NewPowerPoint クラス

**Remarks**

別プロセスPowerPoint起動<br>
Usingクラスと併用してください<br>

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

