<a name="SortedDictionary クラス"></a>
### 2.3.40 SortedDictionary クラス

**Remarks**

DictionaryのKeyのソート順を保証します。<br>
Dictionary クラスをコンポジット（移譲）したクラス。<br>
使用方法についてはDictionaryを参照。<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

ソート順を変更(BinaryCompare以外)する場合、コンストラクタで<br>
IComparer I/F に対応したクラスのインスタンスを渡してください。

* [IDictionary I/F を使用する必要がある。](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary I/F を使用する必要がある。)

**Implements**
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

**Sample**

```
Dim dic As IDictionary
Set dic = SortedDictionary.NewInstance

dic.Add Key, Value
```
