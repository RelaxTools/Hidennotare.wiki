<a name="OrderedDictionary クラス"></a>
### 2.3.36 OrderedDictionary クラス

**Remarks**

DictionaryのKeyの追加順を保証します。<br>
Dictionary クラスをコンポジット（移譲）したクラス。<br>
使用方法についてはDictionaryを参照。
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

- IDictionary I/F を使用する必要がある。
- Orderd なので追加順を維持するため削除のパフォーマンスは悪いので注意。

**Implements**
* [ICursor](https://github.com/RelaxTools/Hidennotare/wiki/ICursor)
* [IDictionary](https://github.com/RelaxTools/Hidennotare/wiki/IDictionary)
* [ICompatibleProperty](https://github.com/RelaxTools/Hidennotare/wiki/ICompatibleProperty)
* [INewInstance](https://github.com/RelaxTools/Hidennotare/wiki/INewInstance)

**Sample**

```
Dim dic As IDictionary
Set dic = New OrderedDictionary

dic.Add Key, Value
```
