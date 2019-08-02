### 2.3.32 OrderedDictionary クラス

**Remarks**

DictionaryのKeyの追加順を保証します。<br>
Dictionary クラスをコンポジット（移譲）したクラス。<br>
使用方法についてはDictionaryを参照。

* IDictionary I/F を使用する必要がある。
* 本家と異なる点。For Each を使う場合には XX.Keys を省略できない。
* Orderd なので追加順を維持するため削除のパフォーマンスは悪いので注意。

**Implements**
* ICursor
* IDictionary
* ICompatibleProperty
* INewInstance

**Sample**

```
Dim dic As IDictionary
Set dic = New OrderedDictionary

dic.Add Key, Value
```
