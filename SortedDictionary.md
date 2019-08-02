### 2.3.42 SortedDictionary クラス

**Remarks**

DictionaryのKeyのソート順を保証します。<br>
Dictionary クラスをコンポジット（移譲）したクラス。<br>
使用方法についてはDictionaryを参照。<br>

ソート順を変更(BinaryCompare以外)する場合、コンストラクタで<br>
IComparer I/F に対応したクラスのインスタンスを渡してください。

* IDictionary I/F を使用する必要がある。
* 本家と異なる点。For Each を使う場合には XX.Keys を省略できない。

**Implements**
* ICursor
* IConstructor
* IDictionary
* ICompatibleProperty
* INewInstance

**Sample**

```
Dim dic As IDictionary
Set dic = New SortedDictionary

dic.Add Key, Value
```
