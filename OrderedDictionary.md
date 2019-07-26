### 2.2.3 OrderedDictionary クラス

**Remarks**

Dictionary クラスをコンポジット（移譲）したクラス。<br>
Keyの値が追加順を保証します。

* IDictionary I/F を使用する必要がある。
* 本家と異なる点。For Each を使う場合には XX.Keys を省略できない。
* Orderd なので追加順を維持するため削除のパフォーマンスは悪いので注意。

**Implements**
* ICursor
* IDictionary
* IDictionaryAccessor
* INewInstance

**Sample**

```
Dim dic As IDictionary
Set dic = New OrderedDictionary

dic.Add Key, Value
```

