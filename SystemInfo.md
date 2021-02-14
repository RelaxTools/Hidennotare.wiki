<a name="SystemInfo クラス"></a>
### 2.3.48 SystemInfo クラス

**Remarks**

SystemInfoクラス<br>
**このクラスは Staticクラス(Attribute VB_PredeclaredId = True) です。**

**Dependent**

* None

**History**

|Date|Version|Note|
|---|---|---|
|2019-01-01|Ver.1.0.0|新規作成|

---
<a name="GetOSArchitecture"></a>
#### 2.3.48.1 GetOSArchitecture(SystemInfo)

**Syntax**

```
ret = SystemInfo.GetOSArchitecture()
```

**Parameters**

なし

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|OSArchitecture|OSのアーキテクチャ(32bit/64bit)の定数を返却|


**Remarks**

OSBit数取得<br>

**Example**

* None

**See also**

* [SystemInfo.GetOSVersion](https://github.com/RelaxTools/Hidennotare/wiki/SystemInfo#GetOSVersion)

---
<a name="GetOSVersion"></a>
#### 2.3.48.2 GetOSVersion(SystemInfo)

**Syntax**

```
ret = SystemInfo.GetOSVersion()
```

**Parameters**

なし

**Return Value**

|Name|Data type|Description|
---|---|---
|ret|OSArchitecture|OSの種類/バージョン(WindowsXP,Vista,7,8,10)の定数を返却|


**Remarks**

OSVersion取得<br>

**Example**

* None

**See also**

* [SystemInfo.GetOSArchitecture](https://github.com/RelaxTools/Hidennotare/wiki/SystemInfo#GetOSArchitecture)
