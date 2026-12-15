# SigDiff：比对 WPS 与微软 Word 的对象模型

只读两份互操作程序集的元数据（不加载、不执行），回答三个问题：

1. 两边都有的接口里，有没有签名不一样的成员？
2. 一边有、另一边没有的成员有哪些？
3. 微软那边的成员顺序，在 WPS 里是不是原样排在最前面？（排在中间的话，同一个调用会落到不同的位置，一份代码就不能通用。）

## 怎么跑

在仓库根目录：

```powershell
# 1. 两份互操作程序集
powershell -ExecutionPolicy Bypass -File tools\New-Interop.ps1                                   # WPS → lib\interop\
powershell -ExecutionPolicy Bypass -File tools\New-Interop.ps1 -Source MicrosoftWord -OutputDir $env:TEMP\dbm-ms

# 2. 比对（先 dotnet build tools\SigDiff，再运行生成的 SigDiff.dll）
dotnet build tools\SigDiff
dotnet tools\SigDiff\bin\Debug\net11.0\SigDiff.dll $env:TEMP\dbm\Interop.Microsoft.Office.Interop.Word.dll lib\interop\Interop.Word.dll
```

第三个参数可选，填一个接口名（如 `Word.StoryRanges`）会把该接口在两边的全部成员签名逐行打印出来。

## 结论怎么读

- "both sides have the member but the signature differs" 必须是 0；
- "relative order differs" 和 "WPS extras inserted before the end" 必须是 0；
- "MS-only members (missing in WPS)" 里如果出现你要用的成员，就不能在代码里用。

最近一次的结果记录在 `docs\引擎兼容性记录.md`。
