# NoteRAG 验收脚本（tools\qa）

这些脚本不是为了"跑一次交差"，而是为了让下面这几类结论**可复现**。
全都只用本机已有的东西（Python 3 / .NET Framework csc / Inno Setup / innoextract），
不需要额外装依赖。

## 先看这一条

`_test_migration.py` 是这里最重要的一个。安装器里那段搬旧数据目录的 Pascal 代码，
是本工程唯一会碰「用户数据」的地方，写错就是"知识库不见了"。
它把 NoteRAG.iss 里的三个函数**原样抽出来**，配一个只做迁移、别的什么都不干的
测试脚本，在 D:\NoteRAG\tmp_migtest 下的假目录上跑三个场景：

  S1 干净机首装      没有旧目录 → 应什么都不做
  S2 正常升级迁移    旧数据整体搬到 engine\data、weknora.db 改名 noterag.db、旧目录整个消失
  S3 旧库被占用      数据一个字节都不能删；只删旧的引擎 exe；并如实报告"没搬成"

跑法：`python _test_migration.py`（它是唯一入口，会自己调 _lint_iss.py 自检）

**改过安装器之后必须重跑它。** 本版就是靠它抓到 CreateDir 只建一层目录那个 bug 的 ——
那个 bug 不报错、安装返回码正常、日志里看不出来，但每个升级用户都会碰到。

## 各脚本分工

| 脚本 | 作用 | 何时跑 |
|---|---|---|
| `noterag\build.ps1` | 用 .NET Framework `csc.exe` 编译主程序和 COM 加载项，打印两份产物 SHA-256；无需启动 Bash | 修改 C# 后 |
| `run_core_tests.ps1` | 编译并运行核心回归测试：来源定位、同名歧义、SSE、索引扫描/取消、引擎登录异常、模型连接分类、聊天取消 | 修改核心逻辑后；无需模型凭证 |
| `check_configured_chat_service.ps1` | 使用本机已保存的对话服务配置请求一次 `/models`，只输出模型连接分类，不输出密钥或响应正文 | 核对已配置服务时 |
| `_lint_iss.py` | 体检 .iss 的 [Code] 段：块注释里的花括号（Pascal 注释不嵌套）、行首 `#`（会被 ISPP 当预处理指令）、注释未闭合 | 改过 .iss 就立刻跑，比编译快得多 |
| `_pack059.py` | 一条龙：先 lint → 调 ISCC 编译 → 产物指纹 → innoextract 解包核对（关键路径/不得残留 weknora/禁项）→ 三份加载项 DLL 比 sha256 | 出包时 |
| `_verify_pkg059.py` | 包内文件 vs 源码编译产物**逐字节**比对（主程序 exe、加载项 dll、两个 PIA），再对包内文件做关键字符串自检 | 出包后 |
| `_test_migration.py` | 上面说的迁移实测 | 改过迁移代码后 |
| `_verify059_com.py` | 用**一次性 CLSID**（HKCU，指向新编译的 DLL）走 CoCreateInstance(CLSCTX_LOCAL_SERVER)，验证激活成功、7 个回调可绑定、反面用例被拒、跨进程 Invoke 取回 Ribbon XML 并逐项核对 | 改过加载项后 |
| `_run_probe059.py` + `_probe059.cs` | 进程内探针：程序集引用、内嵌资源、图标位图、Image→IPictureDisp 的 QI、GetButtonImage 全链路 | 改过加载项图标后 |
| `_verify_e2e.py` | 针对**已安装目录**那份 DLL 的端到端验收（走正式 CLSID） | 装完之后 |
| `_where_dll.py` | 全盘找出所有 NoteRAG.Connect.dll 并比 sha256 | 怀疑"到底加载的是哪一份"时 |

## 几条硬规矩（血换来的）

1. **一次性实验必须用一次性 CLSID。** 曾因复用正式 GUID 差点误删正式注册。
2. **判"加载项有没有跑起来"，不要去找 NoteRAG.Connect.dll。**
   托管程序集**不会**出现在进程模块列表里 —— PSAPI 和 .NET 的 Process.Modules 两套口径
   实测都不列。正确判据是：代工进程 dllhost.exe 里有没有 mscoree/clr，
   以及 %TEMP%\NoteRAG-connect.log 里有没有 OnConnection / GetCustomUI 记录。
3. **编程语言层面的三个坑**（都已在脚本里加了自动检查或注释）：
   - Pascal 的块注释 `{ }` **不嵌套**。注释正文里出现一个右花括号就提前结束注释，
     后面被当代码，报 PreprocessingError 且行列号指向真正原因之后，极难定位。
   - Inno 的 Pascal Script **没有 DirMove**；建目录必须用 `ForceDirectories`（递归），
     `CreateDir` 只建一层。
   - 行首的 `#` 会被 ISPP 当成预处理指令，所以拼换行的 `#13#10` 不能落在行首。
4. **Inno 的 `SaveStringToFile` 写的是 ANSI（本机 GBK），不是 UTF-8。** 读它要按 GBK 兜底。
5. **`CreateAppDir=no` 时 `{app}` 会退化成 `C:\Windows`。** 写测试脚本时务必把
   `ExpandConstant('{app}')` 打印出来断言，否则会出现"迁移函数在错的目录上什么都没做、
   却看起来像迁移逻辑没生效"这种假象。
6. 加载项注册表实验使用一次性 CLSID；不要为验证复用正式 GUID。C# 构建走 `noterag\build.ps1`，不需要手工调用注册表工具。
7. 工具：`innoextract` 在 `D:\NoteRAG\tools\innoextract\`（须带 libbz2-1.dll，cwd 设为该目录）。
   注意它声明支持到 Inno Setup 6.7.0，本机 ISCC 是 6.7.3 —— 实测解 0.5.9 包正常，
   但将来若解包失败，先怀疑这个版本差。
