; ============================================================================
;  NoteRAG 安装包构建脚本（Inno Setup 6）
;
;  设计要点：
;   1. 【0.5.3 重大修正】安装需要管理员权限（PrivilegesRequired=admin）。
;      原因：COM 类注册必须写进 HKLM，不能只写 HKCU。
;      实测证据（0.5.2 期间的受控实验）：
;        · HKCU 下把 CLSID / InprocServer32 / ProgID 全部写全，
;          用 winreg / RegOpenKeyExW 都能读到，HKCR 合并视图里也看得到，
;          Created Categories、Assembly、Class、CodeBase 一个不缺；
;        · 但 ole32!CoCreateInstance 返回 0x80040154 (REGDB_E_CLASSNOTREG)，
;          直接调 mscoree.dll!DllGetClassObject 返回 0x80070002，
;          且对一个**根本不存在的 CLSID** 返回完全相同的 0x80070002；
;        · 把同一份注册镜像到 HKLM\SOFTWARE\Classes 后，
;          CoCreateInstance 立刻变成 0x00000000、CLSIDFromProgID 也成功。
;      结论：.NET 的 COM 垫片 mscoree.dll 不读 HKCU\Software\Classes 的类注册，
;      只认 HKLM\SOFTWARE\Classes。这是 0.5.1/0.5.2 里
;      「OneNote 能列出 NoteRAG，但一加载就失败，LoadBehavior 从 3 跌回 2，
;        界面显示『非活动应用程序加载项』」的唯一根因。
;      注意：写 HKLM 的 Classes 仍需区分 64 位 / 32 位两个视图
;      （HKLM\SOFTWARE\Classes 与 HKLM\SOFTWARE\Classes\Wow6432Node），
;      见 [Code] 的 RegisterAddin()。
;      Office 加载项登记（LoadBehavior）不受此影响，仍可写 HKCU；
;      本脚本同时写 HKLM 与 HKCU 两份，覆盖面更广。
;   2. 目录结构必须保持 <根>\noterag\NoteRAG.App\NoteRAG.exe 与
;      <根>\weknora\WeKnora-lite.exe 的相对关系：程序靠"从 exe 所在目录上溯
;      2 级 + 校验 weknora\WeKnora-lite.exe 是否存在"来定位引擎。
;      当前布局下 exe 位于 <根>\noterag\NoteRAG.App\，上溯 2 级正好是 <根>，成立。
;      另注：加载项 NoteRAG.Connect.dll 与主程序 NoteRAG.exe 分处
;      noterag\NoteRAG.Connect\ 与 noterag\NoteRAG.App\ 两个兄弟目录，
;      加载项不能只看自己所在目录找主程序（见 Connect.cs 的 Launch 候选路径）。
;   3. 注册表全部在 [Code] 里手写，原因：InprocServer32\CodeBase 必须是
;      file:/// 形式的正斜杠 URL，而 Inno 的 [Registry] 段不做斜杠转换。
;   4. 安装包内不含 .env.lite：引擎的 JWT_SECRET / SYSTEM_AES_KEY 由
;      NoteRAG.exe 首次运行时随机生成并注入，避免把开发机密钥分发出去。
;   5. 安装包内不含 weknora\data\：那是用户知识库（SQLite）所在，属用户数据，
;      按需求"安装包不带笔记数据"必须排除；卸载时亦用 dirifempty 保护它。
;      引擎按 CWD（= <根>\weknora）搜索 ./config 与 ./data，故路径相对关系成立。
;   6. 主程序目录用 {autopf}（= 系统 Program Files），不再用 {localappdata}：
;      COM 注册已升为机器级（HKLM），若 DLL 还留在某个用户的私有目录里，
;      其他用户登录时机器级注册会指向一个读不到的路径。
;      另据 OneNote 插件开发的社区经验：**加载项 DLL 必须位于 Program Files**，
;      放在用户私有目录（%LOCALAPPDATA% / 自建目录）OneNote 可能直接拒载且不报错。
;      这是坚持 {autopf} 的第二个理由。
;   7. 【0.5.4 新增】ArchitecturesInstallIn64BitMode=x64compatible。
;      原因：Inno 安装器进程本身是 32 位，不声明 64 位安装模式时 {autopf} 会解析成
;      C:\Program Files (x86)。虽同属系统程序目录，但本机 OneNote 为 64 位、
;      加载项跑在 64 位 CLR 上，装进 64 位 C:\Program Files 语义更正确，
;      也避开个别环境下的目录策略差异。
;   8. 【0.5.4 重大修正】Connect.cs 的 Ribbon XML 命名空间由
;        http://schemas.microsoft.com/office/2006/01/customui
;      改为
;        http://schemas.microsoft.com/office/2009/07/customui
;      原因：OneNote 2007 没有 Ribbon，因此从未实现 2006/01 命名空间；
;      OneNote 2010 起才引入 Ribbon，实现的是 2009/07。返回 2006/01 的 XML 时，
;      OneNote 解析 Ribbon 失败 → 把加载项判为「运行错误」→ 将 HKCU 的
;      LoadBehavior 由 3 改写为 2 → 界面显示「非活动应用程序加载项」、
;      勾选启用无效、选项卡永不出现。
;      这与第 1 条（HKLM 类注册）是**两个独立叠加的故障**，必须同时修好 ——
;      这也是 0.5.3 只修第 1 条后仍看不到选项卡的原因。
;   9. 【0.5.4 新增】安装 / 升级时顺带清理 OneNote 的加载项禁用记录
;      （HKCU\Software\Microsoft\Office\{15.0,16.0}\OneNote\Resiliency 下的
;        DisabledItems 与 CrashingAddinList）。
;      OneNote 一旦因加载失败把某加载项记入禁用名单，此后即使 LoadBehavior=3
;      也不会再尝试加载；不清掉它，修复就"看起来没生效"。
;      范围只限 OneNote，不动 Word / Excel / Outlook 的同类记录。
;  10.【0.5.5 重大修正】PathToFileUrl() 不再对空格做 %20 编码。
;      .NET 的 COM 垫片把 %20 当字面字符去拼路径，导致 ERROR_FILE_NOT_FOUND
;      (0x80070002)，加载项加载失败。0.5.0~0.5.4 因安装路径无空格而侥幸未发作，
;      0.5.3 改用 C:\Program Files 后才暴露 —— 这是"装到 Program Files 之后
;      反而彻底不出现选项卡"的直接原因。详见该函数的注释。
;      至此，"选项卡不出现"共有四个独立叠加的原因，缺一不可：
;        ① COM 类注册只写 HKCU（mscoree 只认 HKLM）        —— 0.5.3 修
;        ② Ribbon XML 命名空间用了 2006/01（OneNote 只认 2009/07） —— 0.5.4 修
;        ③ 加载项禁用记录未清（Resiliency）               —— 0.5.4 修
;        ④ CodeBase 被 %20 编码（路径含空格时发作）        —— 0.5.5 修
;  11.【0.5.6 重大修正】不再往 HKCU 写加载项登记，并主动删掉 HKCU 的那份。
;      第五个原因：HKCU 的 LoadBehavior 会**盖住** HKLM 的。
;      此前 RegisterAddin() 同时写 HKLM 与 HKCU 两份、都写 3，看起来更保险，
;      实际却制造了一个"用户级开关"：OneNote 只要有一次加载不顺，就会把 HKCU 那份
;      改写为 2（= 启动时加载但不连接 = 界面上的"非活动应用程序加载项"），
;      而 2 优先于 HKLM 的 3 ⇒ 此后无论 HKLM 怎么写 3，OneNote 都不再尝试加载。
;      实测时间线（本机 2026-09-28）：16:05:34 安装器写入 3 → 16:05:58 OneNote 启动
;      → 16:05:59 HKCU 那份被改写为 2（注册表键 LastWriteTime 可证）。
;      做法：只写 HKLM（机器级、所有用户可见），HKCU 那份改为**主动删除**，
;      把"是否加载"的判断权交回 HKLM，同时也让"重新启用"有干净的起点。
;      注：Office 官方文档列出的加载项位置本就同时包含
;      HKCU\Software\Microsoft\Office\<App>\Addins 与 HKLM 下的同名分支，
;      只保留 HKLM 一份是受支持的形态。
;  12.【0.5.7 重大修正】补上 AppID + DllSurrogate —— 第六个、也是最后一个根因。
;
;      ★ 一句话：OneNote 桌面版**不在自己的进程里**加载 COM 加载项，
;        而是让 Windows 起一个「COM 代工进程 dllhost.exe」来承载它。
;        没有 DllSurrogate 登记，OneNote 就**静默拒绝**加载 —— 不报错、不写日志、
;        连 mscoree.dll 都不会被拉起，只在界面上留下「未加载。加载 COM 加载项时
;        出现运行错误。」，并把 HKCU 的 LoadBehavior 由 3 改写成 2。
;
;      官方依据（微软自己的 OneNote 加载项调试博文，原文）：
;        "When OneNote runs your toolbar addin your app is not running on OneNote.exe
;         instead we are using COM and a DLL surrogate. The app which has the DLL
;         surrogate is actually DllHost.exe"
;      社区教程同样把这一条列为「最重要」：
;        「没有 DllSurrogate，OneNote 会静默拒绝加载 AddIn!」
;      主流 OneNote 加载项 OneMore 的 register-onemore.reg / setregistry.ps1
;      也都登记了 AppID{DllSurrogate=""} + CLSID{AppID={GUID}}。
;
;      本机受控实验（2026-09-28）——这是本案唯一能解释全部现象的结论：
;        · OneNote 启动后 +3 秒把 HKCU\...\Addins\NoteRAG.Connect 写成 LoadBehavior=2
;          （= 它「试过并且失败」）；
;        · 但整轮启动里 OneNote 进程 195 个模块中**从来没有** mscoree.dll / clr.dll /
;          mscorlib（每 0.25 秒采样 40 秒，一次都没出现）；
;        · 加载项自己的日志零条记录；Fusion 程序集绑定日志零个文件。
;        ⇒ 「试过」与「CLR 从未启动」并存，唯一的解释就是：它没在 OneNote 进程里试，
;          而是在等一个代工进程，而代工进程因为没有 DllSurrogate 起不来。
;
;      补上之后立刻通了（同一台机器、同一份 DLL，只加这两项注册）：
;        · CoCreateInstance(CLSCTX_LOCAL_SERVER) 从失败变成 0x00000000；
;        · 系统随即拉起一个 dllhost.exe，其模块里出现
;          mscoree.dll / clr.dll / mscorlib.ni.dll；
;        · 让 OneNote 亲自加载，日志出现完整序列：
;          OnConnection connectMode=ext_cm_Startup → OnAddInsUpdate
;          → GetCustomUI RibbonID="Microsoft.OneNote" -> 506 chars → OnStartupComplete；
;        · HKCU 的 LoadBehavior 不再被改写成 2（= OneNote 认可加载成功）。
;
;      因此本版在 RegisterAddinView() 里增写三项：
;        CLSID\{...}          -> AppID        = {CLSID}
;        CLSID\{...}          -> Programmable = ""（标记可被后期绑定调用）
;        Classes\AppID\{CLSID} -> DllSurrogate = ""（空值 = 用系统自带 dllhost.exe）
;      卸载时在 UnregisterAddinView() 里对等删除 AppID 键。
;
;      另注：0.5.6 及更早之所以一直没发现，是因为前五个原因（HKLM 类注册、
;      Ribbon 2009/07 命名空间、Resiliency 禁用记录、CodeBase %20、HKCU 覆盖）
;      每一个都真实存在且都被逐一修掉了，只是「还差最后一颗螺丝」。
;  13.【0.5.7 修正】Connect.cs 的 ClassInterface 由 None 改为 AutoDispatch。
;      原因：功能区按钮的回调（onAction="OnOpenPanel"）是 Office 在 IDispatch 上
;      「按方法名」做后期绑定找出来的。ClassInterfaceType.None 表示不为类生成类接口，
;      此时 IDispatch 只会落到第一个派生自 IDispatch 的已实现接口（这里是
;      IDTExtensibility2），类自己声明的公有方法在 IDispatch 上找不到。
;      实测（跨进程，与 OneNote 取用方式一致）：
;        None         -> GetIDsOfNames("OnOpenPanel") = 0x80020006 DISP_E_UNKNOWNNAME
;        AutoDispatch -> 返回正常 DISPID，三个回调均可绑定
;      表现上的差别很隐蔽：选项卡照常出现，索引/设置按钮却毫无反应，
;      而且因为加载本身是成功的，HKCU 的 LoadBehavior 也不会跌回 2。
;      这两个修正共同构成本版要点的完整闭环。
;
;  14.【0.5.8 重大修正】安装器预建引擎数据目录并开放写权限 —— 第八个根因，
;      **只在干净机首装才会暴露**（开发机装在 D:\ 下永远复现不了）。
;
;     ★ 一句话：引擎把自己的 SQLite 库写在"相对工作目录"的 ./data/weknora.db，
;       而它的工作目录由 EngineManager.cs:67-69 设为引擎 exe 所在目录 = {app}\weknora。
;       {app} 自 0.5.3 起是 {autopf}（C:\Program Files），**普通用户默认不可写**，
;       于是引擎启动时 os.MkdirAll("data") 失败、initDatabase 返回致命错误、进程退出。
;       安装器 [Run] 又以 runasoriginaluser 以普通令牌启动 NoteRAG.exe，必然踩中。
;
;     上游引擎源码（internal/container/container.go，DB_DRIVER=sqlite 分支）：
;         dbPath := os.Getenv("DB_PATH")
;         if dbPath == "" { dbPath = "./data/weknora.db" }      // 相对 CWD
;         if err := os.MkdirAll(dir, 0o755); err != nil {
;             return nil, fmt.Errorf("failed to create SQLite data directory %s: %w", dir, err)
;         }
;       本地文件存储同理走 ./data/files，故整个 ./data 都需要可写。
;
;     本机受控实验（2026-09-30，成功判据 = 主程序自己的就绪探测
;     GET :8080/api/v1/auth/config 返回 200）：
;       A) CWD=已安装目录、DB_PATH 未设（现状）        -> 启动即退出，退出码 2，无 data 目录
;       B) CWD=已安装目录、DB_PATH 指向可写目录        -> HTTP 200，3 秒就绪，DB 1,417,216 字节
;       C) CWD=可写目录、DB_PATH 未设                  -> HTTP 200，2 秒就绪，data\ 自动生成
;       A×C 只差"工作目录可不可写"；A×B 只差"数据库路径可不可写" => 根因确认。
;     另实测：非管理员进程在 C:\Program Files\NoteRAG\weknora\ 建目录/写文件均返回拒绝访问。
;
;     修复（[Dirs] 增一行，并配一条对称的 dirifempty 卸载清理）：
;         Name: "{app}\weknora\data"; Permissions: users-modify
;         Type: dirifempty; Name: "{app}\weknora\data"   （置于 {app}\weknora 之前）
;     只放开 weknora\data 这一个目录（用户知识库所在），不动 weknora 本体。
;
;     备选方案（本版未采用）：由程序注入 DB_PATH=%LOCALAPPDATA%\NoteRAG\data\weknora.db
;     把用户数据搬出 Program Files。架构上更干净，但会改变数据落地位置、涉及既有库迁移，
;     交接文档 §8.7 已评估过"移目录会静默孤立既有库、引入迁移成本"而否决。
;
;  15.【0.5.9】品牌去痕迹 + 图标 + 中文安装界面 + 旧布局迁移。
;
;     (a) 面向用户的一切都不再出现底层引擎的名字 "weknora"：
;         · 引擎可执行文件装成 NoteRAG-Engine.exe（源文件在仓库里仍叫
;           WeKnora-lite.exe —— 那是上游产物，属"底层代码"，且许可证要求保留出处）；
;         · 安装目录由 {app}\weknora 改为 {app}\engine；
;         · 数据库文件名由 weknora.db 改为 noterag.db（由程序经 DB_PATH 显式指定）；
;         · 界面文案、文档里的引擎名统一改为 NoteRAG-Engine.exe。
;         开源组件的许可证与版权声明按 MIT/Apache 等协议要求随包分发，
;         放在 {app}\docs\licenses\ 下 —— 属"底层代码"范畴，与界面无关。
;
;     (b) 旧布局迁移（MigrateLegacyLayout，见 [Code]）—— ★ 这是本版风险最高的一段，
;         因为它要动用户的知识库，必须做到"搬得动就搬、搬不动一个字节都不删"：
;           旧：{app}\weknora\data\weknora.db      → 新：{app}\engine\data\noterag.db
;         配合 [Setup] 的 AppMutex + CloseApplications：升级前先让用户把正在运行的
;         NoteRAG 关掉，否则文件被占用、搬不动 —— 那种情况下宁可留下旧目录不删，
;         也绝不半途删掉用户数据。开发机多年验证过的教训："删目录"这一步永远是
;         最后一个动作，且必须以"目标已经就位"为前提。
;
;     (c) 安装界面中文：Inno Setup 官方语言包**不含中文**（只有日/韩/泰等 29 种），
;         所以旧版那句 `Name: "chinese"; MessagesFile: "compiler:Default.isl"`
;         只是给英文消息起了个中文名字，界面全程英文。
;         现改用随包的中文语言文件 installer\lang\ChineseSimplified.isl
;         （来自 jrsoftware/issrc 的官方非官方翻译，296 条消息与本机 Inno 逐条对齐）。
;
;     (d) 图标：SetupIconFile 让安装包本身有品牌图标；WizardSmallImageFile 是向导
;         右上角小图。两者的素材都由 assets\_build_assets.py 从 noterag-logo.svg 生成。
;
;  16.【0.5.10】引擎自动启动 + 首次配置向导弹窗 + 高分屏文字发虚修复 + 联网表述纠正。
;     本版**不改安装行为、不动注册表、不动目录布局** —— 只有应用侧（NoteRAG.App）的改动，
;     所以升级路径与 0.5.9 完全一致（AppMutex + CloseApplications 关掉运行中的程序即可）。
;
;     (a) 引擎自动启动（需求 1）：模型服务已配置时，主面板启动后自动拉起引擎，
;         不必用户每次去「知识库」页手点。判据 = UseOllama 或 LlmApiKey 非空；
;         单实例广播唤起的路径（ActivatePanel）也补了这一次尝试。只在本次进程内试一次，
;         失败不反复拉起，由「知识库」页给出原因与重试。
;
;     (b) 首次运行配置向导（需求 2）：与 Ui\SetupGuideDialog.cs 对应。判据是
;         state.json **从未存在过**（StateStore.FirstRun），弹之前先落盘"已弹过"，
;         所以弹窗期间被强杀也不会第二次弹。不提供"不再提示"勾选 —— 它天然只出现一次。
;
;     (c) ★ 高分屏文字发虚（需求 3）★：根因不是字体，是程序没向 Windows 声明 DPI 感知，
;         于是 150% 屏上 Windows 把整张 900x620 的画面**当位图放大 1.5 倍**再贴屏，
;         文字/图标/边线/圆角一起糊。三条"便宜路子"（运行期 UNAWARE_GDISCALED、
;         官方兼容性开关 ~ GDIDPISCALING、构建期开关）都实测**逐像素无改善**，已排除：
;         WinForms 连标准控件都是先画进内存位图再贴屏，GDI 缩放够不到。
;         最终做法 = Program.Dpi.Initialize() 声明 SYSTEM_AWARE(-2) + 读屏幕 DC 的
;         GetDeviceCaps(LOGPIXELSX)/96 得到 Theme.Scale + 界面所有像素常量过 Theme.S()。
;         字体用磅(pt)，GDI+ 按设备 DPI 自动换算，**不需要**改，也不该改。
;         副显示器若缩放不同，退回"整张缩放"（略糊但不错位），属优雅降级。
;         本版顺带修掉 SetupGuideDialog 的一个显示缺陷：原先控件直接挂在 BackColor=Edge
;         的窗体上，Label 背景透明会继承灰底，整块弹窗成了灰色、浅灰字几乎看不见；
;         现改为内容装在白底 body 面板里，窗体那圈灰只留作 2px 外缘线。
;
;     (d) 联网表述纠正（需求 4）：原"数据不出本机 / 内容不会离开这台电脑"在用云端模型时
;         不成立。界面 4 处 + 文档改为"本机存储 · 云端模型可选"，并明确写清
;         "提问时，问题与检索到的笔记片段会发送到你配置的模型服务"。
;
;     (e) 顺带修一处会让「启动引擎」永久失败的真缺陷：ProcessStartInfo.EnvironmentVariables
;         首次访问时把环境变量塞进**不区分大小写**的字典，若同时存在 HTTP_PROXY 与
;         http_proxy（装过代理工具的机器很常见）会抛 ArgumentException，
;         导致**环境注入整体失败**（DB_PATH/JWT_SECRET/系统密钥全丢），引擎永远起不来，
;         而用户只看到一句看不懂的字典报错。修法见 Program.NormalizeEnvironment()：
;         同名（忽略大小写）去重；值不会丢，Windows 查环境变量本就不分大小写。
;
;  17.【0.5.11】对话可读性三项 + OneNote 功能区按钮图标加固。
;     同样**只动应用侧**，不改安装行为/注册表/目录布局，升级路径与 0.5.10 一致。
;
;     (a) 输入框字号偏小：原先跟着正文号（10.5pt），输入框四周留白多，同样的字号在那里
;         显得更小、更费眼。改用独立的 Theme.FontInput（12pt）。
;         注意 ChatPage 里必须**在 RoundedField.Inner 赋值之后**再设字号 ——
;         Inner 的 setter 会顺手把字体重置为正文号，设早了会被覆盖回去。
;
;     (b) ★ 模型回答不再原样显示 markdown ★
;         之前把模型返回的文本当纯文本画，"## 标题"、"|---|"、"**粗体**" 全部原样暴露，
;         长回答就是一大坨符号，既难读也显得"滚动很难受"。
;         新增 Ui\Markdown.cs：轻量 markdown 渲染器，支持
;         标题(#~######)、**粗体**、`行内代码`、[文字](链接)、有序/无序列表、
;         表格(带边框与表头)、代码块(等宽+白底框)、引用(左侧竖线)、分隔线。
;         中文逐字折行、英文尽量整词，超长串硬切。
;         Ui\ChatBubble.cs 接上：AI 气泡走 markdown，**用户气泡仍是纯文本**
;         （用户自己输入的字面内容不该被当成格式解析）。
;         ★ 一个只有运行时才暴露的坑 ★：气泡是"先问宽、再定宽"（PreferredWidth →
;         LayoutBubble），标题块的字体是在 Measure 里才生成的。若 NaturalWidth 直接
;         取自然宽度，会因 Fonts 仍是 null 而空引用崩溃。现在 MdDoc.NaturalWidth
;         会先整体 Measure 一遍兜底。
;
;     (c) 滚动手感：
;         ① 原实现每次重排（流式回答时每秒很多次）都无条件滚到底，用户想往上翻看
;            前面的内容会被一路拽回来。现在只在"本来就在底部"时才跟随；用户一旦
;            自己往上滚就停止自动跟随，直到他再滚回底部。发新问题时强制滚到底。
;         ② 新增 Ui\ScrollPanel.cs 接管 WM_MOUSEWHEEL：原生 AutoScroll 的滚轮步长
;            由内部滚动条决定、拿不到也改不了，手感发木。现在按"一次 3 行正文"换算
;            像素，并加一小段缓动；手动拖滚动条/按下鼠标时让位给用户。
;
;     (d) OneNote 功能区按钮：
;         ① 标签由「打开面板 / 一键索引 / 设置」压到两个字「打开 / 索引 / 设置」。
;            功能区大按钮的文字宽度由 Office 自己算，用户实测反馈"文字被挤成两行"。
;            OneNote 自带按钮的标签都很短（页面版本/隐藏作者），照这个路子压到两字，
;            任何按钮宽度下都能一行放下；完整说明留在 screentip/supertip 里。
;         ② 图标改用 OleCreatePictureIndirect 显式创建标准 OLE Picture。
;            本加载项的宿主是 COM 代工进程 dllhost.exe，OneNote 与它**跨进程**通信，
;            getImage 的返回值必须能被 COM 编排过去；一旦不能，OneNote 只会安静地
;            拿到 null、把按钮画成"没有图标"，不报错也不写日志。
;            现在走 oleaut32 的系统 Picture 对象（系统自带 proxy/stub），不再有
;            "能不能 marshal"的疑问；失败时退回原来的 AxHost 实现。
;         ③ ★ getImage 成功时也写诊断日志 ★
;            以前只有失败才记，于是"没有日志"既可能是调用成功、也可能是压根没被调用，
;            永远查不清。现在成功会记 `GetButtonImage OK id=... 32x32 pic=ok`，
;            下次遇到同类问题一眼可判。日志仍在 %TEMP%\NoteRAG-connect.log。
;
;  18.【0.5.12】三个"看着别扭"的收尾修复。
;
;     (a) ★ 输入框的字比同屏其它文字小一截 —— 根因在"两套换算口径" ★
;         这台机器系统 DPI = 144（150%）。界面上的文字是自绘的，走 GDI+，磅值按
;         **绘制那一刻 Graphics 的 DPI** 换算：12pt → 24px。
;         而 TextBox / ComboBox / CheckBox 这些**真正持有 HFONT 的原生控件**，
;         WinForms 给它们设字体时走 Font.ToHfont()，那一步用的是 **Font 对象内部
;         缓存的 DPI 度量（实测被算成 96）**：同一个 12pt 在输入框里只有 16px。
;         Δ = 2/3 —— 正是用户看到的"明显小一截"。
;         （实测证据：输入框 WM_GETFONT + GetObjectW 得到 lfHeight = -16；
;           同一份自绘 12pt 的 Font.Height = 32 / lfHeight = -24 属 144dpi 量级。）
;         修法：新增 Theme.NativePt(pt, style)，用 **GraphicsUnit.Pixel** 给原生控件，
;         像素值 = S(pt × 96 / 72)，绕开 Font.ToHfont 那套会缩水的换算。
;         注意：走 TextRenderer 的 Label 不受影响（它自己处理 DPI），
;               所以**只改原生控件，不要全局替换**。
;         注意：ChatPage 里仍必须**在 RoundedField.Inner 赋值之后**再设字体。
;
;     (b) ★ 安装时"向 OneNote 注册 NoteRAG 加载项"改为每次都默认勾选 ★
;         原来是 Flags: checkedonce —— 它的语义是"只在**首次安装**时勾上，
;         之后记住用户的选择"。用户一旦取消过，此后每次升级都不再自动勾，
;         而这一项不勾 = 注册表项全跳过 = 装完 OneNote 里**根本没有 NoteRAG 选项卡**
;         （用户只会看到"装好了但什么都没有"，极难自查）。
;         改法：**把 Flags 整段删掉**。
;         ★ 这里本身有一个坑 ★：一开始写成 `Flags: checked`，**编译直接失败**
;         （"Parameter Flags includes an unknown flag"）—— Inno 的 [Tasks] 没有
;         `checked` 这个 flag；规则恰好相反：**任务默认就是勾选的**，只有写
;         `unchecked` 才不勾。所以"每次安装都默认勾上"= 不写任何 Flags。
;
;     (c) ★ OneNote 功能区按钮：去掉 size="large"，改回 OneNote 惯用的小按钮 ★
;         ——这一条**推翻了 17(d) 的诊断**，以本条为准——
;         17(d)① 认为"文字挤成两行"是标签太长，把它从 4 字压到 2 字；
;         用户实测：**仍然被拆成"打/开""索/引""设/置"两行，而且图标完全不显示**。
;         真正的根因是**形态不匹配**：OneNote 的功能区比 Word/Excel **矮得多**，
;         它自带的按钮（页面版本、隐藏作者…）**清一色是小按钮**（图标在左、文字在右），
;         根本没有"大按钮"这种形态。我们硬写 size="large"，OneNote 只能往矮行里塞：
;         留给标签的宽度连一个汉字都放不下 → 文字换行；按钮顶部被裁掉 → 图标消失。
;         这解释了"压到 2 个字也无效"以及"回调日志显示 pic=ok、界面上却没有图标"
;         这个矛盾现象：getImage 确实被调用了、也确实返回了合法 IPictureDisp，
;         只是**画出来的控件被裁掉了上半部分**。
;         去掉 size 后回到默认小按钮，与对面的 OneNote 自带按钮同一套版式，
;         文字与图标应当同时恢复正常。
;         标签仍保留两个字（小按钮下也够用，且与 OneNote 自带按钮风格一致）。
;
;     (d) 文档同步：docs\NoteRAG-安装与首次配置指引-v0.5.13.md。
;
;  19.【0.5.13】★ 图标终于显示出来了 —— 找到了真正的根因，并修正 18(c) 的方向错误 ★
;     仍**只动应用侧**（加载项 DLL + 主程序版本号），不改安装行为/注册表/目录布局。
;
;     (a) ★★ 图标一直不显示的根因：跨进程递"位图对象"是递不过去的 ★★
;         症状回顾：`%TEMP%\NoteRAG-connect.log` 里 getImage 回调**成功返回**
;         （`GetButtonImage OK id=OpenNoteRAG 32x32 pic=ok`），IconRenderProbe 也验证过
;         对象本身完全正常（Type=1 PICTYPE_BITMAP、847 himetric ≈ 32px），
;         可 OneNote 界面上**一个图标都没有**，不报错、不写日志。
;         之前因此一直往"图标资源有问题""注册代理有问题"上查，全是死路。
;
;         真因：**加载项跑在独立进程里。**
;         OneNote 桌面版不把 COM 加载项装进自己的进程，而是交给 Windows 的 COM 代工进程
;         dllhost.exe（所以我们才必须注册 AppID\DllSurrogate）。于是 OneNote ↔ 加载项
;         是**两个进程**。而 IPictureDisp 的渲染入口是 `Render(hdc, x, y, cx, cy, ...)`，
;         HDC 是**进程私有**资源，跨进程拿不到 ⇒ 渲染静默失败 ⇒ 按钮只剩文字。
;         结论一句话：**能 marshal ≠ 能渲染。**
;         （原实现用 OleCreatePictureIndirect 造 oleaut32 的系统 Picture 对象，
;           论证是"系统自带 proxy/stub 一定能跨进程传递" —— 传递确实没问题，
;           但渲染不行。AxHost.GetIPictureDispFromPicture 兜底同理。）
;
;         正确做法（微软官方 OneNote 加载项示例即如此）：
;         **图标以 PNG 字节流（IStream）交给 OneNote，由 OneNote 自己解码。**
;         IStream 是标准编组接口（ole32 自带 proxy/stub），跨进程读没有问题。
;           · 根元素写 loadImage="LoadRibbonImage"
;           · 按钮用 image="noterag-xxx.png" 引用，回调按该字符串给流
;         参考：MSDN《Creating a OneNote 2010 Ribbon Add-in》/ KB2555352
;               （示例签名为 `public IStream OnGetImage(string imageName)`）。
;         实现要点：
;           · 新增顶层 public 类 PngIStream : IStream（只读包装，跨进程由 CCW 暴露）；
;           · `Read` 回写长度必须用 **WriteInt32**（pcbRead 是 ULONG*）——
;             官方示例那里写的 WriteInt64 是它自己的笔误，照抄会覆盖后面 4 字节；
;           · `Stat` 要如实报出 cbSize（type=STGTY_STREAM、grfMode=STGM_READ），
;             否则部分版本读不到内容；
;           · 两个回调都保留、都返回 IStream：LoadRibbonImage（当前 XML 用）与
;             GetButtonImage（旧 getImage 回调，作为退路 —— 它确定会被调用，日志有据）。
;             若哪天 loadImage 不被调用，把 image="…" 换成 getImage="GetButtonImage" 即可。
;
;     (b) ★ 修正 18(c)：size="large" 要**留着** ★
;         18(c) 去掉 size="large" 的理由是"OneNote 只有小按钮、没有大按钮形态"。
;         **这个判断是错的。** 实拍 OneNote 2024「开始」选项卡可确认，它自带的分组里
;         大量使用大按钮（粘贴、待办事项、重要、查找标记、发送页面、会议详细信息……），
;         形态都是"图标在上、文字在下"。
;         而 **Office 里小按钮是"每列竖排 3 个"** —— 我们正好 3 个按钮，
;         于是被排成一条**竖着的列表**（用户原话："就这样？？？"），完全不像功能区按钮。
;         ⇒ 恢复 size="large"，三兄弟并排、图标在上，与 OneNote 自带按钮同构。
;         先前"大按钮文字被拆成两行"的观感，很可能是**取不到图标导致按钮宽度算错**的连锁反应；
;         图标一旦正常，版式应随之正常（OneNote 自带的「会议详细信息」也会换行，属正常行为）。
;
;     (c) 文档同步：docs\NoteRAG-安装与首次配置指引-v0.5.13.md。
;
;  20.【0.5.14】Markdown 增量索引：按相对路径和 MD5 跳过未变化笔记；更新时先确认
;     新条目解析完成，再异步清理旧条目；文档列表分页读取失败时停止索引，避免误判为空库。
;     另外，索引结果显示新增/更新/跳过数量；不改界面布局、安装身份、COM CLSID 或数据目录。
;
;  21.【0.5.15】更新 DeepSeek 模型 ID：模型列表只显示 DeepSeek 官方当前 ID，移除 GPT 项；
;     旧配置中的 deepseek-chat / deepseek-reasoner / DeepSeek 地址下的 gpt-* 自动映射到现行 ID。
;  22.【0.5.16】Ribbon 分组名精简为 NoteRAG、按钮文字完整横排；无来源时隐藏来源区；
;  23.【0.5.17】DeepSeek 不再被当作嵌入服务；嵌入配置变更会更新模型并自动重建已有笔记向量；
;  24.【0.5.18】首次向导可确认下载本机 Ollama 与 BGE-M3，显示准备/索引进度，并自动完成首次索引；
;  25.【0.5.19】本地引擎 HTTP 400 显示服务端原因；邮箱已存在/密码不符时提示核对引擎账号；
;     有来源时显示笔记名，并通过 OneNote COM 按唯一页面标题跳转。
;  26.【0.5.20】本地默认嵌入切换为魔搭 Qwen3-Embedding-0.6B；首次/升级未就绪主动提示，下载索引窗支持最小化。
;  27.【0.5.21】首次向导与下载进度改用面向用户的模型/索引文案，隐藏运行组件实现细节。
;  28.【0.5.22】将小型本机运行文件预置到安装包，首次运行无需再下载；保留自定义向量模型设置。
;  29.【0.5.23】修复从 OneNote 功能区唤起时主窗口可能留在后台的问题。
;  30.【0.5.24】新增写作工具：Markdown 转富文本、常用模板、目录生成、命令面板与 AI 内容分析。
;  31.【0.5.25】修复窗口置前时从 user32.dll 错误导入 GetCurrentThreadId 导致启动异常。
;  32.【0.5.26】直接运行构建版时附带本地向量运行组件；设置失败时显示具体错误原因。
;  33.【0.5.27】模型与知识库 API 错误显示 HTTP 状态码及服务端说明。
;  34.【0.5.28】为本机向量服务精确放行 127.0.0.1，修复引擎 SSRF 校验阻断本地模型。
;  35.【0.5.36~0.5.38】来源胶囊文字被裁/圆角黑角修复；气泡动作行与正文改为全自绘（量宽与绘制同一套口径）；
;     有来源时点击胶囊可通过 OneNote COM 跳转到对应页面。
;  36.【0.5.39】气泡底色改为不透明，消除流式重绘时残留的鬼影。
;  37.【0.5.40】★ 流式回答残影根治 ★
;     ① 渲染合并到 40ms 节拍：不再为每个模型分片排一次"重解析 markdown + 全量重排 + 全量重绘"，
;        UI 线程不再被淹，绘制不再被饿死（顺带明显降低流式期间的 CPU 占用）；
;     ② 气泡布局改两趟：先定滚动位置，再按最终偏移摆气泡 —— 消除"按旧偏移摆好又被滚走"的中间态；
;     ③ 整段重排期间挂起绘制（WM_SETREDRAW），算完后一次性整块重画，中间状态不上屏。
;     升级路径与 0.5.10 一致（AppMutex + CloseApplications 关闭运行中的程序）。
;
;  编译：ISCC.exe /Qp D:\NoteRAG\installer\NoteRAG.iss
;  （HKLM64 / HKLM32 常量可在 [Code] 的 Reg* 函数中直接使用。）
; ============================================================================

#define AppName        "NoteRAG"
#define AppEdition     "开源版"
#include "version.generated.iss"
#ifndef AppVersion
  #define AppVersion     "1.0.8"
#endif
#ifndef AppFileVersion
  #define AppFileVersion "1.0.8.0"
#endif
#define AppPublisher   "NoteRAG"
#define SrcRoot        "D:\NoteRAG"
#define AppExeName     "NoteRAG.exe"
; 引擎：源文件保留上游原名，装到用户机器上换成本产品名。
; 目标名必须与 PathResolver.cs 的 EngineRels[0]（engine\NoteRAG-Engine.exe）一致。
#define EngineSrcExe   "WeKnora-lite.exe"
#define EngineExe      "NoteRAG-Engine.exe"
#define EngineDir      "engine"
; 图标素材（由 assets\_build_assets.py 生成）
#define IconFile       "D:\NoteRAG\assets\out\noterag.ico"
#define WizardImg      "D:\NoteRAG\assets\out\wizard-small-55.png"
; 中文语言文件（随工程分发，不依赖目标机上装没装 Inno；ShowLanguageDialog=no，只有这一种语言）
#define ChineseIsl     "lang\ChineseSimplified.isl"

; COM 注册常量（必须与 build.ps1 保持一致）
#define ComClsid       "{B3C7A11E-4D2F-4B8A-9C5E-1F6A7B8C9D0E}"
#define ComProgId      "NoteRAG.Connect"
#define ComTypeName    "NoteRAG.Connect.Connect"
#define ComAssembly    "NoteRAG.Connect, Version=" + AppFileVersion + ", Culture=neutral, PublicKeyToken=null"
; .NET 类别标记（CATID .NET object）：项目内 note_std.reg 一直有这一项，
; 但安装脚本此前漏写。补上以与参考注册文件保持一致。
#define NetCategory    "{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}"

[Setup]
AppId={{8F3E2B14-6C7A-4D9E-A1B2-3C4D5E6F7081}
AppName={#AppName}
AppVersion={#AppVersion}
AppVerName={#AppName} v{#AppVersion} {#AppEdition}
AppPublisher={#AppPublisher}
DefaultDirName={autopf}\{#AppName}
DisableDirPage=no
DefaultGroupName={#AppName}
DisableProgramGroupPage=yes
OutputDir={#SrcRoot}\dist
#ifdef UpdateOnly
OutputBaseFilename=NoteRAG-Update-{#AppVersion}
#else
OutputBaseFilename=NoteRAG-Setup-{#AppVersion}
#endif
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
; 【0.5.3 重大修正】必须提权安装：
;   COM 类注册要写 HKLM\SOFTWARE\Classes，用户级权限写不进去。
;   不提供 "PrivilegesRequiredOverridesAllowed=dialog" —— 那会让用户选
;   "仅为我安装"，从而退回写 HKCU 的老路，选项卡又会不出现。
PrivilegesRequired=admin
ArchitecturesAllowed=x86compatible
; 【0.5.4 新增】声明 64 位安装模式。
;   不加这一行时，因为安装器进程是 32 位，{autopf} 会解析成
;   C:\Program Files (x86)；加上之后才是 64 位的 C:\Program Files。
;   本机 OneNote 实测为 64 位，加载项也跑在 64 位 CLR 上，装进 64 位程序目录更正确。
ArchitecturesInstallIn64BitMode=x64compatible
; 【0.5.2 修正】旧注释声称"不区分位数，mscoree.dll 会被 WOW64 自动重定向"——
; 这是错的。安装器进程是 32 位，直接写 RootKey=HKLM 只会落到
;   HKLM\SOFTWARE\Classes\Wow6432Node\...（= 32 位视图）；
; 而本机 OneNote 实测为 64 位（C:\Program Files\Microsoft Office\root\Office16\ONENOTE.EXE，
; PE 头为 x64，16.0.20326.20158，Home2024Retail），它只读 64 位视图。
; 因此必须由 [Code] 显式写 HKLM64 与 HKLM32 两个视图，见 RegisterAddin()。
UninstallDisplayIcon={app}\noterag\NoteRAG.App\{#AppExeName}
UninstallDisplayName={#AppName} v{#AppVersion} {#AppEdition} - OneNote 个人知识库
AppCopyright=NoteRAG
ShowLanguageDialog=no
SetupLogging=yes

; ---- 0.5.9 新增：图标 ----
; SetupIconFile：安装包自身的图标（资源管理器里那个 exe 图标）
SetupIconFile={#IconFile}
; WizardSmallImageFile：向导页右上角的小图。缺了它向导右上角是一块空白。
WizardSmallImageFile={#WizardImg}

; ---- 0.5.9 新增：版本资源 ----
; 不写这几项时，Setup.exe 的"属性 → 详细信息"里公司/产品名都是空的，看起来像个来路不明的程序。
VersionInfoVersion={#AppFileVersion}
VersionInfoCompany={#AppPublisher}
VersionInfoDescription={#AppName} v{#AppVersion} {#AppEdition} 安装程序
VersionInfoProductName={#AppName}
VersionInfoProductVersion={#AppVersion}
VersionInfoCopyright=NoteRAG

; ---- 0.5.9 新增：升级前先让用户把正在运行的程序关掉 ----
; 互斥体名必须与 Program.cs 里的 "NoteRAG.App.SingleInstance.Mutex" 逐字一致。
; 为什么本版特别需要它：0.5.9 要把引擎数据目录从 {app}\weknora\data 搬到
; {app}\engine\data。引擎还在跑的时候，那个目录里的文件是打开的，目录搬不动 ——
; 而搬不动就意味着用户的知识库会"看起来不见了"。
; 靠 AppMutex 把它挡在安装之前，比事后给用户解释要可靠得多。
; CloseApplications 会让安装器用"重启管理器"嗅出正在占用待替换文件的进程
; （NoteRAG.exe、以及正在运行的 NoteRAG-Engine.exe）并提示关闭。
AppMutex=NoteRAG.App.SingleInstance.Mutex
CloseApplications=yes
RestartApplications=no

[Languages]
; 【0.5.9 修正】这里以前写的是 `Name: "chinese"; MessagesFile: "compiler:Default.isl"` ——
; 名不副实：Default.isl 是**英文**消息，等于给英文消息挂了个中文名字，界面全程英文。
; Inno Setup 官方语言包确实不含中文（只有 29 种，日/韩/泰都有，就是没有中文），
; 所以中文必须自带。这里用随工程分发的 installer\lang\ChineseSimplified.isl
; （来自 jrsoftware/issrc 的 Unofficial 翻译，296 条消息与本机 Inno 的 Default.isl 逐条对齐）。
; 用相对路径而不是 compiler: 前缀 —— 这样不依赖目标机上 Inno 的安装位置，也便于随包留档。
Name: "chinesesimp"; MessagesFile: "{#ChineseIsl}"

[Components]
Name: "core";     Description: "NoteRAG 主程序与内嵌引擎（必需）"; Types: full compact custom; Flags: fixed
Name: "exporttool"; Description: "OneNote 笔记导出工具（用于把笔记导出为可索引的 Markdown）"; Types: full

[Tasks]
Name: "desktopicon"; Description: "在桌面创建快捷方式"; GroupDescription: "附加任务:"
; ★ v0.5.12：把 addin 的 Flags 整段删掉（原来是 checkedonce）★
;   踩坑记录：第一版改成 `Flags: checked` 直接编译失败 ——
;   **Inno Setup 的 [Tasks] 根本没有 `checked` 这个 flag**，
;   合法值只有 checkedonce / unchecked / exclusive / restart / dontinheritcheck / disabled。
;   它的规则恰好反过来：**任务默认就是勾选的**，只有写 `unchecked` 才不勾。
;   而 `checkedonce` 是特例 = 只在"首次安装"时勾上，之后记住用户的选择；
;   一旦用户曾取消过，以后每次升级都不再勾 ——
;   而这一项**不勾就等于装完没有 NoteRAG 选项卡**（注册表项全跳过），
;   用户看到的只是"装好了但 OneNote 里什么都没有"，很难联想到是这个勾。
;   它属于"产品能不能用"的必要条件，所以**去掉 Flags**，恢复"每次安装都默认勾上"
;   （用户仍可在向导里手动取消）。
Name: "addin";       Description: "向 OneNote 注册 NoteRAG 加载项（写入本机注册表，需要管理员权限）"; GroupDescription: "附加任务:"

[Files]
; ---- 主程序与 WebView2 现代界面桥接库 ----
Source: "{#SrcRoot}\noterag\NoteRAG.App\{#AppExeName}"; DestDir: "{app}\noterag\NoteRAG.App"; Flags: ignoreversion
Source: "{#SrcRoot}\assets\dependencies\webview2\Microsoft.Web.WebView2.Core.dll"; DestDir: "{app}\noterag\NoteRAG.App"; Flags: ignoreversion
Source: "{#SrcRoot}\assets\dependencies\webview2\Microsoft.Web.WebView2.WinForms.dll"; DestDir: "{app}\noterag\NoteRAG.App"; Flags: ignoreversion
Source: "{#SrcRoot}\assets\dependencies\webview2\WebView2Loader.dll"; DestDir: "{app}\noterag\NoteRAG.App"; Flags: ignoreversion
; 首次运行所需的小型模型运行文件与内置离线中文向量模型（BGE-Base-zh-v1.5）随全量包预置；
; 轻量增量更新包（/DUpdateOnly=1）跳过这 3 个很少变动的大文件，体积仅约 2~5 MB。
#ifndef UpdateOnly
Source: "{#SrcRoot}\assets\dependencies\llama-b10938-bin-win-cpu-x64.zip"; DestDir: "{app}\noterag\NoteRAG.App"; Flags: ignoreversion nocompression
Source: "{#SrcRoot}\assets\dependencies\bge-base-zh-v1.5-q8_0.gguf"; DestDir: "{app}\noterag\NoteRAG.App"; Flags: ignoreversion nocompression
#endif
; ---- OneNote 加载项 + 其运行时依赖 ----
; extensibility.dll 与 OFFICE.DLL 必须随包分发；Microsoft.Office.Interop.OneNote 已通过 /link: (No-PIA) 嵌入接口元数据，无需再分发原版 PIA DLL。
Source: "{#SrcRoot}\noterag\NoteRAG.Connect\NoteRAG.Connect.dll"; DestDir: "{app}\noterag\NoteRAG.Connect"; Flags: ignoreversion
Source: "{#SrcRoot}\noterag\NoteRAG.Connect\extensibility.dll";   DestDir: "{app}\noterag\NoteRAG.Connect"; Flags: ignoreversion
Source: "{#SrcRoot}\noterag\NoteRAG.Connect\OFFICE.DLL";          DestDir: "{app}\noterag\NoteRAG.Connect"; Flags: ignoreversion
#ifndef UpdateOnly
; ---- 内嵌引擎（只带运行必需的单个可执行文件） ----
Source: "{#SrcRoot}\weknora\{#EngineSrcExe}"; DestDir: "{app}\{#EngineDir}"; DestName: "{#EngineExe}"; Flags: ignoreversion
#endif
; ---- 引擎运行必需的外部文件（实测：缺 config 会让引擎启动即 panic 崩溃） ----
; 空目录 + 仅 exe 实测结果：panic "error reading config file: Config File \"config\" Not Found"，8080 从未监听；
; 补上 config\ 与 migrations\sqlite\ 后正常启动。上游官方打包脚本 scripts\package-lite.sh 同样会带这两个目录。
Source: "{#SrcRoot}\weknora\config\*"; DestDir: "{app}\{#EngineDir}\config"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "{#SrcRoot}\weknora\migrations\sqlite\*"; DestDir: "{app}\{#EngineDir}\migrations\sqlite"; Flags: ignoreversion recursesubdirs createallsubdirs
; 内置 gojieba 分词词典（5 个 UTF-8 词典文件）：EngineManager 启动时注入 JIEBA_DICT_DIR，
; 彻底避免 gojieba 退回编译机绝对路径导致目标机器 panic（退出码 2）。
Source: "{#SrcRoot}\assets\dependencies\jieba-dict\*"; DestDir: "{app}\{#EngineDir}\dict"; Flags: ignoreversion
; 注意：不带 weknora\web\ —— 实测缺少该目录引擎仍能正常启动（程序只走 REST，不用内置网页界面），省约 19MB
; 注意：不带 weknora\.env.lite —— 引擎（server 版）本就不自读它，配置由 NoteRAG.exe 启动时注入
; ---- 开源组件许可与版权声明（★ 合规必需，不是可选项 ★） ----
; 内置引擎的 LICENSE 采用 MIT，且 THIRD_PARTY_NOTICES.md 里明确要求：
;   "Keep this file, LICENSE, and the licenses/ directory with redistributed
;    backend and desktop packages. Windows installers place them next to the
;    installed executable."
; 所以这三样必须随包分发，并保持三者之间的相对结构（THIRD_PARTY_NOTICES.md 正文里
; 引用的就是同级的 licenses/ 目录，拆开摆放会让引用失效）。
; 说明：这些文件正文里出现上游项目名是**许可证本身的要求**（须保留版权与出处声明），
; 属于"底层代码/合规"范畴，与"面向用户的界面文案不出现该名称"并不冲突 ——
; 它们是躺在 licenses\ 里的存档，不是在界面上露出的东西。
Source: "{#SrcRoot}\weknora\LICENSE";               DestDir: "{app}\licenses"; Flags: ignoreversion
Source: "{#SrcRoot}\weknora\THIRD_PARTY_NOTICES.md"; DestDir: "{app}\licenses"; Flags: ignoreversion
Source: "{#SrcRoot}\weknora\licenses\*";            DestDir: "{app}\licenses\licenses"; Flags: ignoreversion recursesubdirs createallsubdirs skipifsourcedoesntexist
Source: "{#SrcRoot}\assets\dependencies\LICENSE-llama.cpp"; DestDir: "{app}\licenses"; DestName: "llama.cpp-MIT-LICENSE.txt"; Flags: ignoreversion
Source: "{#SrcRoot}\assets\dependencies\webview2\LICENSE-WebView2.txt"; DestDir: "{app}\licenses"; Flags: ignoreversion
Source: "{#SrcRoot}\LICENSE"; DestDir: "{app}\licenses"; DestName: "NoteRAG-LICENSE.txt"; Flags: ignoreversion
Source: "{#SrcRoot}\assets\dependencies\NOTERAG-THIRD-PARTY-NOTICES.txt"; DestDir: "{app}\licenses"; Flags: ignoreversion
Source: "{#SrcRoot}\assets\dependencies\PRIVACY-POLICY.txt"; DestDir: "{app}\licenses"; Flags: ignoreversion
Source: "{#SrcRoot}\assets\dependencies\webview2\LICENSE-WebView2.txt"; DestDir: "{app}\licenses"; DestName: "WebView2-SDK-LICENSE.txt"; Flags: ignoreversion
; ---- 文档 ----
; 面向使用者的安装与首次配置指引（含「嵌入服务」配置项说明）。
; 【0.5.2】文件名随版本号走；正文里三处引用了安装包文件名，改版时必须同步正文。
; 【0.5.2】去掉 skipifsourcedoesntexist：这份指引是"必须随包交付"的，
; 万一路径写错或文件被改名，应当在编译期直接报错，而不是静默漏发。
Source: "{#SrcRoot}\docs\NoteRAG-安装与首次配置指引-v1.0.0.md"; DestDir: "{app}\docs"; Flags: ignoreversion
; v0.5.1 起：以下 4 份 v0.4 内部文档不再随安装包分发（属开发期内部产物）：
;   docs\NoteRAG-交付验收指南-v0.4.md、docs\NoteRAG-界面与交互规格-v0.4.md、
;   docs\NoteRAG-测试报告-v0.4.md、design\NoteRAG-界面原型-v0.4.html。
; 文件仍保留在工程的 docs\ 与 design\ 目录中（只是不打包），需要时可直接查阅。
; ---- 可选的笔记导出工具 ----
; 用 PowerShell 版替代早期的 batch_export.py：
;   - 不依赖 Python（目标机器未必装）
;   - 备份目录自动探测，兼容中文版「备份」与英文版「Backup」，
;     不再把用户名和路径写死
Source: "{#SrcRoot}\graph\export-notes.ps1"; DestDir: "{app}\graph"; Components: exporttool; Flags: ignoreversion
Source: "{#SrcRoot}\graph\export-notes.cmd"; DestDir: "{app}\graph"; Components: exporttool; Flags: ignoreversion
Source: "{#SrcRoot}\graph\interop\export_one.exe"; DestDir: "{app}\graph\interop"; Components: exporttool; Flags: ignoreversion
Source: "{#SrcRoot}\graph\interop\read_one.exe";   DestDir: "{app}\graph\interop"; Components: exporttool; Flags: ignoreversion
Source: "{#SrcRoot}\graph\interop\OfficeIMO.Core.dll";    DestDir: "{app}\graph\interop"; Components: exporttool; Flags: ignoreversion
Source: "{#SrcRoot}\graph\interop\OfficeIMO.OneNote.dll"; DestDir: "{app}\graph\interop"; Components: exporttool; Flags: ignoreversion

[Dirs]
; 数据目录：安装时建空目录即可，用户的笔记由导出步骤填充
Name: "{app}\graph\onenote_markdown"; Permissions: users-modify
; 【0.5.8 缺陷修正 · 干净机首装才会暴露】引擎的数据目录必须由安装器预建，
;   并授予普通用户可写权限。原因（源码实测）：
;     · 引擎 server 版（cmd/server）的 DB_PATH 默认为 "./data/weknora.db"，
;       本地存储目录 LOCAL_STORAGE_BASE_DIR 为 "./data/files"，两者都是
;       **相对其工作目录**的路径 —— 而 EngineManager.cs 把引擎的工作目录
;       设为引擎 exe 所在目录，即 {app}\engine；
;       启动时 internal/container/container.go 会对该 DB 目录执行 os.MkdirAll，
;       失败即返回 "failed to create SQLite data directory data: ..." 并启动失败。
;     · 安装目录自 0.5.3 起改为 {autopf}（C:\Program Files）。该目录默认只对
;       管理员可写，普通用户（含被 UAC 过滤掉管理员令牌的账号）不可写；
;       安装器 [Run] 又以 runasoriginaluser 以普通令牌启动 NoteRAG.exe，
;       于是引擎创建 ./data 必定失败 —— 而且开发机装在 D:\ 下永远复现不了。
;   预建该目录 + users-modify 后，MkdirAll 成为 no-op、SQLite 落盘成功。
;   注意：只放开 data（用户知识库所在），不动引擎目录本体。
;   【0.5.9】目录名由 weknora 改为 engine；0.5.9 起程序还会经 DB_PATH 显式指定
;   库文件为 noterag.db，落点仍在 data\ 下 —— 权限这一层的要求没有变化。
Name: "{app}\{#EngineDir}\data"; Permissions: users-modify

[Icons]
Name: "{group}\{#AppName}"; Filename: "{app}\noterag\NoteRAG.App\{#AppExeName}"
Name: "{group}\导出 OneNote 笔记"; Filename: "{app}\graph\export-notes.cmd"; Components: exporttool; WorkingDir: "{app}\graph"
Name: "{group}\卸载 {#AppName}"; Filename: "{uninstallexe}"
Name: "{userdesktop}\{#AppName}"; Filename: "{app}\noterag\NoteRAG.App\{#AppExeName}"; Tasks: desktopicon

[Run]
; 【0.5.3】必须带 runasoriginaluser：
;   安装现在以管理员权限运行，若不加这个标志，安装结束后启动的 NoteRAG.exe
;   会继承管理员令牌 —— 程序要读写当前用户的笔记数据/引擎数据目录、
;   还要做单实例互斥，以提权身份跑会带来一堆权限与实例冲突。
;   runasoriginaluser 会切回发起安装的那个普通用户身份启动。
Filename: "{app}\noterag\NoteRAG.App\{#AppExeName}"; Description: "立即启动 {#AppName}"; Flags: nowait postinstall skipifsilent runasoriginaluser

[UninstallDelete]
; 仅当目录已空才删。Inno 官方帮助（ISetup.chm / topic_uninstalldeletesection.htm）原文：
;   filesandordirs —— "any directories matching the name are deleted including all files
;                     and subdirectories in them."（不分来源、整树删）
;   dirifempty    —— "The directory will only be deleted if it contains no files or subdirectories."
; 引擎把用户知识库写在 {app}\engine\data\：EngineManager.cs 以引擎 exe 所在目录为
; WorkingDirectory，且自 0.5.9 起经 DB_PATH 显式指定库文件为 data\noterag.db。
; 故用 filesandordirs 会在卸载时静默删除用户知识库（KB 索引/聊天记录/自建库/已导入源文件），
; 官方帮助亦对此警告 "DON'T DO THIS!"。改用 dirifempty：卸载后 data\ 非空则整个引擎目录保留。
; 【0.5.8 配套】data\ 用 dirifempty：仅当它为空（从未运行过引擎、没有库文件）
;   才删除，绝不会碰到用户知识库；先删 data\ 再删引擎目录才能把"从未使用"的
;   空目录清理干净。两条都只在对应目录为空时生效，属安全清理。
Type: dirifempty; Name: "{app}\{#EngineDir}\data"
Type: dirifempty; Name: "{app}\{#EngineDir}"
; 【0.5.9 新增】旧布局遗留目录。0.5.9 把引擎目录从 weknora 改名为 engine，
;   用户覆盖升级后旧目录通常已被 MigrateLegacyLayout 清掉；万一它还在
;   （例如迁移时文件被占用、我们按"宁可留下也不删数据"的原则主动放弃了清理），
;   这里补两条**同样只在目录为空时**生效的清理 —— 永远不会碰到用户数据。
Type: dirifempty; Name: "{app}\weknora\data"
Type: dirifempty; Name: "{app}\weknora"

[Code]
const
  CLSID      = '{#ComClsid}';
  PROGID     = '{#ComProgId}';
  TYPENAME   = '{#ComTypeName}';
  ASSEMBLY   = '{#ComAssembly}';
  NETCAT     = '{#NetCategory}';
  RUNTIMEVER = 'v4.0.30319';
  THREADING  = 'Both';
  RECEIPT    = 'AddinCodeBase';

var
  { 0.5.9 旧布局迁移的结果：旧数据目录没能搬走时为 True（见 MigrateLegacyLayout） }
  LegacyDataLeftBehind: Boolean;
  LegacyOldDataPath: string;
  LegacyOldDirPath: string;

{ 把 Windows 路径转成 file:/// 形式的 URL。

  ★★ 绝不要对空格做 %20 编码 ★★

  .NET 的 COM 垫片（mscoree.dll）在解析 InprocServer32\CodeBase 时，
  把 %20 当作路径里的**字面字符**，于是去找一个名为
  "C:\Program%20Files\..." 的文件，结果 ERROR_FILE_NOT_FOUND (0x80070002)。

  OneNote 侧的最终表现：加载项加载失败、HKCU 的 LoadBehavior 由 3 跌回 2、
  界面显示「非活动应用程序加载项」、选项卡永不出现。

  同一台机器、同一个 DLL，只改 CodeBase 写法的实测对照：
    file:///C:/Program Files/NoteRAG/...     -> CoCreateInstance 成功（★正确写法）
    file:///C:/Program%20Files/NoteRAG/...   -> 0x80070002 失败

  注：0.5.0 ~ 0.5.4 之所以没暴露这个 bug，是因为那些版本的默认安装目录是
  %LOCALAPPDATA%\Programs\NoteRAG 或用户自选的 D:\Software\NoteRAG ——
  路径里都没有空格，%20 替换从未生效。0.5.3 把安装目录改为 C:\Program Files
  之后空格才出现，这个隐藏缺陷才发作。

  所以这里只做反斜杠转正斜杠，其余字符一律原样保留。 }
function PathToFileUrl(const Path: string): string;
var
  S: string;
begin
  S := Path;
  StringChangeEx(S, '\', '/', True);
  Result := 'file:///' + S;
end;

{ 选择 mscoree.dll 垫片路径。
  64 位视图要 System32 下的 64 位版；32 位视图要 SysWOW64 下的 32 位版
  （32 位宿主会被 WOW64 自动重定向到 SysWOW64，各自加载对应位数的 CLR）。 }
function MscoreePath(const For64Bit: Boolean): string;
var
  P: string;
begin
  if For64Bit then
    P := ExpandConstant('{win}\System32\mscoree.dll')
  else
  begin
    P := ExpandConstant('{win}\SysWOW64\mscoree.dll');
    if not FileExists(P) then
      P := ExpandConstant('{win}\System32\mscoree.dll');
  end;
  Result := P;
end;

{ 把 COM 类注册写进「一个」注册表视图（RootKey 传 HKLM64 或 HKLM32）。

  这里只处理 Software\Classes 下的内容：那部分在 WOW64 下按视图物理分离
  （HKLM\SOFTWARE\Classes\Wow6432Node\...），必须两个视图分别写。
  Office 加载项登记不在此处 —— 它不受 WOW64 重定向，见 RegisterOfficeAddin()。 }
procedure RegisterAddinView(const RootKey: Integer; const Mscoree: string);
var
  DllPath: string;
  CodeBase: string;
  Base: string;
begin
  DllPath  := ExpandConstant('{app}\noterag\NoteRAG.Connect\NoteRAG.Connect.dll');
  CodeBase := PathToFileUrl(DllPath);

  { CLSID 主键：(Default) = ProgID }
  RegWriteStringValue(RootKey, 'Software\Classes\CLSID\' + CLSID, '', PROGID);

  { ★★ 0.5.7 核心修正 ★★ CLSID 上挂 AppID，并标记 Programmable。

    没有 AppID（下面再配 AppID 键里的 DllSurrogate）时，OneNote 会**静默拒绝**
    加载这个加载项：不报错、不写日志、连 mscoree.dll 都不拉，只在界面上写
    「未加载。加载 COM 加载项时出现运行错误。」，并把 HKCU 的 LoadBehavior
    由 3 改写成 2。原因是 OneNote 桌面版不把加载项放进自己进程，而是交给
    COM 代工进程 dllhost.exe 承载，没有 DllSurrogate 登记就起不来代工进程。
    详见文件头部第 12 条（含本机实测证据）。 }
  RegWriteStringValue(RootKey, 'Software\Classes\CLSID\' + CLSID, 'AppID', CLSID);
  RegWriteStringValue(RootKey, 'Software\Classes\CLSID\' + CLSID, 'Programmable', '');

  { InprocServer32：mscoree.dll 垫片 }
  Base := 'Software\Classes\CLSID\' + CLSID + '\InprocServer32';
  RegWriteStringValue(RootKey, Base, '', Mscoree);
  RegWriteStringValue(RootKey, Base, 'Class', TYPENAME);
  RegWriteStringValue(RootKey, Base, 'Assembly', ASSEMBLY);
  RegWriteStringValue(RootKey, Base, 'RuntimeVersion', RUNTIMEVER);
  RegWriteStringValue(RootKey, Base, 'CodeBase', CodeBase);
  RegWriteStringValue(RootKey, Base, 'ThreadingModel', THREADING);

  { 版本子键（与 NoteRAG.Connect.dll AssemblyVersion 对齐）：
    缺 CodeBase 会导致 0x80131700（类未注册），升级版本时同时清理旧版本子键。 }
  if '{#AppFileVersion}' <> '1.0.0.0' then
    RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Classes\CLSID\' + CLSID + '\InprocServer32\1.0.0.0');
  if '{#AppFileVersion}' <> '1.0.1.0' then
    RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Classes\CLSID\' + CLSID + '\InprocServer32\1.0.1.0');
  if '{#AppFileVersion}' <> '1.0.2.0' then
    RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Classes\CLSID\' + CLSID + '\InprocServer32\1.0.2.0');
  if '{#AppFileVersion}' <> '1.0.3.0' then
    RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Classes\CLSID\' + CLSID + '\InprocServer32\1.0.3.0');
  if '{#AppFileVersion}' <> '1.0.4.0' then
    RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Classes\CLSID\' + CLSID + '\InprocServer32\1.0.4.0');
  Base := 'Software\Classes\CLSID\' + CLSID + '\InprocServer32\{#AppFileVersion}';
  RegWriteStringValue(RootKey, Base, 'Class', TYPENAME);
  RegWriteStringValue(RootKey, Base, 'Assembly', ASSEMBLY);
  RegWriteStringValue(RootKey, Base, 'RuntimeVersion', RUNTIMEVER);
  RegWriteStringValue(RootKey, Base, 'CodeBase', CodeBase);

  { .NET 类别标记：与工程内 note_std.reg 对齐（安装脚本此前漏写这一项） }
  RegWriteStringValue(RootKey, 'Software\Classes\CLSID\' + CLSID +
    '\Implemented Categories\' + NETCAT, '', '');

  { CLSID -> ProgID / ProgID -> CLSID 双向映射 }
  RegWriteStringValue(RootKey, 'Software\Classes\CLSID\' + CLSID + '\ProgId', '', PROGID);
  RegWriteStringValue(RootKey, 'Software\Classes\' + PROGID, '', CLSID);
  RegWriteStringValue(RootKey, 'Software\Classes\' + PROGID + '\CLSID', '', CLSID);

  { ★★ 0.5.7 核心修正 ★★ AppID 键 + DllSurrogate 空值。

    DllSurrogate 写空字符串 = 「用系统自带的代工进程」= System32\dllhost.exe。
    OneNote 加载加载项时走的正是这条路：它要求这个登记存在，否则静默拒载。
    要与上面 CLSID 上的 AppID 值成对出现，缺一不可。详见文件头部第 12 条。 }
  RegWriteStringValue(RootKey, 'Software\Classes\AppID\' + CLSID, 'DllSurrogate', '');
end;

{ 写 OneNote 加载项登记（LoadBehavior=3 表示随 OneNote 一起加载）。

  ★ 0.5.6 起只写 HKLM，不再写 HKCU ★

  HKCU 的那份会**盖住** HKLM 的：OneNote 一旦某次加载不顺，就把 HKCU 的
  LoadBehavior 改写成 2（启动时加载但不连接 = "非活动应用程序加载项"），
  而 2 优先于 HKLM 的 3，于是此后 OneNote 永远不再尝试加载这个加载项 ——
  表现就是"注册全对、选项卡就是不出来"。详见文件头部第 11 条。
  现在改为只写 HKLM，并在 CleanupLegacyState() 里主动删掉 HKCU 的那份。

  ★ 注意不要传 HKLM64 / HKLM32：Software\Microsoft\Office 不受 WOW64 重定向，
  32 位与 64 位进程看到的是同一份，传带位数后缀的常量反而可能落到
  Software\Wow6432Node\Microsoft\Office 这个 OneNote 根本不会读的位置。 }
procedure RegisterOfficeAddin(const RootKey: Integer);
var
  Base: string;
begin
  Base := 'Software\Microsoft\Office\OneNote\Addins\' + PROGID;
  RegWriteDWordValue(RootKey, Base, 'LoadBehavior', 3);
  RegWriteStringValue(RootKey, Base, 'FriendlyName', 'NoteRAG');
  RegWriteStringValue(RootKey, Base, 'Description', 'NoteRAG - OneNote 个人 RAG 知识库插件');
end;

{ 写入全部 COM 注册项（等价于 build_connect.sh 的手工 reg add 序列）。

  ★★ 0.5.3 的核心修正：写到 HKLM，不是 HKCU ★★

  实测证据（受控实验）：HKCU 下把 CLSID / InprocServer32 / ProgID / Implemented
  Categories 全都写全，用 winreg 与 RegOpenKeyExW 都读得到、HKCR 合并视图里也在，
  但 ole32!CoCreateInstance 返回 0x80040154 (REGDB_E_CLASSNOTREG)，
  直接调 mscoree.dll!DllGetClassObject 返回 0x80070002，
  而且对一个**根本不存在的 CLSID** 返回的是一模一样的 0x80070002 ——
  说明 .NET 的 COM 垫片 mscoree.dll 压根就没看 HKCU 的那份。
  把同一份注册镜像到 HKLM\SOFTWARE\Classes 后，CoCreateInstance 立刻 0x00000000。
  这正是「OneNote 能列出 NoteRAG，加载却失败、LoadBehavior 由 3 跌回 2、
  被归入『非活动应用程序加载项』」的唯一根因。

  ★ 同时仍要写 64 / 32 两个视图：
  Inno 安装器进程本身是 32 位，直接写 RootKey=HKLM 只会落到
  SOFTWARE\Classes\Wow6432Node（32 位视图）；而 64 位 OneNote
  （本机实测 C:\Program Files\Microsoft Office\root\Office16\ONENOTE.EXE，
  PE 头 x64，16.0.20326.20158）只读 64 位视图。两个都写才能覆盖两种情况。 }
procedure RegisterAddin();
var
  CodeBase: string;
begin
  RegisterAddinView(HKLM64, MscoreePath(True));
  RegisterAddinView(HKLM32, MscoreePath(False));

  { 1.0.2 关键修正：在 64 位 Windows 上，HKLM\SOFTWARE\Microsoft 会被 WOW64 重定向！
    实测 32 位 Office 2016（x86）只读 WOW6432Node（HKLM32），64 位 Office 读 HKLM64。
    必须同时写 HKLM64 和 HKLM32，才能让 32 位和 64 位桌面版 OneNote 都识别加载项。 }
  RegisterOfficeAddin(HKLM64);
  RegisterOfficeAddin(HKLM32);

  { 0.5.6：HKCU 那份不再写，改为删掉 —— 它一旦是 2 就会盖掉这里的 3。
    见 CleanupLegacyState() 与文件头第 11 条。 }

  { 留痕：记录本次写入的 CodeBase，供卸载时判断"这条登记是否由本次安装写入" }
  CodeBase := PathToFileUrl(ExpandConstant('{app}\noterag\NoteRAG.Connect\NoteRAG.Connect.dll'));
  RegWriteStringValue(HKLM, 'Software\NoteRAG', RECEIPT, CodeBase);
end;

{ 清掉 OneNote 的加载项禁用记录。

  OneNote 一旦因某次加载失败把该加载项记进 Resiliency\DisabledItems
  （或 CrashingAddinList），此后即使把 LoadBehavior 写成 3，它也不会再尝试加载 ——
  表现就是"明明注册全对了，选项卡还是不出现"。不清掉这份记录，任何修复都白做。

  路径上的 Software\Microsoft\Office 分支不受 WOW64 重定向（32/64 位进程看到的是
  同一份），所以用 HKCU 即可，不需要 HKCU64 / HKCU32 各写一遍。

  ★ 范围只限 OneNote：不动 Word / Excel / Outlook 的同类记录，避免误伤
  用户在其他 Office 应用里自己禁用过的加载项。
  同时覆盖 16.0（Office 2016/2019/2021/2024）与 15.0（Office 2013）两代。 }
procedure CleanupOneNoteResiliency();
begin
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Microsoft\Office\16.0\OneNote\Resiliency\DisabledItems');
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Microsoft\Office\16.0\OneNote\Resiliency\CrashingAddinList');
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Microsoft\Office\15.0\OneNote\Resiliency\DisabledItems');
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Microsoft\Office\15.0\OneNote\Resiliency\CrashingAddinList');
end;

{ 双向补齐 64/32 位 Office Click-to-Run 常见的 OneNote TypeLib 漏项（Win32 <-> win64）。
  安全原则：仅在某一侧存在且另一侧缺失时同步补写，绝不覆盖已有项。 }
procedure RepairOneNoteTypeLibView(const RootKey: Integer);
var
  BaseKey, Win32Val, Win64Val: string;
begin
  BaseKey := 'Software\Classes\TypeLib\' + #123 + '0EA692EE-BB50-4E3C-AEF0-356D91732725' + #125 + '\1.1\0';
  Win32Val := '';
  Win64Val := '';
  if RegQueryStringValue(RootKey, BaseKey + '\Win32', '', Win32Val) and (Win32Val <> '') then
  begin
    if (not RegQueryStringValue(RootKey, BaseKey + '\win64', '', Win64Val)) or (Win64Val = '') then
      RegWriteStringValue(RootKey, BaseKey + '\win64', '', Win32Val);
  end
  else if RegQueryStringValue(RootKey, BaseKey + '\win64', '', Win64Val) and (Win64Val <> '') then
  begin
    if (not RegQueryStringValue(RootKey, BaseKey + '\Win32', '', Win32Val)) or (Win32Val = '') then
      RegWriteStringValue(RootKey, BaseKey + '\Win32', '', Win64Val);
  end;
end;

procedure RepairOneNoteTypeLibIfNeeded();
begin
  RepairOneNoteTypeLibView(HKLM64);
  RepairOneNoteTypeLibView(HKLM32);
end;

function IsDesktopOneNoteInstalled(): Boolean;
var
  AppPath: string;
begin
  Result := False;
  if FileExists(ExpandConstant('{commonpf64}\Microsoft Office\root\Office16\ONENOTE.EXE')) or
     FileExists(ExpandConstant('{commonpf32}\Microsoft Office\root\Office16\ONENOTE.EXE')) or
     FileExists(ExpandConstant('{commonpf64}\Microsoft Office\Office16\ONENOTE.EXE')) or
     FileExists(ExpandConstant('{commonpf32}\Microsoft Office\Office16\ONENOTE.EXE')) or
     FileExists(ExpandConstant('{commonpf64}\Microsoft Office\Office15\ONENOTE.EXE')) or
     FileExists(ExpandConstant('{commonpf32}\Microsoft Office\Office15\ONENOTE.EXE')) then
  begin
    Result := True;
    Exit;
  end;
  AppPath := '';
  if RegQueryStringValue(HKLM64, 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\ONENOTE.EXE', '', AppPath) and (AppPath <> '') then
    Result := True
  else if RegQueryStringValue(HKLM32, 'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\ONENOTE.EXE', '', AppPath) and (AppPath <> '') then
    Result := True;
end;

function IsWebView2RuntimeInstalled(): Boolean;
var
  Ver: string;
  KeyPath: string;
begin
  Result := False;
  Ver := '';
  KeyPath := 'SOFTWARE\Microsoft\EdgeUpdate\Clients\' + #123 + 'F3017226-FE2A-4295-8BDF-00C3A9A7E4C5' + #125;
  if RegQueryStringValue(HKLM64, KeyPath, 'pv', Ver) and (Ver <> '') and (Ver <> '0.0.0.0') then
    Result := True
  else if RegQueryStringValue(HKLM32, KeyPath, 'pv', Ver) and (Ver <> '') and (Ver <> '0.0.0.0') then
    Result := True
  else if RegQueryStringValue(HKCU, KeyPath, 'pv', Ver) and (Ver <> '') and (Ver <> '0.0.0.0') then
    Result := True;
end;

function InitializeSetup(): Boolean;
begin
  Result := True;
  if (not WizardSilent()) and (not IsDesktopOneNoteInstalled()) then
  begin
    MsgBox('提示：未在本机检测到 Microsoft OneNote 桌面版。' + #13#10#13#10 +
           'NoteRAG 顶部插件栏仅支持 Office 桌面版 OneNote（不支持 Microsoft Store 商店版 OneNote for Windows 10）。' + #13#10 +
           '您仍可继续安装独立版 NoteRAG；后续安装桌面版 OneNote 后，重新运行本安装包即可自动启用顶部插件栏。',
           mbInformation, MB_OK);
  end;
end;

{ 清理旧版本留下的"脏状态"，分三类：

  (1) 0.5.1 / 0.5.2 写在 HKCU 的类注册。
      那些版本把 COM 注册写在了 HKCU，虽然对 mscoree 垫片无效，但留在注册表里会
      让 HKCR 合并视图出现"看着已注册"的假象，给后续排错添乱。
      名字是 NoteRAG 专属，删除不会误伤其他软件。

  (2) 【0.5.6 新增】HKCU 里的 OneNote 加载项登记。
      0.5.5 及更早会往 HKCU 写一份 LoadBehavior=3；但 OneNote 只要有一次加载不顺，
      就会把这份改写成 2，而 2 盖住 HKLM 的 3 ⇒ 加载项被永久搁置。
      所以每次安装/升级都把 HKCU 的这份删掉，让 HKLM 的 3 生效。
      （只有 NoteRAG 自己的 ProgID，不碰别的加载项。）

  (3) OneNote 的加载项禁用记录，见 CleanupOneNoteResiliency()。 }
procedure CleanupLegacyState();
begin
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Classes\CLSID\' + CLSID);
  RegDeleteKeyIncludingSubkeys(HKCU, 'Software\Classes\' + PROGID);
  RegDeleteKeyIncludingSubkeys(HKCU64, 'Software\Classes\CLSID\' + CLSID);
  RegDeleteKeyIncludingSubkeys(HKCU64, 'Software\Classes\' + PROGID);
  RegDeleteKeyIncludingSubkeys(HKCU32, 'Software\Classes\CLSID\' + CLSID);
  RegDeleteKeyIncludingSubkeys(HKCU32, 'Software\Classes\' + PROGID);

  { ★ 0.5.6：把"用户级开关"删掉，否则 HKLM 的 LoadBehavior=3 会被它盖住 }
  RegDeleteKeyIncludingSubkeys(HKCU,
    'Software\Microsoft\Office\OneNote\Addins\' + PROGID);

  CleanupOneNoteResiliency();
end;

{ 判断「某个注册表视图」里的登记是否由本次安装写入：
  该视图 InprocServer32\CodeBase 的值与安装时留下的凭据逐字符相等即为真。 }
function ViewMatchesReceipt(const RootKey: Integer; const Mine: string): Boolean;
var
  Current: string;
begin
  Current := '';
  RegQueryStringValue(RootKey, 'Software\Classes\CLSID\' + CLSID + '\InprocServer32', 'CodeBase', Current);
  Result := (Current <> '') and (Current = Mine);
end;

{ 清掉「一个」注册表视图里的类注册项（RootKey 传 HKLM64 或 HKLM32） }
procedure UnregisterAddinView(const RootKey: Integer);
begin
  RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Classes\CLSID\' + CLSID);
  RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Classes\' + PROGID);
  { 0.5.7：与 RegisterAddinView() 对等 —— AppID 键是本次安装新增的，卸载要一起收走。
    只删我们自己这个 CLSID 名下的 AppID，不会碰到别的组件的代工登记。 }
  RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Classes\AppID\' + CLSID);
end;

{ 清掉「一个」根键下的 OneNote 加载项登记（RootKey 传 HKLM 或 HKCU） }
procedure UnregisterOfficeAddin(const RootKey: Integer);
begin
  RegDeleteKeyIncludingSubkeys(RootKey, 'Software\Microsoft\Office\OneNote\Addins\' + PROGID);
end;

{ 卸载时清掉「本次安装写入的」注册表项。

  ★ 与 RegisterAddin() 对称：安装写的是 HKLM 的两个类注册视图 + 两个根键的
  Office 加载项登记，卸载也按同样的维度逐个判断、逐个删。
  每个视图独立判断 —— 只有该视图里的 CodeBase 确实等于我们留下的凭据才删它。
  这样两种坏情况都不会误伤：
    ① 用户自己手工注册过加载项（值与我们不同）→ 该视图保留；
    ② 从未勾选「注册加载项」→ 凭据为空，直接退出，什么都不动。 }
procedure UnregisterAddin();
var
  Mine: string;
  Removed: Boolean;
begin
  Mine := '';
  RegQueryStringValue(HKLM, 'Software\NoteRAG', RECEIPT, Mine);

  { 凭据为空 => 安装时没勾选注册加载项 => 什么都没写，也就什么都不该删 }
  if Mine = '' then
    Exit;

  Removed := False;

  if ViewMatchesReceipt(HKLM64, Mine) then
  begin
    UnregisterAddinView(HKLM64);
    Removed := True;
  end;

  if ViewMatchesReceipt(HKLM32, Mine) then
  begin
    UnregisterAddinView(HKLM32);
    Removed := True;
  end;

  { 只有当确实删掉了至少一个视图，才继续清理 Office 登记与凭据；
    若两个视图都不匹配（例如用户已自行重注册指向别处），全部保留，
    以便下次卸载仍能识别这些登记是不是 NoteRAG 装的。 }
  if Removed then
  begin
    UnregisterOfficeAddin(HKLM64);
    UnregisterOfficeAddin(HKLM32);
    UnregisterOfficeAddin(HKCU);
    { 顺手清掉 OneNote 的加载项禁用记录：否则用户卸载后重装，
      可能因为旧的禁用记录仍在，装完依旧看不到选项卡。 }
    CleanupOneNoteResiliency();
    if RegValueExists(HKLM, 'Software\NoteRAG', RECEIPT) then
      RegDeleteValue(HKLM, 'Software\NoteRAG', RECEIPT);
  end;
end;

{ ============================================================================
  0.5.9：把引擎与数据从旧布局搬到新布局。

    旧：安装根\weknora\WeKnora-lite.exe   +  安装根\weknora\data\weknora.db
    新：安装根\engine\NoteRAG-Engine.exe  +  安装根\engine\data\noterag.db

    ★ 上面故意写成"安装根"，没写成 Inno 常量那种花括号写法 ★
      Pascal 的块注释**不嵌套**：注释正文里只要再出现一个右花括号，注释就提前结束，
      后面的文字会被当成代码，编译时报 "PreprocessingError ... Syntax error"，
      而且行列号指向那个右花括号之后，很难看出真正的原因。
      规矩：块注释正文里绝不能出现花括号。这条对 [Code] 段全文有效。
      （本工程配了 installer 侧的静态体检来自动查这类问题，见 _lint_iss.py。）

  ★ 这一段是全脚本唯一会碰到「用户数据」的代码，所以规矩跟别处不同：★

    1) 先搬、再验、最后才删。删旧目录永远是最后一个动作，且必须以「旧数据目录已经
       不存在了」为前提。任何一步不成功 → 一个字节都不删。
       宁可让用户看到"多了一个旧目录"，也绝不出现"知识库不见了"。
    2) 幂等。可以在多个时机重复调用，不会有副作用。
    3) 绝不用 filesandordirs 之类"整树删"。清旧目录用 DelTree，且调用前再确认一次。

  为什么放在 PrepareToInstall 而不是 ssInstall：
    这个时机在所有文件复制与 [Dirs] 创建之前，目标目录 engine\data 还不存在，
    于是可以直接用 DirMove **整目录改名** —— 同卷操作、快、而且不会出现"搬了一半"。
    同时它也早于"旧版本卸载器"的运行，等旧卸载器来清理它自己记录的文件时，
    data\ 已经不在那儿了，它的 dirifempty 清理不会碰到用户数据。

  搬不动的唯一现实原因是：后台引擎还在跑，占着 data\ 里的文件（引擎没有互斥体，
    所以 AppMutex 拦不住它）。这种情况下我们**不阻断安装** —— 而是：
      · 保留旧目录与全部数据；
      · 只删掉旧的引擎可执行文件（那个不是用户数据，能腾出 260MB）；
      · 由程序侧接管：EngineManager 发现新位置没有库文件时，会自动改用旧位置的库，
        所以用户的知识库照样能用（见 EngineManager.InjectEnv 的兼容逻辑）；
      · 装完给用户一条明确提示，下次先关掉 NoteRAG 再装一次即可自动整理干净。
  ============================================================================ }

{ 递归搬移目录树：把 Src 整个搬到 Dst。

  ★ 为什么手工递归，而不是调现成的 ★
    Inno 的 Pascal Script **没有 DirMove**（只有 DirExists / CreateDir / RemoveDir /
    DelTree / RenameFile / FileCopy）。这一点别靠记忆 —— 直接在编译器二进制里查符号表
    就确认了：DirExists、CreateDir、RemoveDir、DelTree、RenameFile、FileCopy 都在，
    DirMove 不在。（用 DirMove 的写法会报 Unknown identifier。）

  ★ 另有一条同样靠查符号表才发现的事 ★
    建目录必须用 ForceDirectories（递归），不能用 CreateDir（只建一层）。
    这个区别直接决定了本函数能不能工作，详见函数体内那处注释。

  语义（按"数据安全优先"定）：
    · 目标里**已存在**的文件一律**不覆盖**，跳过 —— 目标那份更可能是正在用的。
      这同时也是幂等性的来源：重复执行不会互相破坏。
    · 优先用 RenameFile（同卷改名，瞬时完成且保留时间戳）；
      万一失败（理论上跨卷才会）退回 FileCopy + DeleteFile。
    · 只有当源目录被完全搬空、RemoveDir 成功时才算成功。
      返回 False 代表"还有东西留在源目录"—— 调用方据此决定"什么都不删"。
      注意：因"目标已存在"而被动跳过的文件也算留下，所以返回值含义是
      "源目录是否已被清空"，而不是"有没有出错"。这样调用方的判断最简单也最安全。 }
function MoveDirTree(const Src, Dst: String): Boolean;
var
  FindRec: TFindRec;
  S, D: String;
  found: Boolean;
begin
  Result := False;

  if not DirExists(Src) then
  begin
    { 源本来就不存在 => 视为成功（幂等） }
    Result := True;
    Exit;
  end;

  if not DirExists(Dst) then
  begin
    { ★★ 这里必须用 ForceDirectories，绝不能写成 CreateDir ★★

      Inno 的 CreateDir 只建**一层**目录。而本函数在 PrepareToInstall 阶段被调用时，
      安装根下的 engine 目录**还不存在** —— 它是后面 [Files] 复制文件时才创建的。
      于是 CreateDir('...\engine\data') 必然失败、函数立刻 Exit，
      整段迁移悄无声息地什么都没做。

      真实后果（实测复现，不是推测）：升级用户的旧目录原样保留、文件一个都没搬，
      还会弹出"有一处没能整理干净"的提示框 —— 迁移逻辑等于白写。
      而且它不报错、返回码正常，只看日志完全看不出来。

      ForceDirectories 是 Inno 的递归建目录，已在编译器符号表里确认存在
      （同一次核对也确认了 DirMove 不存在）。
      实测：改之前 S2 场景 engine 树下 0 个文件、LegacyDataLeftBehind=1；
            改之后三个场景全部符合预期。 }
    if not ForceDirectories(Dst) then
      Exit;
  end;

  found := FindFirst(Src + '\*', FindRec);
  while found do
  begin
    { FindFirstFile 会把 '.' 和 '..' 也列出来，必须跳过，否则无限递归 }
    if (FindRec.Name <> '.') and (FindRec.Name <> '..') then
    begin
      S := Src + '\' + FindRec.Name;
      D := Dst + '\' + FindRec.Name;

      { 用 DirExists 判断是不是目录，而不是去读属性位：
        属性常量的名字在不同版本里不完全一致，少一个就用不了；
        DirExists 一定存在，语义也够用。 }
      if DirExists(S) then
        MoveDirTree(S, D)
      else
      begin
        if not FileExists(D) then
        begin
          if not RenameFile(S, D) then
          begin
            if FileCopy(S, D, False) then
              DeleteFile(S);
          end;
        end;
      end;
    end;
    found := FindNext(FindRec);
  end;

  if FindRec.FindHandle <> 0 then
    FindClose(FindRec);

  { 只有真的搬空了才能删掉源目录 }
  Result := RemoveDir(Src);
end;

function MigrateLegacyLayout(): Boolean;
var
  OldDir, OldData, NewDir, NewData: string;
  OldDb, NewDb: string;
begin
  Result := False;
  LegacyDataLeftBehind := False;

  OldDir  := ExpandConstant('{app}\weknora');
  NewDir  := ExpandConstant('{app}\{#EngineDir}');
  OldData := OldDir + '\data';
  NewData := NewDir + '\data';

  { 没有旧目录 => 要么是干净机首装，要么上次已经整理过了 => 无事可做 }
  if not DirExists(OldDir) then
  begin
    Result := True;
    Exit;
  end;

  LegacyOldDirPath := OldDir;
  LegacyOldDataPath := OldData;

  { ---- 1. 搬用户知识库（递归） ----
    搬完 MoveDirTree 会把源目录删掉；删不掉就说明还有东西留下，记为"没搬干净"。 }
  if DirExists(OldData) then
  begin
    if not MoveDirTree(OldData, NewData) then
      LegacyDataLeftBehind := True;
  end;

  { ---- 2. 库文件改名 weknora.db -> noterag.db ----
    0.5.9 起程序经 DB_PATH 显式找 data\noterag.db，所以旧名字必须改掉，
    否则换名之后会"看不到"原来的知识库。
    顺序放在搬移之后：这样无论数据原本在旧位置还是刚被搬过来，都会走到这里。 }
  if DirExists(NewData) then
  begin
    OldDb := NewData + '\weknora.db';
    NewDb := NewData + '\noterag.db';
    if FileExists(OldDb) and not FileExists(NewDb) then
    begin
      if not RenameFile(OldDb, NewDb) then
        LegacyDataLeftBehind := True;
    end;
  end;

  { ---- 3. 收尾 ----
    旧数据目录仍在 => 迁移没搬干净 => 只删旧的引擎可执行文件（那不是用户数据），
    目录结构与数据一律原样保留。 }
  if DirExists(OldData) then
  begin
    { 旧引擎 exe 不是用户数据，删掉能腾出约 260MB。
      被占用时删不掉也没关系（旧引擎正在运行），不影响后面的安装。 }
    if FileExists(OldDir + '\{#EngineSrcExe}') then
      DeleteFile(OldDir + '\{#EngineSrcExe}');
    Result := True;
    Exit;
  end;

  { 旧数据目录已经不存在了 —— 这时才动旧目录本身 }
  if DirExists(OldDir) then
  begin
    { DelTree 的四个参数：递归子目录 / 删文件 / 删目录本身。
      能走到这里说明旧目录里已经没有任何用户数据（data\ 已搬走），是纯引擎文件。}
    DelTree(OldDir, True, True, True);
  end;

  Result := True;
end;

{ PrepareToInstall 在所有复制动作之前被调用。
  返回空串 = 继续安装（本函数永不阻断安装，理由见上面的说明）。 }
function PrepareToInstall(var NeedsRestart: Boolean): String;
begin
  NeedsRestart := False;
  MigrateLegacyLayout();
  Result := '';
end;

procedure CurStepChanged(CurStep: TSetupStep);
var
  ErrCode: Integer;
begin
  if CurStep = ssPostInstall then
  begin
    { 0.5.9：旧数据目录没搬成时，给一条说得清楚的提示。
      不阻断安装、也不虚报成功 —— 数据确实还在，程序也仍然能读到它，
      但目录名没能换过来，用户有权知道发生了什么、以及怎么处理。

      ★ 注意换行常量的写法 ★
      Pascal 里要写 #13#10 拼换行，但**绝不能让某一行以 # 开头** ——
      ISPP 预处理器会把行首的 # 当成预处理指令，直接报 "Unknown preprocessor directive"。
      所以下面把 #13#10 一律放在行尾，不另起一行。 }
    if LegacyDataLeftBehind then
      MsgBox('NoteRAG 已安装完成，但有一处没能整理干净：' + #13#10#13#10 +
             '升级时要迁移的引擎数据目录被占用，未能移动。' + #13#10 +
             '最常见的原因是 NoteRAG 的后台引擎进程仍在运行。' + #13#10#13#10 +
             '你的笔记数据没有被删除，程序也仍然能正常读取它，' + #13#10 +
             '只是目录名还停留在旧的位置：' + #13#10 +
             '  ' + LegacyOldDataPath + #13#10#13#10 +
             '如果想整理干净：请彻底退出 NoteRAG（可在任务管理器结束残留进程），' +
             '然后重新运行本安装包，会自动完成迁移。' + #13#10,
             mbInformation, MB_OK);

    { 无条件清掉旧版遗留的脏状态：HKCU 的类注册（会污染 HKCR 合并视图，
      让人误以为"已经注册好了"）以及 OneNote 的加载项禁用记录
      （不清掉的话，本次修复不会生效）。 }
    CleanupLegacyState();
    RepairOneNoteTypeLibIfNeeded();
    if WizardIsTaskSelected('addin') then
      RegisterAddin();

    if (not WizardSilent()) and (not IsWebView2RuntimeInstalled()) then
    begin
      if MsgBox('检测到本机尚未安装 Microsoft Edge WebView2 运行时（常见于较早版本的 Windows 10）。' + #13#10#13#10 +
                '缺少 WebView2 时 NoteRAG 会退回经典基础界面；安装微软官方 WebView2 运行时后可获得完整现代侧边栏体验。' + #13#10#13#10 +
                '是否现在打开微软官方下载页安装 WebView2？',
                mbConfirmation, MB_YESNO) = IDYES then
      begin
        ShellExec('open', 'https://go.microsoft.com/fwlink/p/?LinkId=2124703', '', '', SW_SHOWNORMAL, ewNoWait, ErrCode);
      end;
    end;
  end;
end;

procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
    UnregisterAddin();
end;
