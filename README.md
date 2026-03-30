# Outlook IM Presence Plugin

一个基于 C++ 的 out-of-process COM 服务器，实现 Microsoft Office UCCollaborationLib 接口，作为外部 IM 客户端与 Outlook 之间的在线状态代理层。用户在 Outlook 中查看邮件时，可以看到联系人的实时在线状态（Available、Busy、Away 等）。

## 架构概览

```
Office (Outlook)
    |  COM/DCOM
    v
+------------------------------------------+
|  COM 接口层                               |
|  CUCOfficeIntegration -> CLyncClient      |
|  -> CContactManager -> CContact           |
|  -> CContactSubscription -> CAutomation   |
+------------------------------------------+
|  核心业务逻辑层                            |
|  状态缓存 / 订阅管理 / 事件传播            |
|  日志 / 本地化 / 错误处理                  |
+------------------------------------------+
|  IIMPresenceProvider (抽象接口)            |
|  +-- StubPresenceProvider (内置默认)       |
|  +-- 你的实现 (Named Pipes/WebSocket/...) |
+------------------------------------------+
    |  IPC
    v
外部 IM 客户端
```


插件通过 `IIMPresenceProvider` 抽象接口与具体 IM 客户端解耦。内置 `StubPresenceProvider` 返回离线状态，方便开发调试。外部实现通过 `PresenceProviderFactory::SetProvider()` 注入。

## 项目结构

```
├── include/                    # 公共头文件
│   ├── uc_collaboration_lib.h  # UCCollaborationLib COM 接口定义
│   ├── iim_presence_provider.h # 通信层抽象接口
│   ├── presence_data.h         # 核心数据结构 (PresenceData, GroupData 等)
│   ├── contact.h               # CContact (IContact/IContact2)
│   ├── contact_manager.h       # CContactManager (IContactManager)
│   ├── contact_subscription.h  # CContactSubscription (IContactSubscription)
│   ├── lync_client.h           # CLyncClient (ILyncClient) + CSelf (ISelf)
│   ├── automation.h            # CAutomation (IAutomation)
│   ├── uc_office_integration.h # CUCOfficeIntegration (入口接口)
│   ├── group.h                 # CGroup / CGroupCollection
│   ├── class_factory.h         # COM 类工厂
│   ├── logger.h                # 日志模块
│   ├── locale_data.h           # 本地化文本 (中文/英文)
│   ├── com_error_handling.h    # COM 异常->HRESULT 转换宏
│   ├── registration.h          # IM Provider 注册表注册
│   ├── registry_utils.h        # UpAndRunning 状态管理
│   ├── presence_provider_factory.h # Provider 工厂单例
│   └── win32_stubs.h           # 非 Windows 平台的类型桩
├── src/                        # 实现文件
│   ├── main.cpp                # WinMain 入口 (仅 Windows)
│   ├── stub_presence_provider.* # 内置 Stub 实现
│   └── *.cpp                   # 各组件实现
├── compat/                     # MinGW win32 线程模型兼容 shim
│   ├── mutex
│   ├── condition_variable
│   └── thread
├── tests/
│   ├── unit/                   # Google Test 单元测试
│   ├── property/               # RapidCheck 属性测试
│   ├── mocks/                  # Google Mock 对象
│   └── generators/             # RapidCheck 生成器
└── CMakeLists.txt
```

## 环境要求

- CMake >= 3.20
- C++17 编译器（MSVC、GCC/MinGW、Clang 均可）
- Windows SDK（构建 COM 服务器可执行文件时需要）
- Google Test 和 RapidCheck 通过 CMake FetchContent 自动下载，无需手动安装


## 构建

```bash
cmake -B build
cmake --build build
```

MinGW 用户指定生成器：

```bash
cmake -B build -G "MinGW Makefiles"
cmake --build build
```

构建产物：
- `build/libplugin_core.a` — 核心逻辑静态库
- `build/OutlookIMPresencePlugin.exe` — COM 服务器可执行文件（仅 Windows）
- `build/tests/unit_tests` — 单元测试
- `build/tests/property_tests` — 属性测试

## 测试

```bash
ctest --test-dir build --output-on-failure
```

或分别运行：

```bash
# 单元测试
./build/tests/unit_tests

# 属性测试 (RapidCheck)
./build/tests/property_tests
```

测试覆盖 193 个用例（159 单元 + 34 属性），验证设计文档中定义的 19 个正确性属性。

## 核心组件

| 组件 | COM 接口 | 职责 |
|------|----------|------|
| `CUCOfficeIntegration` | `IUCOfficeIntegration` | Office IM 集成入口，接口发现 |
| `CLyncClient` | `ILyncClient` | IM 客户端代理，状态管理 |
| `CContactManager` | `IContactManager` | 联系人查询/缓存，订阅创建 |
| `CContact` | `IContact` / `IContact2` | 单个联系人在线状态封装 |
| `CContactSubscription` | `IContactSubscription` | 在线状态订阅生命周期管理 |
| `CAutomation` | `IAutomation` | 从 Outlook 发起 IM 会话 |
| `CGroup` / `CGroupCollection` | `IGroup` / `IGroupCollection` | 联系人分组 |
| `CLocaleString` | `ILocaleString` | 状态文本本地化 (中文/英文) |


## 接入自定义 IM 客户端

1. 实现 `IIMPresenceProvider` 接口（见 `include/iim_presence_provider.h`）
2. 在插件启动时注入：

```cpp
#include "presence_provider_factory.h"

auto myProvider = std::make_shared<MyIMProvider>();
OutlookIMPlugin::PresenceProviderFactory::Instance().SetProvider(myProvider);
```

3. 你的实现需要：
   - `Connect()` / `Disconnect()` — 管理与 IM 客户端的连接
   - `QueryPresence(sipUri)` — 查询单个联系人状态
   - `Subscribe(uris)` / `Unsubscribe(uris)` — 订阅状态变更
   - 通过 `PresenceUpdateCallback` 推送状态更新
   - 通过 `ConnectionStateCallback` 通知连接状态变化

## 安装与注册

插件作为 out-of-process COM 服务器运行。注册流程：

1. 调用 `Registration::RegisterIMProvider()` 写入 IM Provider 注册表项
2. 调用 `Registration::SetDefaultIMApp()` 设为默认 IM 应用
3. 调用 `Registration::RegisterCOMServer(exePath)` 注册 COM CLSID
4. 启动 `OutlookIMPresencePlugin.exe`，Office 会自动发现并加载

注册表路径：
- `HKLM\Software\IM Providers\OutlookIMPresencePlugin` — FriendlyName, ProcessName, GUID
- `HKCU\Software\IM Providers\DefaultIMApp` — 默认 IM 应用名
- `HKCU\Software\IM Providers\OutlookIMPresencePlugin\UpAndRunning` — 运行状态 (0/1/2)

## 日志

日志文件位于 `%APPDATA%\OutlookIMPresencePlugin\logs\plugin.log`，格式：

```
[2026-03-31 14:30:00] [INFO] [CLyncClient] COM server running
```

通过 `%APPDATA%\OutlookIMPresencePlugin\config.ini` 配置日志级别：

```ini
[Logging]
LogLevel=DEBUG
```

支持级别：`DEBUG`、`INFO`、`WARN`、`ERROR`

## 参考文档

- [Integrating IM applications with Office](https://learn.microsoft.com/en-us/office/client-developer/shared/integrating-im-applications-with-office)

## License

MIT
