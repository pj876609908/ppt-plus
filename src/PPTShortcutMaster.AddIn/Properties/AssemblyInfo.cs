using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

// 默认对整个程序集关闭 COM 可见性，只显式暴露 Connect 一个类。
// 这样 Core / Office / UI 里的类型不会被意外注册为 COM 组件，
// 也避免与宿主进程中其他加载项的类型产生混淆。
[assembly: ComVisible(false)]

// 前台闸门、配对吞键这些逻辑只在真实按键时才暴露问题，但它们的判定部分是纯函数，
// 可以在单元测试里直接构造输入。用 InternalsVisibleTo 而不是反射：反射版的断言
// 全都淹没在 BindingFlags 里，看不出锁的是什么行为。
// 程序集未强名称签名，所以不需要 PublicKey。
[assembly: InternalsVisibleTo("PPTShortcutMaster.Core.Tests")]
