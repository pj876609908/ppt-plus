using System.Runtime.InteropServices;

// 默认对整个程序集关闭 COM 可见性，只显式暴露 Connect 一个类。
// 这样 Core / Office / UI 里的类型不会被意外注册为 COM 组件，
// 也避免与宿主进程中其他加载项的类型产生混淆。
[assembly: ComVisible(false)]
