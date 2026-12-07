using Xunit;

// 配置目录重定向是全局状态，测试类之间不能并行，否则互相踩 %TEMP% 目录。
[assembly: CollectionBehavior(DisableTestParallelization = true)]
