namespace PPTShortcutMaster.Office
{
    /// <summary>
    /// PowerPoint / Office 枚举常量。
    ///
    /// 之所以手写常量而不引用 Office PIA：本机没有可用的 PIA，而且引入 PIA 会把
    /// 程序集绑定固定到某个 Office 版本。使用 dynamic 晚期绑定 + 常量可以跨版本工作。
    /// </summary>
    public static class PptEnums
    {
        // PpSelectionType
        public const int ppSelectionNone = 0;
        public const int ppSelectionSlides = 1;
        public const int ppSelectionShapes = 2;
        public const int ppSelectionText = 3;

        // MsoTriState
        public const int msoFalse = 0;
        public const int msoTrue = -1;

        // MsoAlignCmd
        public const int msoAlignLefts = 0;
        public const int msoAlignCenters = 1;
        public const int msoAlignRights = 2;
        public const int msoAlignTops = 3;
        public const int msoAlignMiddles = 4;
        public const int msoAlignBottoms = 5;

        // MsoDistributeCmd
        public const int msoDistributeHorizontally = 0;
        public const int msoDistributeVertically = 1;

        // MsoScaleFrom (PowerPoint 2013+)：缩放基准点
        public const int msoScaleFromTopLeft = 0;
        public const int msoScaleFromMiddle = 1;
        public const int msoScaleFromBottomRight = 2;

        // PpSlideLayout / PpWindowType 等未使用的枚举不在此列出，按需补充。
    }

    /// <summary>命令执行结果。</summary>
    public sealed class CommandResult
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public string CommandId { get; set; }

        public static CommandResult Ok(string commandId, string message)
        {
            return new CommandResult { Success = true, CommandId = commandId, Message = message };
        }

        public static CommandResult Fail(string commandId, string message)
        {
            return new CommandResult { Success = false, CommandId = commandId, Message = message };
        }

        public override string ToString()
        {
            return (Success ? "OK  " : "FAIL") + " " + CommandId + " : " + Message;
        }
    }
}
