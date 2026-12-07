using System;
using System.Runtime.InteropServices;

namespace PPTShortcutMaster.PoC
{
    public sealed class PowerPointCommandService
    {
        public void ExecuteBuiltInCommand(string idMso)
        {
            if (string.IsNullOrWhiteSpace(idMso))
                throw new ArgumentException("idMso cannot be empty.", "idMso");

            dynamic app = GetRunningPowerPoint();
            app.CommandBars.ExecuteMso(idMso);
        }

        public void AlignSelectedShapesLeft()
        {
            dynamic app = GetRunningPowerPoint();

            // Office MsoAlignCmd.msoAlignLefts = 0
            // Office MsoTriState.msoFalse = 0
            // RelativeTo=false aligns the selected shapes relative to one another,
            // rather than to the slide edge.
            dynamic selection = app.ActiveWindow.Selection;
            dynamic shapeRange = selection.ShapeRange;
            shapeRange.Align(0, 0);
        }

        private static object GetRunningPowerPoint()
        {
            try
            {
                return Marshal.GetActiveObject("PowerPoint.Application");
            }
            catch (COMException ex)
            {
                throw new InvalidOperationException(
                    "PowerPoint is not running or its COM automation object is unavailable. " +
                    "Start the desktop PowerPoint application and open a presentation.", ex);
            }
        }
    }
}
