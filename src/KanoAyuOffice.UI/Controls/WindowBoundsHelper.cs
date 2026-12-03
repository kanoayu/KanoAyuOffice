using System;
using System.Windows;

namespace KanoAyuOffice.UI.Controls;

/// <summary>
/// Clamps and centers WPF windows inside the visible desktop work area so title bars and maximize controls stay accessible across DPI scales.
/// </summary>
public static class WindowBoundsHelper
{
    public static void FitToWorkArea(Window window, double preferredWidth = 1120, double preferredHeight = 640)
    {
        if (window == null) return;

        Rect workArea = SystemParameters.WorkArea;
        if (workArea.Width <= 0 || workArea.Height <= 0)
        {
            workArea = new Rect(0, 0, 1280, 688);
        }

        double maxW = Math.Max(480, workArea.Width - 36);
        double maxH = Math.Max(380, workArea.Height - 36);

        window.Width = Math.Min(preferredWidth, maxW);
        window.Height = Math.Min(preferredHeight, maxH);
        window.WindowStartupLocation = WindowStartupLocation.Manual;
        window.Left = workArea.Left + Math.Max(0, (workArea.Width - window.Width) / 2.0);
        window.Top = workArea.Top + Math.Max(0, (workArea.Height - window.Height) / 2.0);
    }
}
