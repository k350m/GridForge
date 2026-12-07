using System;
using System.Windows.Forms;

namespace GridForge
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
#pragma warning disable WFO5001
            Application.SetColorMode(SystemColorMode.Classic);
#pragma warning restore WFO5001
            ApplicationConfiguration.Initialize();
            Application.Run(new MainForm());
        }
    }
}
