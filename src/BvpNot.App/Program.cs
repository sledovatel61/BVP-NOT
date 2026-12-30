using System;
using System.Windows.Forms;
using BvpNot.Core;

namespace BvpNot.App
{
    internal static class Program
    {
        [STAThread]
        private static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm(new MergeService()));
        }
    }
}
