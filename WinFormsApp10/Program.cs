using WinFormsApp10;

namespace WinFormsApp10
{
    internal static class Program
    {
        /// <summary>
        ///  Главная точка входа для приложения.
        /// </summary>
        [STAThread]
        static void Main()
        {
            // Для старых версий .NET Framework:
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Form1());
        }
    }
}