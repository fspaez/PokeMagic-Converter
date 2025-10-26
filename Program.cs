using ClosedXML.Excel;
using System.Text;
using System.Text.RegularExpressions;

namespace Converter
{
    internal static class Program
    {
        [STAThread]
        static void Main()
        {
            ApplicationConfiguration.Initialize();
            Application.Run(new MainForm());
        }
    }

    // ================================
    // UI PRINCIPAL (2 PESTAÑAS)
    // ================================
    public sealed class MainForm : Form
    {
        private readonly TabControl _tabs = new() { Dock = DockStyle.Fill };

        // Tab 1 (TXT->Excel)
        private ConverterTab _converterTab;

        // Tab 2 (Duplicados)
        private DuplicatesTab _duplicatesTab;

        public MainForm()
        {
            Text = "MTG Tools: Conversor & Duplicados";
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Segoe UI", 10f);
            ClientSize = new Size(980, 620);
            MinimumSize = new Size(860, 540);

            _converterTab = new ConverterTab();
            _duplicatesTab = new DuplicatesTab();

            _tabs.TabPages.Add(new TabPage("TXT → Excel") { Padding = new Padding(8), Controls = { _converterTab } });
            _tabs.TabPages.Add(new TabPage("Detectar duplicados") { Padding = new Padding(8), Controls = { _duplicatesTab } });

            Controls.Add(_tabs);

            AcceptButton = _converterTab.AcceptButtonReference;
            _tabs.SelectedIndexChanged += (_, __) =>
            {
                AcceptButton = _tabs.SelectedIndex == 0
                    ? _converterTab.AcceptButtonReference
                    : _duplicatesTab.AcceptButtonReference;
            };
        }
    }
}
