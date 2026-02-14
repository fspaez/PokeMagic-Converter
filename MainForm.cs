using System.Drawing;
using System.Windows.Forms;
using Converter;

namespace Converter
{
    // UI PRINCIPAL (3 PESTAÑAS)
    public sealed class MainForm : Form
    {
        private readonly TabControl _tabs = new() { Dock = DockStyle.Fill };
        private readonly ConverterTab _converterTab;
        private readonly GridTab _gridTab;
        private readonly DuplicatesTab _duplicatesTab;

        public MainForm()
        {
            Text = "MTG Tools: Conversor, Grilla & Duplicados";
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.Dpi;
            Font = new Font("Segoe UI", 10f);
            ClientSize = new Size(980, 620);
            MinimumSize = new Size(860, 540);

            _converterTab = new ConverterTab();
            _gridTab = new GridTab();
            _duplicatesTab = new DuplicatesTab();

            _converterTab.RecordsConverted += records =>
            {
                var dr = MessageBox.Show(this,
                    "¿Cargar las cartas convertidas en la grilla para cotizar y gestionar ventas?",
                    "Cargar en grilla", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (dr == DialogResult.Yes)
                {
                    _gridTab.LoadFromRecords(records);
                    _tabs.SelectedIndex = 1;
                }
            };

            _tabs.TabPages.Add(new TabPage("TXT → Excel") { Padding = new Padding(8), Controls = { _converterTab } });
            _tabs.TabPages.Add(new TabPage("Grilla / Cotizador") { Padding = new Padding(8), Controls = { _gridTab } });
            _tabs.TabPages.Add(new TabPage("Detectar duplicados") { Padding = new Padding(8), Controls = { _duplicatesTab } });

            Controls.Add(_tabs);

            AcceptButton = _converterTab.AcceptButtonReference;
            _tabs.SelectedIndexChanged += (_, __) =>
            {
                AcceptButton = _tabs.SelectedIndex switch
                {
                    0 => _converterTab.AcceptButtonReference,
                    1 => _gridTab.AcceptButtonReference,
                    _ => _duplicatesTab.AcceptButtonReference,
                };
            };
        }
    }
}
