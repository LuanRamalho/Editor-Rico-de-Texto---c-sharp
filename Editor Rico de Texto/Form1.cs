using System;
using System.Drawing;
using System.Windows.Forms;
using System.Drawing.Printing;
using System.Runtime.InteropServices;

namespace RichTextEditorApp
{
    public partial class MainForm : Form
    {
        private RichTextBox textEditor;
        private ToolStrip toolBar;

        // --- CONSTANTES E STRUCTS PARA RENDERIZAÇÃO RTF ---
        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        private struct CHARRANGE { public int cpMin, cpMax; }

        [StructLayout(LayoutKind.Sequential)]
        private struct FORMATRANGE
        {
            public IntPtr hdc;
            public IntPtr hdcTarget;
            public RECT rc;
            public RECT rcPage;
            public CHARRANGE chrg;
        }

        private const int WM_USER = 0x0400;
        private const int EM_FORMATRANGE = WM_USER + 57;

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        // --- CONSTANTES PARA FORMATAÇÃO (JUSTIFICAR E LISTAS) ---
        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref PARAFORMAT2 lParam);

        private const int EM_SETPARAFORMAT = WM_USER + 71;
        private const int PFM_ALIGNMENT = 0x00000008;
        private const int PFM_NUMBERING = 0x00000020;
        private const int PFM_NUMBERINGSTART = 0x00008000;
        private const int PFM_NUMBERINGSTYLE = 0x00002000;
        private const short PFA_JUSTIFY = 0x0004;

        [StructLayout(LayoutKind.Sequential)]
        private struct PARAFORMAT2
        {
            public int cbSize;
            public uint dwMask;
            public short wNumbering;
            public short wReserved;
            public int dxStartIndent;
            public int dxRightIndent;
            public int dxOffset;
            public short wAlignment;
            public short cTabCount;
            [MarshalAs(UnmanagedType.ByValArray, SizeConst = 32)]
            public int[] rgxTabs;
            public int dySpaceBefore;
            public int dySpaceAfter;
            public int dyLineSpacing;
            public short sStyle;
            public byte bLineSpacingRule;
            public byte bOutlineLevel;
            public short wShadingValue;
            public short wShadingStyle;
            public short wNumberingStart;
            public short wNumberingStyle;
            public short wNumberingTab;
            public short wBorderSpace;
            public short wBorderWidth;
            public short wBorders;
        }

        public MainForm()
        {
            InitializeComponent();
            SetupEditor();
            SetupToolbar();
            this.Text = "Editor de Texto Rico Pro";
            this.Size = new Size(1150, 600);
            this.StartPosition = FormStartPosition.CenterScreen;
        }

        private void InitializeComponent()
        {
            this.textEditor = new RichTextBox();
            this.toolBar = new ToolStrip();
            this.SuspendLayout();

            this.textEditor.Dock = DockStyle.Fill;
            this.textEditor.Font = new Font("Segoe UI", 12);
            this.textEditor.AcceptsTab = true;
            this.textEditor.DetectUrls = true;

            this.Controls.Add(this.textEditor);
            this.Controls.Add(this.toolBar);

            this.ResumeLayout(false);
        }

        private void SetupToolbar()
        {
            toolBar.BackColor = Color.FromArgb(45, 45, 48);
            toolBar.ForeColor = Color.White;
            toolBar.GripStyle = ToolStripGripStyle.Hidden;
            toolBar.Padding = new Padding(5);

            AddButton("Cor", Color.LightCoral, (s, e) => ChangeColor());
            AddButton("Aumentar", Color.LightBlue, (s, e) => ChangeFontSize(1));
            AddButton("Diminuir", Color.LightBlue, (s, e) => ChangeFontSize(-1));
            
            toolBar.Items.Add(new ToolStripSeparator());
            
            AddButton("B", Color.White, (s, e) => ToggleStyle(FontStyle.Bold));
            AddButton("I", Color.White, (s, e) => ToggleStyle(FontStyle.Italic));
            AddButton("U", Color.White, (s, e) => ToggleStyle(FontStyle.Underline));
            AddButton("S", Color.White, (s, e) => ToggleStyle(FontStyle.Strikeout)); 
            
            AddButton("x²", Color.LightYellow, (s, e) => SetScript(true));
            AddButton("x₂", Color.LightYellow, (s, e) => SetScript(false));
            
            toolBar.Items.Add(new ToolStripSeparator());
            
            AddButton("⬅", Color.LightGray, (s, e) => textEditor.SelectionAlignment = HorizontalAlignment.Left);
            AddButton("Center", Color.LightGray, (s, e) => textEditor.SelectionAlignment = HorizontalAlignment.Center);
            AddButton("➡", Color.LightGray, (s, e) => textEditor.SelectionAlignment = HorizontalAlignment.Right);
            AddButton("Justify", Color.LightGray, (s, e) => SetJustify());
            
            toolBar.Items.Add(new ToolStripSeparator());
            
            AddButton("• Bullet List", Color.PaleGreen, (s, e) => SetListStyle(1)); 
            AddButton("1. Number List", Color.PaleGreen, (s, e) => SetListStyle(2)); 
            AddButton("Link", Color.SkyBlue, (s, e) => InsertHyperlink());
            AddButton("PDF", Color.Gold, (s, e) => SaveAsPdf());
        }

        private void AddButton(string text, Color backColor, EventHandler action)
        {
            ToolStripButton btn = new ToolStripButton(text);
            btn.DisplayStyle = ToolStripItemDisplayStyle.Text;
            btn.Font = new Font("Segoe UI", 9, FontStyle.Bold);
            btn.Margin = new Padding(2);
            btn.BackColor = backColor;
            btn.ForeColor = Color.Black;
            btn.Click += action;
            toolBar.Items.Add(btn);
        }

        // --- MÉTODOS DE FORMATAÇÃO ---
        private void ChangeColor() { using (ColorDialog cd = new ColorDialog()) if (cd.ShowDialog() == DialogResult.OK) textEditor.SelectionColor = cd.Color; }
        
        private void ChangeFontSize(float delta) 
        { 
            Font currentFont = textEditor.SelectionFont ?? textEditor.Font;
            textEditor.SelectionFont = new Font(currentFont.FontFamily, Math.Max(currentFont.Size + delta, 1), currentFont.Style); 
        }

        private void ToggleStyle(FontStyle style) 
        { 
            if (textEditor.SelectionFont == null) return;
            textEditor.SelectionFont = new Font(textEditor.SelectionFont, textEditor.SelectionFont.Style ^ style); 
        }

        private void SetScript(bool isSuperscript) => textEditor.SelectionCharOffset = isSuperscript ? 10 : -10;

        private void SetJustify()
        {
            PARAFORMAT2 fmt = new PARAFORMAT2 { cbSize = Marshal.SizeOf(typeof(PARAFORMAT2)), dwMask = PFM_ALIGNMENT, wAlignment = PFA_JUSTIFY };
            SendMessage(textEditor.Handle, EM_SETPARAFORMAT, IntPtr.Zero, ref fmt);
        }

        private void SetListStyle(short type)
        {
            PARAFORMAT2 fmt = new PARAFORMAT2 { cbSize = Marshal.SizeOf(typeof(PARAFORMAT2)), dwMask = PFM_NUMBERING, wNumbering = type };
            if (type == 2) { fmt.dwMask |= PFM_NUMBERINGSTART | PFM_NUMBERINGSTYLE; fmt.wNumberingStart = 1; fmt.wNumberingStyle = 0x200; }
            SendMessage(textEditor.Handle, EM_SETPARAFORMAT, IntPtr.Zero, ref fmt);
        }

        private void InsertHyperlink()
        {
            string url = Microsoft.VisualBasic.Interaction.InputBox("Digite a URL:", "Inserir Link", "https://");
            if (!string.IsNullOrEmpty(url)) textEditor.SelectedText = url;
        }

        // --- NOVO ALGORITMO DE SALVAMENTO PDF (CORRIGIDO) ---
        private void SaveAsPdf()
        {
            PrintDocument pd = new PrintDocument();
            int lastCharIndex = 0;

            pd.BeginPrint += (s, ev) => lastCharIndex = 0;
            
            pd.PrintPage += (s, ev) =>
            {
                // Define a área de impressão baseada nas margens do documento
                // O uso de HardMarginX/Y ajuda a compensar deslocamentos do driver de PDF
                Rectangle marginBounds = ev.MarginBounds;
                
                // Renderiza o conteúdo e atualiza o índice do último caractere para suporte a múltiplas páginas
                lastCharIndex = PrintRichText(ev.Graphics, marginBounds, lastCharIndex, ev.PageSettings);
                
                // Verifica se ainda há texto para imprimir em uma próxima página
                ev.HasMorePages = lastCharIndex < textEditor.TextLength && lastCharIndex > 0;
            };

            PrintDialog printDialog = new PrintDialog { Document = pd };
            if (printDialog.ShowDialog() == DialogResult.OK) 
            {
                pd.Print();
            }
        }

        private int PrintRichText(Graphics g, Rectangle marginBounds, int charFrom, PageSettings settings)
        {
            // FORMATRANGE precisa de medidas em Twips (1/1440 de polegada)
            const double TwipsPerInch = 1440.0;

            // Calcula as coordenadas da margem convertendo de centésimos de polegada para Twips
            RECT rectMargin = new RECT
            {
                Left = (int)(marginBounds.Left * 14.4),
                Top = (int)(marginBounds.Top * 14.4),
                Right = (int)(marginBounds.Right * 14.4),
                Bottom = (int)(marginBounds.Bottom * 14.4)
            };

            // Calcula o tamanho total da página em Twips
            RECT rectPage = new RECT
            {
                Left = 0, Top = 0,
                Right = (int)(settings.PaperSize.Width * 14.4),
                Bottom = (int)(settings.PaperSize.Height * 14.4)
            };

            IntPtr hdc = g.GetHdc();
            
            FORMATRANGE fmtRange = new FORMATRANGE
            {
                chrg = new CHARRANGE { cpMin = charFrom, cpMax = textEditor.TextLength },
                hdc = hdc,
                hdcTarget = hdc,
                rc = rectMargin,
                rcPage = rectPage
            };

            IntPtr lParam = Marshal.AllocCoTaskMem(Marshal.SizeOf(fmtRange));
            Marshal.StructureToPtr(fmtRange, lParam, false);

            // O parâmetro wParam como (IntPtr)1 indica que deve renderizar (não apenas medir)
            IntPtr res = SendMessage(textEditor.Handle, EM_FORMATRANGE, (IntPtr)1, lParam);

            // Limpa o cache de renderização do componente (essencial para não travar o driver)
            SendMessage(textEditor.Handle, EM_FORMATRANGE, IntPtr.Zero, IntPtr.Zero);

            Marshal.FreeCoTaskMem(lParam);
            g.ReleaseHdc(hdc);

            return res.ToInt32();
        }

        private void SetupEditor() => textEditor.BackColor = Color.WhiteSmoke;
    }
}