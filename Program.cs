using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using System.Text.Json;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json.Serialization;

namespace ScriptLauncher
{
    // Classe para representar a estrutura do arquivo config.json
    public class AppConfig
    {
        public string? DefaultScriptPath { get; set; }
        public int DefaultFontSize { get; set; }
        public string? WindowState { get; set; }
        public int DefaultTableWidth { get; set; }
    }

    // Classe para representar a estrutura do arquivo services.json
    public class ServiceInfo
    {
        [JsonPropertyName("Nome Script")]
        public string? NomeScript { get; set; }
        public string? Descrição { get; set; }
        public string? Serviços { get; set; }
        [JsonPropertyName("Ip Servidor")]
        public string? IpServidor { get; set; }
        [JsonPropertyName("Console log")]
        public string? ConsoleLog { get; set; }
    }

    static class Program
    {
        static Process? psProcess;
        static Dictionary<string, ServiceInfo>? serviceMap;
        static List<string>? fullScriptList;

        // Funções nativas para manipular o cursor (caret)
        [DllImport("user32.dll", SetLastError = true)]
        static extern bool CreateCaret(IntPtr hWnd, IntPtr hBitmap, int nWidth, int nHeight);

        [DllImport("user32.dll", SetLastError = true)]
        static extern bool ShowCaret(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true)]
        static extern bool DestroyCaret();

        [DllImport("user32.dll")]
        static extern bool InvalidateRect(IntPtr hWnd, IntPtr lpRect, bool bErase);

        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // Carregar dados do services.json
            LoadServiceData();

            // Carregar configurações do arquivo JSON
            string configFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "config.json");
            AppConfig? config = null;
            if (File.Exists(configFilePath))
            {
                try
                {
                    string jsonContent = File.ReadAllText(configFilePath);
                    config = JsonSerializer.Deserialize<AppConfig>(jsonContent);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Erro ao ler o arquivo de configuração: {ex.Message}", "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            // Define valores padrão
            string? defaultScriptPath = config?.DefaultScriptPath;
            int defaultFontSize = config?.DefaultFontSize ?? 10;
            string? defaultWindowState = config?.WindowState;

            // Painel do lado esquerdo
            Panel leftPanel = new Panel();
            leftPanel.Dock = DockStyle.Left;
            leftPanel.Width = config != null && config.DefaultTableWidth > 0 ? config.DefaultTableWidth : 350;
            leftPanel.BorderStyle = BorderStyle.FixedSingle;
            
            // Painel para a busca e o botão de limpar
            Panel searchPanel = new Panel();
            searchPanel.Dock = DockStyle.Top;
            searchPanel.Height = 25;

            // Caixa de busca
            TextBox textBoxSearch = new TextBox();
            textBoxSearch.PlaceholderText = "Buscar script, descrição, serviço...";
            textBoxSearch.Dock = DockStyle.Fill;
            textBoxSearch.TabIndex = 0;
            
            // Botão Limpar Pesquisa
            Button buttonClearSearch = new Button();
            buttonClearSearch.Text = "X";
            buttonClearSearch.Width = 25;
            buttonClearSearch.Dock = DockStyle.Right;
            buttonClearSearch.TabStop = false;

            searchPanel.Controls.Add(textBoxSearch);
            searchPanel.Controls.Add(buttonClearSearch);
            
            // Botão Selecionar Pasta
            Button buttonSelectFolder = new Button();
            buttonSelectFolder.Text = "Selecionar Pasta";
            buttonSelectFolder.Dock = DockStyle.Top;
            buttonSelectFolder.TabStop = false;

            // Tabela de scripts
            DataGridView dataGridViewScripts = new DataGridView();
            dataGridViewScripts.Dock = DockStyle.Fill;
            dataGridViewScripts.ReadOnly = true;
            dataGridViewScripts.AutoGenerateColumns = false;
            dataGridViewScripts.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dataGridViewScripts.MultiSelect = false;
            dataGridViewScripts.TabStop = false;
            dataGridViewScripts.AllowUserToAddRows = false;
            dataGridViewScripts.ScrollBars = ScrollBars.Both;

            // Adiciona colunas ao DataGridView
            var scriptCol = new DataGridViewTextBoxColumn
            {
                Name = "ScriptColumn",
                HeaderText = "Nome Script",
                DataPropertyName = "NomeScript"
            };
            var descriptionCol = new DataGridViewTextBoxColumn
            {
                Name = "DescriptionColumn",
                HeaderText = "Descrição",
                DataPropertyName = "Descrição"
            };
            var servicesCol = new DataGridViewTextBoxColumn
            {
                Name = "ServicesColumn",
                HeaderText = "Serviços",
                DataPropertyName = "Serviços"
            };
            var ipCol = new DataGridViewTextBoxColumn
            {
                Name = "IPColumn",
                HeaderText = "IP Servidor",
                DataPropertyName = "IpServidor"
            };
            var consoleLogCol = new DataGridViewTextBoxColumn
            {
                Name = "ConsoleLogColumn",
                HeaderText = "Console Log",
                DataPropertyName = "ConsoleLog"
            };
            
            dataGridViewScripts.Columns.Add(scriptCol);
            dataGridViewScripts.Columns.Add(descriptionCol);
            dataGridViewScripts.Columns.Add(servicesCol);
            dataGridViewScripts.Columns.Add(ipCol);
            dataGridViewScripts.Columns.Add(consoleLogCol);

            // Define o modo de redimensionamento das colunas
            scriptCol.AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            descriptionCol.AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            servicesCol.AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            ipCol.AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells;
            consoleLogCol.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            
            // Splitter
            Splitter splitter = new Splitter();
            splitter.Dock = DockStyle.Left;
            splitter.Width = 5;

            // Painel para controles de fonte e limpeza
            Panel fontAndCleanPanel = new Panel();
            fontAndCleanPanel.Dock = DockStyle.Top;
            fontAndCleanPanel.Height = 30;

            // Botão Limpar Terminal
            Button buttonClearTerminal = new Button();
            buttonClearTerminal.Text = "Limpar Terminal";
            buttonClearTerminal.Dock = DockStyle.Right;
            buttonClearTerminal.TabStop = false;

            // Botão Aumentar Fonte
            Button buttonIncreaseFont = new Button();
            buttonIncreaseFont.Text = "+";
            buttonIncreaseFont.Dock = DockStyle.Right;
            buttonIncreaseFont.Width = 30;
            buttonIncreaseFont.TabStop = false;

            // Botão Diminuir Fonte
            Button buttonDecreaseFont = new Button();
            buttonDecreaseFont.Text = "-";
            buttonDecreaseFont.Dock = DockStyle.Right;
            buttonDecreaseFont.Width = 30;
            buttonDecreaseFont.TabStop = false;

            fontAndCleanPanel.Controls.Add(buttonClearTerminal);
            fontAndCleanPanel.Controls.Add(buttonIncreaseFont);
            fontAndCleanPanel.Controls.Add(buttonDecreaseFont);

            // Terminal
            TextBox textBoxTerminal = new TextBox();
            textBoxTerminal.Multiline = true;
            textBoxTerminal.ScrollBars = ScrollBars.Vertical;
            textBoxTerminal.Dock = DockStyle.Fill;
            textBoxTerminal.ReadOnly = true;
            textBoxTerminal.BackColor = Color.Black;
            textBoxTerminal.ForeColor = Color.White;
            textBoxTerminal.Font = new Font("Consolas", defaultFontSize);
            textBoxTerminal.TabStop = false;

            // Input
            TextBox textBoxInput = new TextBox();
            textBoxInput.Dock = DockStyle.Bottom;
            textBoxInput.Height = 40;
            textBoxInput.BackColor = Color.Black;
            textBoxInput.ForeColor = Color.Yellow;
            textBoxInput.Font = new Font("Consolas", defaultFontSize);
            textBoxInput.TabIndex = 1;

            // Caret verde
            textBoxInput.GotFocus += (s, e) =>
            {
                CreateCaret(textBoxInput.Handle, IntPtr.Zero, 2, textBoxInput.Font.Height);
                ShowCaret(textBoxInput.Handle);
                InvalidateRect(textBoxInput.Handle, IntPtr.Zero, true);
            };
            textBoxInput.LostFocus += (s, e) => DestroyCaret();

            // Form principal
            Form1 form = new Form1();
            form.Text = "PowerShell Script Launcher";
            form.Width = 900;
            form.Height = 500;
            form.Icon = new Icon("app.ico");

            // Aplica WindowState do config.json
            if (defaultWindowState != null && defaultWindowState.Equals("Maximized", StringComparison.OrdinalIgnoreCase))
            {
                form.WindowState = FormWindowState.Maximized;
            }
            else if (defaultWindowState != null && defaultWindowState.Equals("FullScreen", StringComparison.OrdinalIgnoreCase))
            {
                form.FormBorderStyle = FormBorderStyle.None;
                form.WindowState = FormWindowState.Maximized;
            }
            else
            {
                form.WindowState = FormWindowState.Normal;
            }

            // Mantém foco no input
            form.Deactivate += (s, e) =>
            {
                form.BeginInvoke((MethodInvoker)(() =>
                {
                    if (form.ActiveControl != textBoxSearch)
                    {
                        textBoxInput.Focus();
                    }
                }));
            };
            
            // Adiciona controles
            leftPanel.Controls.Add(dataGridViewScripts);
            leftPanel.Controls.Add(searchPanel);
            leftPanel.Controls.Add(buttonSelectFolder);

            form.Controls.Add(textBoxTerminal);
            form.Controls.Add(fontAndCleanPanel);
            form.Controls.Add(splitter);
            form.Controls.Add(leftPanel);
            form.Controls.Add(textBoxInput);

            string currentFolder = "";

            // Carrega pasta padrão
            if (!string.IsNullOrEmpty(defaultScriptPath) && Directory.Exists(defaultScriptPath))
            {
                currentFolder = defaultScriptPath;
                fullScriptList = Directory.GetFiles(currentFolder, "*.ps1").ToList();
                UpdateScriptList(dataGridViewScripts, fullScriptList);
            }

            // Botão selecionar pasta
            buttonSelectFolder.Click += (s, e) =>
            {
                using (var dialog = new FolderBrowserDialog())
                {
                    if (dialog.ShowDialog() == DialogResult.OK)
                    {
                        currentFolder = dialog.SelectedPath;
                        fullScriptList = Directory.GetFiles(currentFolder, "*.ps1").ToList();
                        UpdateScriptList(dataGridViewScripts, fullScriptList);
                    }
                }
            };

            // Busca
            textBoxSearch.TextChanged += (s, e) =>
            {
                var searchText = textBoxSearch.Text.ToLower();
                var filteredList = fullScriptList?
                    .Where(path =>
                    {
                        string? scriptName = Path.GetFileNameWithoutExtension(path);
                        if (scriptName != null && serviceMap != null && serviceMap.TryGetValue(scriptName, out ServiceInfo? serviceInfo))
                        {
                            return scriptName.ToLower().Contains(searchText) ||
                                   (serviceInfo.Descrição?.ToLower() ?? "").Contains(searchText) ||
                                   (serviceInfo.Serviços?.ToLower() ?? "").Contains(searchText);
                        }
                        return scriptName?.ToLower().Contains(searchText) ?? false;
                    })
                    .ToList();
                
                if (filteredList != null)
                {
                    UpdateScriptList(dataGridViewScripts, filteredList);
                }
            };
            
            // Botão Limpar Pesquisa
            buttonClearSearch.Click += (s, e) =>
            {
                textBoxSearch.Clear();
                textBoxSearch.Focus();
            };
            
            // Criação do menu de contexto
            var contextMenuStrip = new ContextMenuStrip();
            dataGridViewScripts.ContextMenuStrip = contextMenuStrip;

            // Associa o evento de clique do botão direito
            dataGridViewScripts.MouseDown += (s, e) =>
            {
                if (e.Button == MouseButtons.Right)
                {
                    var hitTest = dataGridViewScripts.HitTest(e.X, e.Y);
                    if (hitTest.RowIndex >= 0 && hitTest.ColumnIndex >= 0)
                    {
                        dataGridViewScripts.ClearSelection();
                        dataGridViewScripts.Rows[hitTest.RowIndex].Selected = true;

                        contextMenuStrip.Items.Clear();

                        var cellValue = dataGridViewScripts.Rows[hitTest.RowIndex].Cells["ConsoleLogColumn"].Value;
                        string? logPath = cellValue?.ToString();

                        if (!string.IsNullOrEmpty(logPath) && Directory.Exists(logPath))
                        {
                            try
                            {
                                var logFiles = Directory.GetFiles(logPath, "*.log")
                                    .OrderByDescending(f => File.GetLastWriteTime(f))
                                    .ToList();

                                if (logFiles.Count > 0)
                                {
                                    foreach (var file in logFiles)
                                    {
                                        var fileName = Path.GetFileName(file);
                                        var lastModified = File.GetLastWriteTime(file);
                                        var toolStripItem = new ToolStripMenuItem($"{fileName} - {lastModified:dd/MM/yyyy HH:mm:ss}");
                                        toolStripItem.Tag = file;
                                        toolStripItem.Click += (sender, args) =>
                                        {
                                            try
                                            {
                                                Process.Start(new ProcessStartInfo(toolStripItem.Tag.ToString()) { UseShellExecute = true });
                                            }
                                            catch (Exception ex)
                                            {
                                                MessageBox.Show($"Não foi possível abrir o arquivo: {ex.Message}", "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                                            }
                                        };
                                        contextMenuStrip.Items.Add(toolStripItem);
                                    }
                                }
                                else
                                {
                                    contextMenuStrip.Items.Add(new ToolStripMenuItem("Nenhum arquivo de log encontrado") { Enabled = false });
                                }
                            }
                            catch (Exception ex)
                            {
                                contextMenuStrip.Items.Add(new ToolStripMenuItem($"Erro ao listar logs: {ex.Message}") { Enabled = false });
                            }
                        }
                        else
                        {
                            contextMenuStrip.Items.Add(new ToolStripMenuItem("Nenhum arquivo de log encontrado") { Enabled = false });
                        }
                    }
                }
            };

            // Duplo clique na lista (para executar script)
            dataGridViewScripts.DoubleClick += (s, e) =>
            {
                if (dataGridViewScripts.SelectedRows.Count == 0) return;

                if (psProcess != null && !psProcess.HasExited)
                {
                    psProcess.Kill();
                    psProcess.Dispose();
                }

                string scriptName = dataGridViewScripts.SelectedRows[0].Cells["ScriptColumn"].Value.ToString();
                string scriptPath = Path.Combine(currentFolder, scriptName + ".ps1");

                textBoxTerminal.Clear();
                textBoxTerminal.AppendText($"Executando: {scriptPath}\r\n");

                var psi = new ProcessStartInfo
                {
                    FileName = "powershell.exe",
                    Arguments = $"-NoExit -File \"{scriptPath}\"",
                    WorkingDirectory = Path.GetDirectoryName(scriptPath),
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    RedirectStandardInput = true,
                    UseShellExecute = false,
                    CreateNoWindow = true
                };

                psProcess = new Process();
                psProcess.StartInfo = psi;

                psProcess.EnableRaisingEvents = true;
                psProcess.Exited += (sender, args) =>
                {
                    textBoxTerminal.Invoke((MethodInvoker)(() =>
                        textBoxTerminal.AppendText($"\r\n--- Script Finalizado ---")));
                };

                psProcess.OutputDataReceived += (sender, args) =>
                {
                    if (args.Data != null)
                        textBoxTerminal.Invoke((MethodInvoker)(() =>
                            textBoxTerminal.AppendText(args.Data + Environment.NewLine)));
                };

                psProcess.ErrorDataReceived += (sender, args) =>
                {
                    if (args.Data != null)
                        textBoxTerminal.Invoke((MethodInvoker)(() =>
                            textBoxTerminal.AppendText("ERROR: " + args.Data + Environment.NewLine)));
                };

                psProcess.Start();
                psProcess.BeginOutputReadLine();
                psProcess.BeginErrorReadLine();
                textBoxInput.Focus();
            };

            // Input do usuário
            textBoxInput.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    if (psProcess != null && !psProcess.HasExited)
                    {
                        textBoxTerminal.Clear(); 
                        psProcess.StandardInput.WriteLine(textBoxInput.Text);
                        textBoxInput.Clear();
                        e.SuppressKeyPress = true;
                    }
                }
            };

            // Botão Limpar
            buttonClearTerminal.Click += (s, e) =>
            {
                textBoxTerminal.Clear();
                textBoxInput.Focus();
            };

            // Aumentar fonte
            buttonIncreaseFont.Click += (s, e) =>
            {
                var newSize = textBoxTerminal.Font.Size + 1;
                if (newSize <= 24)
                {
                    textBoxTerminal.Font = new Font(textBoxTerminal.Font.FontFamily, newSize);
                    textBoxInput.Font = new Font(textBoxInput.Font.FontFamily, newSize);
                }
                textBoxInput.Focus();
            };

            // Diminuir fonte
            buttonDecreaseFont.Click += (s, e) =>
            {
                var newSize = textBoxTerminal.Font.Size - 1;
                if (newSize >= 8)
                {
                    textBoxTerminal.Font = new Font(textBoxTerminal.Font.FontFamily, newSize);
                    textBoxInput.Font = new Font(textBoxInput.Font.FontFamily, newSize);
                }
                textBoxInput.Focus();
            };

            // Atalhos de teclado
            form.KeyPreview = true;
            form.KeyDown += (s, e) =>
            {
                if (e.Control && e.KeyCode == Keys.L)
                {
                    textBoxTerminal.Clear();
                    textBoxInput.Focus();
                    SendKeys.SendWait("{ENTER}");
                }
                else if (e.Control && (e.KeyCode == Keys.Add || e.KeyCode == Keys.Oemplus))
                {
                    var newSize = textBoxTerminal.Font.Size + 1;
                    if (newSize <= 24)
                    {
                        textBoxTerminal.Font = new Font(textBoxTerminal.Font.FontFamily, newSize);
                        textBoxInput.Font = new Font(textBoxInput.Font.FontFamily, newSize);
                    }
                    textBoxInput.Focus();
                }
                else if (e.Control && (e.KeyCode == Keys.Subtract || e.KeyCode == Keys.OemMinus))
                {
                    var newSize = textBoxTerminal.Font.Size - 1;
                    if (newSize >= 8)
                    {
                        textBoxTerminal.Font = new Font(textBoxTerminal.Font.FontFamily, newSize);
                        textBoxInput.Font = new Font(textBoxInput.Font.FontFamily, newSize);
                    }
                    textBoxInput.Focus();
                }
            };

            Application.Run(form);
        }

        private static void LoadServiceData()
        {
            string servicesFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "services.json");
            if (File.Exists(servicesFilePath))
            {
                try
                {
                    string jsonContent = File.ReadAllText(servicesFilePath);
                    var services = JsonSerializer.Deserialize<List<ServiceInfo>>(jsonContent);
                    serviceMap = services?.ToDictionary(s => s.NomeScript!, s => s) ?? new Dictionary<string, ServiceInfo>();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Erro ao ler o arquivo services.json: {ex.Message}", "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    serviceMap = new Dictionary<string, ServiceInfo>();
                }
            }
            else
            {
                MessageBox.Show("O arquivo services.json não foi encontrado.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                serviceMap = new Dictionary<string, ServiceInfo>();
            }
        }

        private static void UpdateScriptList(DataGridView dataGridView, List<string> scripts)
        {
            dataGridView.Rows.Clear();
            if (serviceMap == null) return;
            foreach (var script in scripts)
            {
                string scriptName = Path.GetFileNameWithoutExtension(script);
                if (serviceMap.TryGetValue(scriptName, out ServiceInfo? serviceInfo))
                {
                    dataGridView.Rows.Add(
                        serviceInfo.NomeScript,
                        serviceInfo.Descrição,
                        serviceInfo.Serviços,
                        serviceInfo.IpServidor,
                        serviceInfo.ConsoleLog
                    );
                }
                else
                {
                    dataGridView.Rows.Add(scriptName, "N/A", "N/A", "N/A", "N/A");
                }
            }
        }
    }
}
