using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using iTextSharp.text;
using iTextSharp.text.pdf;

namespace WordExcelToPdfMerger
{
    public class MainForm : Form
    {
        private ListBox listBoxFiles;
        private Button btnBrowse, btnRemove, btnUp, btnDown, btnExport;
        private FolderBrowserDialog folderBrowserDialog;
        private Label lblStatus;

        public MainForm()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            this.listBoxFiles = new ListBox { Dock = DockStyle.Top, Height = 300 };
            this.btnBrowse = new Button { Text = "Map kiezen", AutoSize = true };
            this.btnRemove = new Button { Text = "Verwijderen", AutoSize = true };
            this.btnUp = new Button { Text = "Omhoog", AutoSize = true };
            this.btnDown = new Button { Text = "Omlaag", AutoSize = true };
            this.btnExport = new Button { Text = "Exporteer naar PDF", AutoSize = true };
            this.folderBrowserDialog = new FolderBrowserDialog();
            this.lblStatus = new Label { Text = "Klaar", Dock = DockStyle.Bottom, Height = 20 };

            FlowLayoutPanel panel = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 40 };
            panel.Controls.AddRange(new Control[] { btnBrowse, btnRemove, btnUp, btnDown, btnExport });

            this.Controls.Add(lblStatus);
            this.Controls.Add(listBoxFiles);
            this.Controls.Add(panel);

            this.Text = "Word & Excel naar PDF Merger";
            this.Width = 600;
            this.Height = 400;

            btnBrowse.Click += BtnBrowse_Click;
            btnRemove.Click += (s, e) => { if (listBoxFiles.SelectedItem != null) listBoxFiles.Items.Remove(listBoxFiles.SelectedItem); };
            btnUp.Click += (s, e) => MoveItem(-1);
            btnDown.Click += (s, e) => MoveItem(1);
            btnExport.Click += BtnExport_Click;
        }

        private void BtnBrowse_Click(object sender, EventArgs e)
        {
            if (folderBrowserDialog.ShowDialog() == DialogResult.OK)
            {
                string[] files = Directory.GetFiles(folderBrowserDialog.SelectedPath, "*.*", SearchOption.AllDirectories)
                    .Where(f => f.EndsWith(".doc", StringComparison.OrdinalIgnoreCase) ||
                                f.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                                f.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) ||
                                f.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                    .ToArray();

                listBoxFiles.Items.Clear();
                foreach (var f in files) listBoxFiles.Items.Add(f);
            }
        }

        private void MoveItem(int direction)
        {
            if (listBoxFiles.SelectedItem == null || listBoxFiles.SelectedIndex < 0) return;

            int newIndex = listBoxFiles.SelectedIndex + direction;
            if (newIndex < 0 || newIndex >= listBoxFiles.Items.Count) return;

            object selected = listBoxFiles.SelectedItem;
            listBoxFiles.Items.Remove(selected);
            listBoxFiles.Items.Insert(newIndex, selected);
            listBoxFiles.SelectedIndex = newIndex;
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            SaveFileDialog sfd = new SaveFileDialog { Filter = "PDF bestand|*.pdf" };
            if (sfd.ShowDialog() != DialogResult.OK) return;

            string outputPdf = sfd.FileName;
            string tempDir = Path.Combine(Path.GetTempPath(), "OfficeToPdf_" + Guid.NewGuid());
            Directory.CreateDirectory(tempDir);

            List<string> pdfs = new List<string>();

            lblStatus.Text = "Bezig met converteren...";
            this.Refresh();

            foreach (string file in listBoxFiles.Items)
            {
                lblStatus.Text = $"Bezig met: {Path.GetFileName(file)}";
                this.Refresh();

                string tempPdf = Path.Combine(tempDir, Path.GetFileNameWithoutExtension(file) + ".pdf");
                try
                {
                    if (file.EndsWith(".doc", StringComparison.OrdinalIgnoreCase) || file.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                        ConvertWordToPdf(file, tempPdf);
                    else if (file.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) || file.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                        ConvertExcelToPdf(file, tempPdf);

                    pdfs.Add(tempPdf);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Fout bij converteren: " + file + "\n" + ex.Message);
                }
            }

            MergePdfs(pdfs, outputPdf);

            lblStatus.Text = "Klaar!";
            MessageBox.Show("PDF gemaakt: " + outputPdf);
        }

        private void ConvertWordToPdf(string input, string output)
        {
            var wordApp = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
            dynamic app = wordApp;
            var doc = app.Documents.Open(input);
            doc.ExportAsFixedFormat(output, 17); // 17 = PDF export
            doc.Close(false);
            app.Quit();
        }

        private void ConvertExcelToPdf(string input, string output)
        {
            var excelApp = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application"));
            dynamic app = excelApp;
            var wb = app.Workbooks.Open(input);
            wb.ExportAsFixedFormat(0, output); // 0 = PDF export
            wb.Close(false);
            app.Quit();
        }

        private void MergePdfs(List<string> pdfs, string output)
        {
            using (FileStream stream = new FileStream(output, FileMode.Create))
            using (Document doc = new Document())
            using (PdfCopy copy = new PdfCopy(doc, stream))
            {
                doc.Open();
                foreach (string pdf in pdfs)
                {
                    PdfReader reader = new PdfReader(pdf);
                    for (int i = 1; i <= reader.NumberOfPages; i++)
                        copy.AddPage(copy.GetImportedPage(reader, i));
                    reader.Close();
                }
            }
        }
    }
}

