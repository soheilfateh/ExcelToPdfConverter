using System;
using System.IO;
using System.Drawing;
using System.Windows.Forms;
using OfficeOpenXml;
using iText.Kernel.Pdf;
using iText.Layout;
using iText.Layout.Element;

namespace ExcelToPdfConverter
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            SetupUI();
        }

        private void SetupUI()
        {
            this.Text = "Excel to PDF Converter PRO";
            this.Size = new System.Drawing.Size(550, 350);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.FromArgb(240, 240, 240);   // خاکستری روشن
            this.ForeColor = Color.FromArgb(30, 30, 30);
            this.Font = new Font("Segoe UI", 9.5F);

            // File list
            ListBox lstFiles = new ListBox
            {
                Location = new System.Drawing.Point(20, 50),
                Size = new System.Drawing.Size(400, 100),
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle
            };

            // Add files button
            Button btnAdd = new Button
            {
                //Location = new System.Drawing.Point(490, 50),
                //Size = new System.Drawing.Size(100, 35),
                Location = new System.Drawing.Point(430, 50),
                Size = new System.Drawing.Size(160, 30),
                Text = "Add Files",
                BackColor = Color.FromArgb(0, 122, 204),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9F, FontStyle.Bold)
            };
            btnAdd.Click += (s, e) =>
            {
                OpenFileDialog dlg = new OpenFileDialog
                {
                    Multiselect = true,
                    Filter = "Excel Files|*.xlsx;*.xls"
                };
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    foreach (string f in dlg.FileNames)
                        if (!lstFiles.Items.Contains(f))
                            lstFiles.Items.Add(f);
                }
            };

            // Output folder
            TextBox txtOutput = new TextBox
            {
                Location = new System.Drawing.Point(20, 170),
                Size = new System.Drawing.Size(400, 30),
                Text = Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                ReadOnly = true,
                BackColor = Color.White
            };
            Button btnBrowse = new Button
            {
                Location = new System.Drawing.Point(430, 170),
                Size = new System.Drawing.Size(160,30),
                Text = "Output Folder",
                BackColor = Color.FromArgb(0, 122, 204),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnBrowse.Click += (s, e) =>
            {
                using (var fbd = new FolderBrowserDialog())
                {
                    if (fbd.ShowDialog() == DialogResult.OK)
                        txtOutput.Text = fbd.SelectedPath;
                }
            };

            // Convert button
            Button btnConvert = new Button
            {
                Location = new System.Drawing.Point(20, 210),
                Size = new System.Drawing.Size(570, 50),
                Text = "Convert All to PDF",
                BackColor = Color.FromArgb(0, 160, 0),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 12F, FontStyle.Bold),
                FlatStyle = FlatStyle.Flat
            };
            btnConvert.Click += (s, e) =>
            {
                if (lstFiles.Items.Count == 0)
                {
                    MessageBox.Show("Please add at least one Excel file.", "Warning",
                                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                int done = 0;
                foreach (string file in lstFiles.Items)
                {
                    string pdf = Path.Combine(txtOutput.Text,
                               Path.GetFileNameWithoutExtension(file) + ".pdf");
                    try
                    {
                        ConvertSingle(file, pdf);
                        done++;
                    }
                    catch { }
                }

                MessageBox.Show($"Done! {done} file(s) converted.\nOutput: {txtOutput.Text}",
                    "Success!", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };

            // Add all controls
            this.Controls.Add(lstFiles);
            this.Controls.Add(btnAdd);
            this.Controls.Add(txtOutput);
            this.Controls.Add(btnBrowse);
            this.Controls.Add(btnConvert);
        }

        private void ConvertSingle(string excelPath, string pdfPath)
        {
            using (var package = new ExcelPackage(new FileInfo(excelPath)))
            {
                var ws = package.Workbook.Worksheets[0];
                var writer = new PdfWriter(pdfPath);
                var pdf = new PdfDocument(writer);
                var doc = new Document(pdf);

                var table = new Table(ws.Dimension.Columns).UseAllAvailableWidth();
                for (int c = 1; c <= ws.Dimension.Columns; c++)
                    table.AddHeaderCell(ws.Cells[1, c].Text);
                for (int r = 2; r <= ws.Dimension.Rows; r++)
                    for (int c = 1; c <= ws.Dimension.Columns; c++)
                        table.AddCell(ws.Cells[r, c].Text);

                doc.Add(table);
                doc.Close();
            }
        }
    }
}