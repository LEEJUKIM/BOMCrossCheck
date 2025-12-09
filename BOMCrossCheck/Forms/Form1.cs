using System.Runtime.InteropServices;
using System;
using System.Data;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using BOMCrossCheck.UI;
using BOMCrossCheck.Services;
using BOMCrossCheck.Models;
using System.Collections.Generic;

namespace BOMCrossCheck
{


    public partial class hanaelectronics : Form, IResetView
    {

        private string _originalPath;
        private string _sapPath;
        private string _mesPath;
        private string _machinePath;

        public TextBox TxtPathOriginal => textPathOriginal;
        public TextBox TxtPathSAP => textPathSAP;
        public TextBox TxtPathMES => textPathMES;
        public TextBox TxtPathMachine => textPathMachine;

        public DataGridView DgvOriginal => dgvOriginal;
        public DataGridView DgvSap => dgvSap;
        public DataGridView DgvMes => dgvMes;
        public DataGridView DgvSmt => dgvSmt;

        public DataGridView DgvMismatch => dgvMismatch;


        public void ClearPaths()
        {
            _originalPath = null;
            _sapPath = null;
            _mesPath = null;
            _machinePath = null;
        }

        public hanaelectronics()
        {
            InitializeComponent();

            // 1) 모든 2단 수직 분할(Orientation.Horizontal) 컨테이너의 최소 높이 낮추기
            void RelaxMinSize(SplitContainer sc)
            {
                sc.Panel1MinSize = 0;
                sc.Panel2MinSize = 0;
                // 시각/조작 편의
                sc.SplitterWidth = Math.Max(3, sc.SplitterWidth);
                sc.IsSplitterFixed = false; // 사용자/레이아웃 모두 줄일 수 있게
            }

            // 상단 라벨쪽
            RelaxMinSize(splitContainer2);
            RelaxMinSize(splitContainer3);
            RelaxMinSize(splitContainer4);
            RelaxMinSize(splitContainer5);
            RelaxMinSize(splitContainer6);
            RelaxMinSize(splitContainer7);
            RelaxMinSize(splitContainer8);
            RelaxMinSize(splitContainer9);
            RelaxMinSize(splitContainer10);
            RelaxMinSize(splitContainer11);
            RelaxMinSize(splitContainer12);
            RelaxMinSize(splitContainer13);
            RelaxMinSize(splitContainer14);
            RelaxMinSize(splitContainer15);
            RelaxMinSize(splitContainer16);

            // 2) 버튼·텍스트박스의 MinimumSize도 없애기
            textPathOriginal.MinimumSize = Size.Empty;
            textPathSAP.MinimumSize = Size.Empty;
            textPathMES.MinimumSize = Size.Empty;
            textPathMachine.MinimumSize = Size.Empty;
            btnOpenOriginal.MinimumSize = Size.Empty;
            btnOpenSAP.MinimumSize = Size.Empty;
            btnOpenMES.MinimumSize = Size.Empty;
            btnOpenMachine.MinimumSize = Size.Empty;

            // (선택) 상단 라벨 영역 Dock=Fill 중복 제거
            FixTitleContainerOverlap();

            textPathOriginal.KeyDown += textBox_KeyDown;
            textPathSAP.KeyDown += textBox_KeyDown;
            textPathMES.KeyDown += textBox_KeyDown;
            textPathMachine.KeyDown += textBox_KeyDown;

            GridInit.Apply(dgvOriginal);
            GridInit.Apply(dgvSap);
            GridInit.Apply(dgvMes);
            GridInit.Apply(dgvSmt);
            GridInit.Apply(dgvMismatch);

            Image original_folder = Properties.Resources.folder;

            // 버튼에 적용
            InitButtons();

            dgvMismatch.DataBindingComplete += DgvMismatch_DataBindingComplete;

            btnOpenOriginal.Click += btnOpenOriginal_Click;
            btnOpenSAP.Click += btnOpenSAP_Click;
            btnOpenMES.Click += btnOpenMES_Click;
            btnOpenMachine.Click += btnOpenMachine_Click;

            btnCompare.Click += BtnCompare_Click;
            btnReset.Click += BtnReset_Click;
            this.Load += Form1_Load;

            var tl = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 1 };
            tl.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            tl.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            splitContainer3.Panel2.Controls.Add(tl);

            splitContainer3.SplitterMoved += (_, __) => FitLabelFont(label3, tl);
            splitContainer3.SizeChanged += (_, __) => FitLabelFont(label3, tl);
            label3.TextChanged += (_, __) => FitLabelFont(label3, tl);

            splitContainer3.BorderStyle = BorderStyle.None;
            splitContainer3.SplitterWidth = 1;
            splitContainer3.BackColor = splitContainer1.Panel1.BackColor;
            splitContainer3.IsSplitterFixed = true;             // 사용자가 못 움직이게
            splitContainer3.TabStop = false;

        }

        private void FixTitleContainerOverlap()
        {
            // 디자이너가 splitContainer3.Panel2.Controls.Add(label3)
            // 코드가 Panel2에 tl(TableLayoutPanel)도 Dock=Fill로 추가 → 충돌
            // label3를 tl 안으로 옮겨 깔끔하게 사용
            var panel = splitContainer3.Panel2;
            TableLayoutPanel tl = null;
            foreach (Control c in panel.Controls)
                if (c is TableLayoutPanel) { tl = (TableLayoutPanel)c; break; }

            if (tl != null && !tl.Controls.Contains(label3))
            {
                panel.Controls.Remove(label3);
                tl.Controls.Add(label3, 0, 0);
                label3.Dock = DockStyle.Fill;
            }
        }

        private void InitButtons()
        {}

        private void SetButtonImage(Button button, Image original, int width, int height,
                            ContentAlignment textAlign = ContentAlignment.MiddleCenter,
                            ContentAlignment imageAlign = ContentAlignment.MiddleLeft)
        {
            if (original == null) return;

            // 리사이즈
            Image resized = new Bitmap(original, new Size(width, height));

            // 버튼에 적용
            button.Image = resized;
            button.TextAlign = textAlign;
            button.ImageAlign = imageAlign;
        }

        private void FitLabelFont(Label lbl, Control container, float min = 9f, float max = 36f, int pad = 8)
        {
            if (string.IsNullOrEmpty(lbl.Text)) return;

            using (var g = container.CreateGraphics())
            {
                var fam = lbl.Font.FontFamily;
                var style = lbl.Font.Style;

                float lo = min, hi = max;
                int w = Math.Max(1, container.ClientSize.Width - pad * 2);
                int h = Math.Max(1, container.ClientSize.Height - pad * 2);

                // 이분 탐색으로 가장 크게 들어가는 글꼴 크기 찾기
                while (hi - lo > 0.5f)
                {
                    float mid = (lo + hi) / 2f;
                    using (var f = new Font(fam, mid, style))
                    {
                        var sz = g.MeasureString(lbl.Text, f, w);
                        if (sz.Width <= w && sz.Height <= h) lo = mid; else hi = mid;
                    }
                }
                lbl.Font = new Font(fam, lo, style);
            }
        }


        private void DgvMismatch_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            var grid = sender as DataGridView;
            if (grid == null) return;

            grid.DataBindingComplete -= DgvMismatch_DataBindingComplete;

            var dt = grid.DataSource as DataTable;
            if (dt == null) return;

            if (string.Equals(dt.TableName, "ALLPASS", StringComparison.Ordinal))
                GridStyles.ApplyAllPassLayout(grid, 48f);
            else
                GridStyles.ApplyMismatchLayout(grid);

            grid.DataBindingComplete += DgvMismatch_DataBindingComplete;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            try
            {
                string imgPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "img", "Hana-Electronics_logo.png");
                if (!File.Exists(imgPath))
                {
                    MessageBox.Show($"이미지를 찾을 수 없습니다.\n{imgPath}");
                    return;
                }

                using (var fs = new FileStream(imgPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var src = Image.FromStream(fs))
                {
                    var bmp = new Bitmap(src);
                    pictureBox1.SizeMode = PictureBoxSizeMode.Zoom;
                    pictureBox1.Image = bmp;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("이미지 로드 오류: " + ex.Message);
            }
        }

        private void btnOpenOriginal_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xlsm;*.xls", Title = "Select File" })
            {
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    _originalPath = ofd.FileName;
                    textPathOriginal.Text = _originalPath;
                }
            }
        }

        private void btnOpenSAP_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xlsm;*.xls", Title = "Select File" })
            {
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    _sapPath = ofd.FileName;
                    textPathSAP.Text = _sapPath;
                }
            }
        }

        private void btnOpenMES_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xlsm;*.xls", Title = "Select File" })
            {
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    _mesPath = ofd.FileName;
                    textPathMES.Text = _mesPath;
                }
            }
        }

        private void btnOpenMachine_Click(object sender, EventArgs e)
        {
            using (var ofd = new OpenFileDialog { Filter = "Excel Files|*.xlsx;*.xlsm;*.xls", Title = "Select File" })
            {
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    _machinePath = ofd.FileName;
                    textPathMachine.Text = _machinePath;
                }
            }
        }

        private void BtnCompare_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_originalPath))
            {
                MessageBox.Show(this, "No Original BOM file selected.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(_sapPath))
            {
                MessageBox.Show(this, "No SAP BOM file selected.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(_mesPath))
            {
                MessageBox.Show(this, "No MES BOM file selected.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrWhiteSpace(_machinePath))
            {
                MessageBox.Show(this, "No SMT BOM file selected.", "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            using (var progressForm = new ProgressForm())
            {
                progressForm.ProgressBar.Style = ProgressBarStyle.Continuous;
                progressForm.ProgressBar.Minimum = 0;
                progressForm.ProgressBar.Value = 0;
                progressForm.StatusLabel.Text = "Preparing ...";

                GridUtils.ClearGrid(dgvOriginal);
                GridUtils.ClearGrid(dgvSap);
                GridUtils.ClearGrid(dgvMes);
                GridUtils.ClearGrid(dgvSmt);
                GridUtils.ClearGrid(dgvMismatch);

                System.IProgress<ProgressInfo> progress =
                    new System.Progress<ProgressInfo>(info =>
                    {
                        progressForm.StatusLabel.Text = info.Message;
                        if (info.Total > 0)
                        {
                            if (progressForm.ProgressBar.Maximum != info.Total)
                                progressForm.ProgressBar.Maximum = info.Total;
                            progressForm.ProgressBar.Value = Math.Min(info.Current, info.Total);
                        }
                    });

                CompareResult compare = null;

                progressForm.Shown += async (s, ea) =>
                {
                    Cursor = Cursors.WaitCursor;
                    try
                    {
                        progress.Report(new ProgressInfo { Message = "Loading files...", Current = 0, Total = 3 });

                        DataTable original = null, sap = null, mes = null, smt = null;

                        progress.Report(new ProgressInfo { Message = "Reading Original BOM file...", Current = 0, Total = 3 });
                        progress.Report(new ProgressInfo { Message = "Reading SAP BOM file...", Current = 1, Total = 3 });
                        progress.Report(new ProgressInfo { Message = "Reading MES BOM file...", Current = 1, Total = 3 });
                        progress.Report(new ProgressInfo { Message = "Reading SMT BOM file...", Current = 1, Total = 3 });

                        await Task.Run(() =>
                        {
                            original = ExcelOriginalBomService.LoadAndFlatten(_originalPath, "Original BOM");
                            sap = ExcelSAPBomService.LoadAndFlatten(_sapPath, "SAP BOM");
                            mes = ExcelMESBomService.LoadAndFlatten(_mesPath, "MES BOM");
                            smt = ExcelSMTBomService.LoadAndFlatten(_machinePath, "SMT BOM");
                        });

                        dgvOriginal.DataSource = original;
                        dgvSap.DataSource = sap;
                        dgvMes.DataSource = mes;
                        dgvSmt.DataSource = smt;

                        // 바인딩 후 한 틱 뒤에 컬럼 폭을 전체 폭으로
                        BeginInvoke(new Action(() =>
                        {
                            GridUtils.FitColumnsToGrid(dgvOriginal, new Dictionary<string, float>{});
                            GridUtils.FitColumnsToGrid(dgvSap, new Dictionary<string, float>{});
                            GridUtils.FitColumnsToGrid(dgvMes, new Dictionary<string, float>{});
                            GridUtils.FitColumnsToGrid(dgvSmt, new Dictionary<string, float>{});
                            GridUtils.FitColumnsToGrid(dgvMismatch, new Dictionary<string, float>{});
                        }));

                        progress.Report(new ProgressInfo { Message = "Comparing ...", Current = 3, Total = 3 });

                        compare = CompareService.BuildMismatchOrAllPass(original, sap, mes, smt);
                        dgvMismatch.DataSource = compare.ResultTable;

                        // 완료
                        progressForm.StatusLabel.Text = "Completion";
                        if (progressForm.ProgressBar.Maximum > 0)
                            progressForm.ProgressBar.Value = progressForm.ProgressBar.Maximum;

                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(this, "An error occurred.\r\n" + ex.Message,
                            "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    finally
                    {
                        Cursor = Cursors.Default;
                        progressForm.Close();
                    }
                };

                progressForm.ShowDialog(this);

                if (tabControl1.TabPages.Count > 0)
                    tabControl1.SelectedIndex = tabControl1.TabPages.Count - 1;   // 마지막 탭으로 이동

                // 선택: 결과 그리드에 포커스 주기
                dgvMismatch.Focus();

                if (compare != null)
                {
                    MessageBox.Show(
                        this,
                        string.Format("PASS : {0} / FAIL : {1}", compare.PassCount, compare.FailCount),
                        "Comparison Summary",
                        MessageBoxButtons.OK,
                        compare.FailCount == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning
                    );
                }
            }
        }

        private void BtnReset_Click(object sender, EventArgs e)
        {
            UiReset.ResetAll(this);
        }

        private void textBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;

            }
        }
    }
}
public interface IResetView
{
    TextBox TxtPathOriginal { get; }
    TextBox TxtPathSAP { get; }
    TextBox TxtPathMES { get; }
    TextBox TxtPathMachine { get; }
    DataGridView DgvOriginal { get; }
    DataGridView DgvSap { get; }
    DataGridView DgvMes { get; }
    DataGridView DgvSmt { get; }
    DataGridView DgvMismatch { get; }
    void ClearPaths();
}


