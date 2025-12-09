using System;
using System.Windows.Forms;

namespace BOMCrossCheck
{
    public partial class ProgressForm : Form
    {
        //public ProgressBar ProgressBar => progressBar1;
        //public Label StatusLabel => lblStatus;

        public Label StatusLabel { get; private set; }
        public ProgressBar ProgressBar { get; private set; }

        public ProgressForm()
        {
            InitializeComponent();

            // 타이틀바 제거 + 경계선 제거
            this.FormBorderStyle = FormBorderStyle.None;
            this.ControlBox = false;
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.CenterParent;

            // 투명한 느낌을 위해 배경 색과 여백 지정
            this.BackColor = System.Drawing.Color.White;
            this.Opacity = 0.9; // 살짝 반투명 (0~1)

            this.Width = 400;
            this.Height = 120;

            // 진행 상태 레이블
            StatusLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 40,
                TextAlign = System.Drawing.ContentAlignment.MiddleCenter,
                Font = new System.Drawing.Font("Segoe UI", 12F, System.Drawing.FontStyle.Regular),
                Text = "Processing..."
            };

            // 프로그래스바
            ProgressBar = new ProgressBar
            {
                Dock = DockStyle.Bottom,
                Height = 25,
                Style = ProgressBarStyle.Continuous
            };

            this.Controls.Add(StatusLabel);
            this.Controls.Add(ProgressBar);
        }

    }
}

