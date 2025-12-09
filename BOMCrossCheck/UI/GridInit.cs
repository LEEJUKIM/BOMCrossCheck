using System.Windows.Forms;
using System;
using System.Reflection;

namespace BOMCrossCheck.UI
{
    public static class GridInit
    {
        public static void Apply(DataGridView dgv)
        {
            dgv.SuspendLayout();

            // 편집 금지(확실하게)
            dgv.ReadOnly = true;
            dgv.EditMode = DataGridViewEditMode.EditProgrammatically;
            dgv.AllowUserToAddRows = false;
            dgv.AllowUserToDeleteRows = false;

            // 표시 기본
            dgv.RowHeadersVisible = false;
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgv.MultiSelect = false;

            // 자동 크기 초기값(나중에 DataBindingComplete에서 모드별로 설정)
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;

            dgv.EnableHeadersVisualStyles = false;
            dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;

            // 깜빡임 줄이기 (DoubleBuffered)
            try
            {
                var pi = typeof(DataGridView).GetProperty("DoubleBuffered",
                    BindingFlags.Instance | BindingFlags.NonPublic);
                if (pi != null) pi.SetValue(dgv, true, null);
            }
            catch { }

            dgv.ResumeLayout();
        }
    }
}
