using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;

namespace BOMCrossCheck.UI
{
    public static class GridStyles
    {
        // ALL PASS 레이아웃
        public static void ApplyAllPassLayout(DataGridView dgv, float fontSize = 48f)
        {
            if (dgv == null || dgv.Columns.Count == 0 || dgv.Rows.Count == 0) return;

            dgv.ColumnHeadersVisible = false;
            dgv.RowHeadersVisible = false;
            dgv.ReadOnly = true;
            dgv.AllowUserToAddRows = false;

            dgv.DefaultCellStyle.SelectionBackColor = dgv.DefaultCellStyle.BackColor;
            dgv.DefaultCellStyle.SelectionForeColor = dgv.DefaultCellStyle.ForeColor;
            dgv.ClearSelection();
            dgv.CurrentCell = null;

            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCellsExceptHeaders;

            var bigFont = new Font(dgv.Font.FontFamily, fontSize, FontStyle.Bold);

            var col = dgv.Columns[0];
            col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            col.DefaultCellStyle.Font = bigFont;

            dgv.AutoResizeRows(DataGridViewAutoSizeRowsMode.AllCellsExceptHeaders);

            string text = Convert.ToString(dgv.Rows[0].Cells[0].Value) ?? "ALL PASS";
            var sz = TextRenderer.MeasureText(text, bigFont);
            int desired = sz.Height + 16;
            if (dgv.Rows[0].Height < desired) dgv.Rows[0].Height = desired;

            dgv.Invalidate();
        }

        // 일반 불일치 표 레이아웃
        public static void ApplyMismatchLayout(DataGridView dgv)
        {
            if (dgv == null || dgv.Columns.Count == 0) return;

            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None; // 고정 높이
            GridUtils.FitColumnsToGrid(dgv, null); // 균등 Fill 기본
        }
    }
}
