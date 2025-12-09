using System;
using System.Collections.Generic;
using System.Data;
using System.Windows.Forms;

namespace BOMCrossCheck.UI
{
    public static class GridUtils
    {
        public static void FitColumnsToGrid(DataGridView gv, Dictionary<string, float> weights)
        {
            if (gv == null || gv.Columns == null || gv.Columns.Count == 0) return;

            gv.SuspendLayout();
            gv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

            foreach (DataGridViewColumn c in gv.Columns)
            {
                c.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                c.MinimumWidth = 40;

                float w = 1f;
                if (weights != null)
                {
                    foreach (var kv in weights)
                    {
                        if (string.Equals(c.Name, kv.Key, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(c.HeaderText, kv.Key, StringComparison.OrdinalIgnoreCase))
                        {
                            w = kv.Value; break;
                        }
                    }
                }
                c.FillWeight = w;
            }
            gv.ResumeLayout();
        }

        public static void ClearGrid(DataGridView gv)
        {
            if (gv == null) return;

            var bs = gv.DataSource as BindingSource;
            if (bs != null)
            {
                var dt = bs.DataSource as DataTable;
                if (dt != null) dt.Rows.Clear();
                else bs.DataSource = null;
                return;
            }

            var tbl = gv.DataSource as DataTable;
            if (tbl != null)
            {
                tbl.Rows.Clear();
                return;
            }

            gv.Rows.Clear();
        }
    }
}
