using System;
using System.Windows.Forms;
using System.Data;

namespace BOMCrossCheck.UI
{
    public static class UiReset
    {
        public static void ResetAll(IResetView view)
        {
            if (view == null) return;

            view.ClearPaths();

            view.TxtPathOriginal.Clear();
            view.TxtPathSAP.Clear();
            view.TxtPathMES.Clear();
            view.TxtPathMachine.Clear();

            GridUtils.ClearGrid(view.DgvOriginal);
            GridUtils.ClearGrid(view.DgvSap);
            GridUtils.ClearGrid(view.DgvMes);
            GridUtils.ClearGrid(view.DgvSmt);
            GridUtils.ClearGrid(view.DgvMismatch);

            view.DgvOriginal.DataSource = null;
            view.DgvSap.DataSource = null;
            view.DgvMes.DataSource = null;
            view.DgvMismatch.DataSource = null;
            view.DgvMismatch.DataSource = null;

            view.DgvOriginal.ClearSelection(); view.DgvOriginal.CurrentCell = null;
            view.DgvSap.ClearSelection(); view.DgvSap.CurrentCell = null;
            view.DgvMes.ClearSelection(); view.DgvMes.CurrentCell = null;
            view.DgvSmt.ClearSelection(); view.DgvSmt.CurrentCell = null;

            view.DgvMismatch.ClearSelection(); view.DgvMismatch.CurrentCell = null;
        }
    }
}
