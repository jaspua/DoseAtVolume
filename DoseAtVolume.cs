// DoseAtVolume.cs  (multi-structure, multi-volume)
// Eclipse v15 ESAPI binary plugin (read-only). Runs from the External Beam Planning workspace.
// Tick one or more structures, type one or more volumes in cc (e.g. 0.03, 0.035, 1, 2)
// and get a table of D(x cc) in cGy from the cumulative DVH. The table can be pasted into Excel.
// Written C# 5 compatible (no string interpolation, no ?. operator).
//
// Build: Class Library, .NET Framework 4.5 (x64)
// References: VMS.TPS.Common.Model.API.dll, VMS.TPS.Common.Model.Types.dll (from the Eclipse folder),
//             PresentationCore, PresentationFramework, WindowsBase, System.Xaml

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using VMS.TPS.Common.Model.API;
using VMS.TPS.Common.Model.Types;

[assembly: ESAPIScript(IsWriteable = false)]

namespace VMS.TPS
{
    public class Script
    {
        public Script() { }

        public void Execute(ScriptContext context, Window window)
        {
            if (context.Patient == null)
            {
                MessageBox.Show("Open a patient first.", "Dose at volume");
                return;
            }

            // Plan-bound entry point: use the open plan, fall back to a plan sum in scope
            PlanningItem item = context.PlanSetup;
            bool isPlanSum = false;
            if (item == null && context.PlanSumsInScope != null)
            {
                item = context.PlanSumsInScope.FirstOrDefault();
                isPlanSum = item != null;
            }
            if (item == null)
            {
                MessageBox.Show("Open a plan (or plan sum) first.", "Dose at volume");
                return;
            }
            if (item.StructureSet == null)
            {
                MessageBox.Show("The plan has no structure set.", "Dose at volume");
                return;
            }
            if (item.Dose == null)
            {
                MessageBox.Show("The plan has no calculated dose.", "Dose at volume");
                return;
            }

            // Non-empty structures, sorted by Id
            Dictionary<string, Structure> lookup = new Dictionary<string, Structure>();
            List<string> allIds = new List<string>();
            foreach (Structure st in item.StructureSet.Structures.OrderBy(x => x.Id))
            {
                if (!st.IsEmpty && !lookup.ContainsKey(st.Id))
                {
                    lookup.Add(st.Id, st);
                    allIds.Add(st.Id);
                }
            }
            if (allIds.Count == 0)
            {
                MessageBox.Show("No non-empty structures found.", "Dose at volume");
                return;
            }

            HashSet<string> selected = new HashSet<string>();
            string[] lastHeaders = null;
            List<string[]> lastRows = new List<string[]>();

            // ---------- GUI ----------
            window.Title = "Dose at volume (Dcc) - multi structure / multi volume";
            window.Width = 760;
            window.Height = 580;
            window.MinWidth = 620;
            window.MinHeight = 420;

            Grid main = new Grid { Margin = new Thickness(14) };
            main.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(210) });
            main.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(14) });
            main.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            main.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            main.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });

            TextBlock header = new TextBlock
            {
                Text = "Plan: " + item.Id + (isPlanSum ? " (plan sum)" : "") +
                       "   |   Structure set: " + item.StructureSet.Id,
                Foreground = Brushes.DimGray,
                Margin = new Thickness(0, 0, 0, 10)
            };
            Grid.SetRow(header, 0);
            Grid.SetColumnSpan(header, 3);
            main.Children.Add(header);

            // ----- Left: structure picker -----
            Grid left = new Grid();
            left.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            left.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            left.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            left.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            left.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

            TextBlock structLabel = new TextBlock { Text = "Structures", Margin = new Thickness(0, 0, 0, 3) };
            TextBox filterBox = new TextBox { Padding = new Thickness(3), Margin = new Thickness(0, 0, 0, 4), ToolTip = "Type to filter the list" };
            ListBox listBox = new ListBox();
            StackPanel selBtns = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(0, 6, 0, 0) };
            Button selAllBtn = new Button { Content = "Select shown", Padding = new Thickness(8, 2, 8, 2), Margin = new Thickness(0, 0, 6, 0) };
            Button clearBtn = new Button { Content = "Clear", Padding = new Thickness(8, 2, 8, 2) };
            selBtns.Children.Add(selAllBtn);
            selBtns.Children.Add(clearBtn);
            TextBlock countText = new TextBlock { Text = "0 selected", Foreground = Brushes.DimGray, Margin = new Thickness(0, 4, 0, 0) };

            Grid.SetRow(structLabel, 0);
            Grid.SetRow(filterBox, 1);
            Grid.SetRow(listBox, 2);
            Grid.SetRow(selBtns, 3);
            Grid.SetRow(countText, 4);
            left.Children.Add(structLabel);
            left.Children.Add(filterBox);
            left.Children.Add(listBox);
            left.Children.Add(selBtns);
            left.Children.Add(countText);
            Grid.SetRow(left, 1);
            Grid.SetColumn(left, 0);
            main.Children.Add(left);

            // ----- Right: volumes + results -----
            Grid right = new Grid();
            right.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            right.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            right.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            right.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            right.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

            TextBlock volLabel = new TextBlock
            {
                Text = "Volumes (cc) - separate with commas or spaces, use '.' for decimals",
                Margin = new Thickness(0, 0, 0, 3)
            };
            Grid volRow = new Grid { Margin = new Thickness(0, 0, 0, 10) };
            volRow.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            volRow.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            TextBox volBox = new TextBox { Text = "0.03, 0.035, 1, 2", Padding = new Thickness(3) };
            Button calcBtn = new Button
            {
                Content = "Calculate",
                Padding = new Thickness(14, 3, 14, 3),
                Margin = new Thickness(8, 0, 0, 0),
                IsDefault = true
            };
            Grid.SetColumn(volBox, 0);
            Grid.SetColumn(calcBtn, 1);
            volRow.Children.Add(volBox);
            volRow.Children.Add(calcBtn);

            DataGrid grid = new DataGrid
            {
                AutoGenerateColumns = false,
                IsReadOnly = true,
                CanUserAddRows = false,
                CanUserDeleteRows = false,
                HeadersVisibility = DataGridHeadersVisibility.Column,
                SelectionUnit = DataGridSelectionUnit.FullRow
            };
            TextBlock status = new TextBlock
            {
                Text = "Tick structures, enter volumes, then Calculate.",
                Foreground = Brushes.DimGray,
                Margin = new Thickness(0, 6, 0, 0),
                TextWrapping = TextWrapping.Wrap
            };
            StackPanel btnRow = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(0, 10, 0, 0)
            };
            Button copyBtn = new Button { Content = "Copy table", Padding = new Thickness(12, 3, 12, 3), Margin = new Thickness(0, 0, 8, 0) };
            Button closeBtn = new Button { Content = "Close", Padding = new Thickness(12, 3, 12, 3), IsCancel = true };
            btnRow.Children.Add(copyBtn);
            btnRow.Children.Add(closeBtn);

            Grid.SetRow(volLabel, 0);
            Grid.SetRow(volRow, 1);
            Grid.SetRow(grid, 2);
            Grid.SetRow(status, 3);
            Grid.SetRow(btnRow, 4);
            right.Children.Add(volLabel);
            right.Children.Add(volRow);
            right.Children.Add(grid);
            right.Children.Add(status);
            right.Children.Add(btnRow);
            Grid.SetRow(right, 1);
            Grid.SetColumn(right, 2);
            main.Children.Add(right);

            window.Content = main;

            // ---------- Structure list logic ----------
            Action updateCount = delegate { countText.Text = selected.Count + " selected"; };

            Action refill = delegate
            {
                listBox.Items.Clear();
                string f = filterBox.Text.Trim();
                foreach (string id in allIds)
                {
                    if (f.Length > 0 && id.IndexOf(f, StringComparison.OrdinalIgnoreCase) < 0) continue;
                    string idLocal = id;
                    CheckBox cb = new CheckBox
                    {
                        Content = id,
                        IsChecked = selected.Contains(id),
                        Margin = new Thickness(2)
                    };
                    cb.Checked += delegate { selected.Add(idLocal); updateCount(); };
                    cb.Unchecked += delegate { selected.Remove(idLocal); updateCount(); };
                    listBox.Items.Add(cb);
                }
            };
            refill();

            filterBox.TextChanged += delegate { refill(); };
            selAllBtn.Click += delegate
            {
                foreach (object o in listBox.Items)
                {
                    CheckBox cb = o as CheckBox;
                    if (cb != null) cb.IsChecked = true;
                }
            };
            clearBtn.Click += delegate
            {
                selected.Clear();
                refill();
                updateCount();
            };

            // ---------- Calculation ----------
            Action calculate = delegate
            {
                // Parse volumes
                List<double> vols = new List<double>();
                string[] tokens = volBox.Text.Split(new char[] { ',', ';', ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string tok in tokens)
                {
                    double v;
                    if (!double.TryParse(tok, NumberStyles.Float, CultureInfo.InvariantCulture, out v) || v <= 0.0)
                    {
                        status.Text = "Invalid volume '" + tok + "'. Use positive numbers in cc with '.' as the decimal point.";
                        return;
                    }
                    if (!vols.Contains(v)) vols.Add(v);
                }
                if (vols.Count == 0)
                {
                    status.Text = "Enter at least one volume in cc, e.g. 0.035.";
                    return;
                }
                List<string> ids = allIds.Where(x => selected.Contains(x)).ToList();
                if (ids.Count == 0)
                {
                    status.Text = "Tick at least one structure.";
                    return;
                }

                // Headers
                List<string> headers = new List<string>();
                headers.Add("Structure");
                headers.Add("Volume (cc)");
                headers.Add("Dmax (cGy)");
                foreach (double v in vols)
                    headers.Add("D" + v.ToString("0.####", CultureInfo.InvariantCulture) + "cc (cGy)");

                List<string[]> rows = new List<string[]>();
                int problems = 0;

                Mouse.OverrideCursor = Cursors.Wait;
                try
                {
                    foreach (string id in ids)
                    {
                        string[] row = new string[headers.Count];
                        row[0] = id;

                        DVHData dvh = null;
                        string err = null;
                        try
                        {
                            // One cumulative DVH per structure (absolute dose, volume in cc), reused for all volumes
                            dvh = item.GetDVHCumulativeData(lookup[id], DoseValuePresentation.Absolute,
                                                            VolumePresentation.AbsoluteCm3, 0.001);
                        }
                        catch (Exception ex)
                        {
                            err = "error";
                            dvh = null;
                            status.Text = "DVH failed for " + id + ": " + ex.Message;
                        }

                        if (dvh == null || dvh.CurveData == null || dvh.CurveData.Length < 2)
                        {
                            if (err == null) err = "no DVH";
                            row[1] = "-";
                            row[2] = "-";
                            for (int k = 0; k < vols.Count; k++) row[3 + k] = err;
                            problems++;
                            rows.Add(row);
                            continue;
                        }

                        DoseValue.DoseUnit unit = dvh.MaxDose.Unit;
                        if (unit != DoseValue.DoseUnit.Gy && unit != DoseValue.DoseUnit.cGy)
                        {
                            row[1] = "-";
                            row[2] = "-";
                            for (int k = 0; k < vols.Count; k++) row[3 + k] = "unit?";
                            problems++;
                            rows.Add(row);
                            continue;
                        }
                        double toCGy = (unit == DoseValue.DoseUnit.cGy) ? 1.0 : 100.0;

                        row[1] = dvh.Volume.ToString("F2", CultureInfo.InvariantCulture);
                        row[2] = (dvh.MaxDose.Dose * toCGy).ToString("F1", CultureInfo.InvariantCulture);

                        for (int k = 0; k < vols.Count; k++)
                        {
                            double v = vols[k];
                            if (v > dvh.Volume)
                            {
                                row[3 + k] = "n/a (> vol)";
                                continue;
                            }
                            double d;
                            if (TryGetDoseAtVolume(dvh, v, out d))
                                row[3 + k] = (d * toCGy).ToString("F1", CultureInfo.InvariantCulture);
                            else
                                row[3 + k] = "n/a";
                        }
                        rows.Add(row);
                    }
                }
                finally
                {
                    Mouse.OverrideCursor = null;
                }

                // Rebuild the grid columns: values are read by index from each string[] row
                grid.Columns.Clear();
                for (int c = 0; c < headers.Count; c++)
                {
                    grid.Columns.Add(new DataGridTextColumn
                    {
                        Header = headers[c],
                        Binding = new Binding("[" + c + "]"),
                        Width = new DataGridLength(1, DataGridLengthUnitType.Auto)
                    });
                }
                grid.ItemsSource = rows;

                lastHeaders = headers.ToArray();
                lastRows = rows;

                status.Text = ids.Count + " structure(s) x " + vols.Count + " volume(s)" +
                              (problems > 0 ? "  |  " + problems + " structure(s) had no usable DVH." : ".") +
                              "  Doses interpolated from the cumulative DVH (0.001 Gy bins).";
            };

            calcBtn.Click += delegate { calculate(); };
            volBox.KeyDown += delegate(object sender, KeyEventArgs e)
            {
                if (e.Key == Key.Enter) calculate();
            };
            copyBtn.Click += delegate
            {
                if (lastHeaders == null || lastRows.Count == 0)
                {
                    status.Text = "Nothing to copy yet - run Calculate first.";
                    return;
                }
                StringBuilder sb = new StringBuilder();
                sb.AppendLine(string.Join("\t", lastHeaders));
                foreach (string[] r in lastRows) sb.AppendLine(string.Join("\t", r));
                Clipboard.SetText(sb.ToString());
                status.Text = "Table copied - paste it into Excel.";
            };
            closeBtn.Click += delegate { window.Close(); };

            filterBox.Focus();
        }

        // Cumulative DVH: volume falls as dose rises. Find the dose where the curve crosses volCc
        // and linearly interpolate between the two bracketing DVH points.
        // Returned dose is in the DVH's own unit (Gy or cGy); the caller converts to cGy for display.
        private static bool TryGetDoseAtVolume(DVHData dvh, double volCc, out double dose)
        {
            dose = double.NaN;
            DVHPoint[] c = dvh.CurveData;
            if (c == null || c.Length < 2) return false;

            // Requested volume covers the whole structure -> minimum dose (first DVH point)
            if (volCc >= c[0].Volume)
            {
                dose = c[0].DoseValue.Dose;
                return true;
            }

            for (int i = 1; i < c.Length; i++)
            {
                if (c[i].Volume <= volCc)
                {
                    double v0 = c[i - 1].Volume, v1 = c[i].Volume;
                    double d0 = c[i - 1].DoseValue.Dose, d1 = c[i].DoseValue.Dose;
                    dose = (Math.Abs(v0 - v1) < 1e-12)
                        ? d1
                        : d0 + (v0 - volCc) / (v0 - v1) * (d1 - d0);
                    return true;
                }
            }

            // Curve never drops below volCc (volume is smaller than the DVH resolution at Dmax)
            dose = c[c.Length - 1].DoseValue.Dose;
            return true;
        }
    }
}
