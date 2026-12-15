using System;
using System.Collections.Generic;

namespace DependencyExplorerDesktop
{
    public enum ExploreMode
    {
        Precedents,
        Dependents
    }

    public sealed class CellSnapshot
    {
        public string Workbook;
        public string Worksheet;
        public string Address;
        public string Formula;
        public string Value;

        public string Location
        {
            get { return Worksheet + "!" + Address; }
        }
    }

    public sealed class ExcelTarget
    {
        public string Worksheet;
        public string Address;
        public string Label;

        public string Location
        {
            get { return Worksheet + "!" + Address; }
        }
    }

    public sealed class ExplorerItem
    {
        public string Element;
        public string Info;
        public string Value;
        public string Location;
        public ExcelTarget Target;
        public bool IsMessage;
    }

    public sealed class ExplorerPayload
    {
        public ExploreMode Mode;
        public CellSnapshot Root;
        public List<ExplorerItem> Items = new List<ExplorerItem>();
    }

    public sealed class FormulaReference
    {
        public string Worksheet;
        public string Address;
        public string Text;
    }
}
