// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

namespace OfficeOpenXml.Wordprocessing
{
    public partial class Table
    {
        /// <summary>
        /// Gets or sets the TableProperties.
        /// </summary>
        public TableProperties? TableProperties
        {
            get => GetElement(TableProperties.ElementType) as TableProperties;
            set => SetElement(value, TableProperties.ElementType);
        }

        /// <summary>
        /// Gets or sets the TableGrid.
        /// </summary>
        public TableGrid? TableGrid
        {
            get => GetElement(TableGrid.ElementType) as TableGrid;
            set => SetElement(value, TableGrid.ElementType);
        }

        /// <summary>
        /// Gets the collection of TableRow elements.
        /// </summary>
        public IEnumerable<TableRow> TableRows => Elements<TableRow>()?.OfType<TableRow>() ?? [];
    }
}
