Welcome to the JsonToExcel wiki!


     public static byte[] ExportToExcelWithTabs(ProjectModel model)
        {
            using (ExcelPackage pck = new ExcelPackage())
            {

                StringBuilder columnNames = new StringBuilder();
                Dictionary<string, StringBuilder> sheets = new Dictionary<string, StringBuilder>();
                sheets.Add("Basic Information", new StringBuilder());
                GetAllPropertiesWithTabs(model.Data, sheets, "Basic Information", true);

                CreateSheetWithHeader(sheets, pck);

                sheets.Clear();
                sheets.Add("Basic Information", new StringBuilder());
                GetAllPropertiesWithTabs(model.Data, sheets, "Basic Information", false);

                UpdateSheetValues(sheets, pck, model);
                return pck.GetAsByteArray();
            }
        }

        public static void UpdateSheetValues(Dictionary<string, StringBuilder> sheets, ExcelPackage pck, ProjectModel model)
        {
            foreach (var ws in pck.Workbook.Worksheets)
            {
                int columnNo = 1;
                int rowNo = 2;
                if (ws.Name == "Basic Information")
                {
                    ws.Cells[1, 1].Value = "Project Name";
                    CellStyle(ws.Cells[1, 1]);
                    ws.Cells[1, 2].Value = model.ProjectName;
                    ws.Cells[2, 1].Value = "Created By";
                    CellStyle(ws.Cells[2, 1]);
                    ws.Cells[2, 2].Value = "User Name";
                    ws.Cells[3, 1].Value = "Created Date";
                    CellStyle(ws.Cells[3, 1]);

                    ws.Cells[3, 2].Value = Convert.ToDateTime(model.Created_Date).ToShortDateString();
                    rowNo = 6;
                }

                var columnValuesArray = sheets[ws.Name].ToString().Split(',');
                foreach (var columnValue in columnValuesArray)
                {
                    ws.Cells[rowNo, columnNo++].Value = columnValue.Replace(']', ' ').Replace("[", String.Empty);
                }
                ws.Cells[ws.Dimension.Address].AutoFitColumns();
            }
        }

        public static void CreateSheetWithHeader(Dictionary<string, StringBuilder> sheets, ExcelPackage pck)
        {
            foreach (var sheet in sheets)
            {
                var ws = pck.Workbook.Worksheets.Add(sheet.Key);
                var columnNamesArray = sheet.Value.ToString().Split(",");
                int columnNo = 1;
                int rowNo = 1;
                if (sheet.Key == "Basic Information")
                    rowNo = 5;
                foreach (var columnName in columnNamesArray)
                {
                    var cell = ws.Cells[rowNo, columnNo++];
                    cell.Value = FirstLetterToUpperCase(columnName);
                    CellStyle(cell);
                    cell.Style.Border.BorderAround(ExcelBorderStyle.Thin);
                }
                ws.Cells[ws.Dimension.Address].AutoFitColumns();
            }
        }

        public static void CellStyle(ExcelRange cell)
        {
            cell.Style.Font.Bold = true;
            cell.Style.Fill.PatternType = ExcelFillStyle.Solid;
            cell.Style.Fill.BackgroundColor.SetColor(Color.Yellow);
            cell.Style.Border.BorderAround(ExcelBorderStyle.Thin);
        }

        public static void GetAllPropertyValues(string jsonData, StringBuilder columnValues)
        {

            JObject json = JObject.Parse(jsonData);

            foreach (JProperty property in json.Properties())
            {
                //ws.Cells[1, columnNo++].Value = property.Name;

                if (property.HasValues && property.Value.HasValues && IsValidJson(property.First.ToString()))
                {

                    GetAllPropertyValues(property.First.ToString(), columnValues);
                }
                else
                    columnValues.Append(property.Value + ",");

            }

        }


        public static void GetAllProperties(string jsonData, StringBuilder colmunNames)
        {

            JObject json = JObject.Parse(jsonData);

            foreach (JProperty property in json.Properties())
            {
                //ws.Cells[1, columnNo++].Value = property.Name;

                if (property.HasValues && property.Value.HasValues && IsValidJson(property.First.ToString()))
                {

                    GetAllProperties(property.First.ToString(), colmunNames);
                }
                else
                    colmunNames.Append(property.Name + ",");

            }

        }

        public static void GetAllPropertiesWithTabs(string jsonData, Dictionary<string, StringBuilder> sheet, string tabName, bool IsColumn)
        {

            JObject json = JObject.Parse(jsonData);

            foreach (JProperty property in json.Properties())
            {
                //ws.Cells[1, columnNo++].Value = property.Name;

                if (property.HasValues && property.Value.HasValues && IsValidJson(property.First.ToString()))
                {
                    string sheetName = FirstLetterToUpperCase(property.Name);
                    sheet.Add(sheetName, new StringBuilder());

                    GetAllPropertiesWithTabs(property.First.ToString(), sheet, sheetName, IsColumn); ;
                }
                else
                {
                    if (IsColumn)
                        sheet[tabName].Append(property.Name + ",");
                    else
                        sheet[tabName].Append(property.Value + ",");
                }
                //sheet[tabName].v.Append(property.Name + ",");

            }

        }

        private static bool IsValidJson(string data)
        {
            try
            {
                JObject validObject = JObject.Parse(data);
                return true;
            }
            catch
            {
                return false;
            }
        }
