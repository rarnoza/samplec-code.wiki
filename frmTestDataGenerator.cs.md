using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Windows.Forms;                                 
using System.Data.SqlClient;
using System.Globalization;



namespace caps.Forms
{
    public partial class frmTestDataGenerator : Form
    {

        

        #region Private Properties

        int SelectedMatrixListId
        {
            get
            {
                return ((KeyValuePair<int, string>)cmbMatrix.SelectedItem).Key;
            }
        }

        int SelectedMatrixScoring
        {
            get
            {
                return ((KeyValuePair<int, string>)cmbMatrixScoring.SelectedItem).Key;
            }
        }

        int SelectedEngineID
        {
            get
            {
                return ((KeyValuePair<int, string>)cmbEngineID.SelectedItem).Key;
            }
        }

        int SelectedTetsDataEngineID
        {
            get
            {
                return ((KeyValuePair<int, string>)cmbTestDataEngineIDs.SelectedItem).Key;
            }
        }
        int SelectedProductID
        {
            get
            {
                return ((KeyValuePair<int, string>)cmbProduct.SelectedItem).Key;
            }
        }
        
        int SelectedTestDataProductID
        {
            get
            {
                return ((KeyValuePair<int, string>)cmbTestDataProductID.SelectedItem).Key;
            }
        }
        private BindingSource bindingSource1 = new BindingSource();
        private BindingSource bindingSource2 = new BindingSource();
        private BindingSource bindingSource3 = new BindingSource();
        private BindingSource bindingSource4 = new BindingSource();

        private int SelectedProductTermID;
        private int SelectedTemplateID;
        private string SelectedResult;
        private string SelectedFailedMetric;
        private string SelectedProduct;
        private string SelectedProductCode;
        private string SelectedPricingStrategy;

        private bool txtLocked = false;

        int scr1;
        int scr2;
        int scr3 = 0;
        int scr4 = 0;

        #endregion Private Properties

        #region functions

        private bool CheckSSNDup()
        {

            try
            {
                DataSet dbResult = null;
                string sSQL = "select 1 from testdata_generated where testdata_generated_ssn = @ssn and testdata_generated_product_id = @productid";

                if (cmbCampaignType.Text == "DM")
                    sSQL = sSQL + " union all select 1 from finder_files where dmauthcode = 'D" + txtSSN.Text + "00'";

                using (SqlCommand cmd = new SqlCommand(sSQL))
                {
                    cmd.Parameters.Add("@ssn", SqlDbType.Int);
                    cmd.Parameters.Add("@productid", SqlDbType.Int);

                    cmd.Parameters["@ssn"].Value = Int32.Parse(txtSSN.Text);
                    cmd.Parameters["@productid"].Value = SelectedProductID;
                    dbResult = clsDatabase.execDataSet("frmTestDataGenerator:CheckSSNDup", cmd);

                    if (clsDatabase.IsValidDataset(dbResult))
                        return true;
                    else
                        return false;
                }
            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }

            return false;
        }

        private void FillcmbTestDataEngineIDs()
        {
            cmbTestDataEngineIDs.Items.Clear();
            cmbTestDataEngineIDs.DisplayMember = "Value";
            cmbTestDataEngineIDs.ValueMember = "Key";

            try
            {
                DataSet dbResult = null;
                string sSQL = "Select * from dbo.engine where engine_is_archive = 0 and engine_id in (select distinct testdata_template_engineid from testdata_template)";

                using (SqlCommand cmd = new SqlCommand(sSQL))
                {
                    dbResult = clsDatabase.execDataSet("frmTestDataGenerator:fillcmbTestDataEngineIDs", cmd);

                    if (clsDatabase.IsValidDataset(dbResult))
                    {
                        for (int i = 0; i < dbResult.Tables[0].Rows.Count; i++)
                        {
                            cmbTestDataEngineIDs.Items.Add(new KeyValuePair<int, string>(int.Parse(dbResult.Tables[0].Rows[i]["engine_id"].ToString()), int.Parse(dbResult.Tables[0].Rows[i]["engine_id"].ToString()) + " - " + dbResult.Tables[0].Rows[i]["engine_description"].ToString()));
                        }
                        cmbTestDataEngineIDs.SelectedIndex = 0;
                    }
                }

            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }


        }
        private void FillcmbEngine()
        {
            cmbEngineID.Items.Clear();
            cmbEngineID.DisplayMember = "Value";
            cmbEngineID.ValueMember = "Key";

            try
            {
                DataSet dbResult = null;
                string sSQL = "Select * from dbo.engine where engine_is_archive = 0";

                using (SqlCommand cmd = new SqlCommand(sSQL))
                {
                    dbResult = clsDatabase.execDataSet("frmTestDataGenerator:FillcmbMatrix", cmd);

                    if (clsDatabase.IsValidDataset(dbResult))
                    {
                        for (int i = 0; i < dbResult.Tables[0].Rows.Count; i++)
                        {
                            cmbEngineID.Items.Add(new KeyValuePair<int, string>(int.Parse(dbResult.Tables[0].Rows[i]["engine_id"].ToString()), int.Parse(dbResult.Tables[0].Rows[i]["engine_id"].ToString()) + " - " + dbResult.Tables[0].Rows[i]["engine_description"].ToString()));
                        }
                    }
                }

                cmbEngineID.SelectedIndex = 0;
            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }


        }

        private void FillcmbProductTestData()
        {
            cmbTestDataProductID.Items.Clear();
            cmbTestDataProductID.DisplayMember = "Value";
            cmbTestDataProductID.ValueMember = "Key";

            try
            {
                DataSet dbResult = null;
                string sSQL = "select * from product, bank where product_bank_id = bank_id and product_isactive = 1 and product_id in (select distinct testdata_generated_product_id from testdata_generated)";

                using (SqlCommand cmd = new SqlCommand(sSQL))
                {
                    dbResult = clsDatabase.execDataSet("frmTestDataGenerator:FillcmbProduct", cmd);

                    if (clsDatabase.IsValidDataset(dbResult))
                    {
                        for (int i = 0; i < dbResult.Tables[0].Rows.Count; i++)
                        {
                            cmbTestDataProductID.Items.Add(new KeyValuePair<int, string>(int.Parse(dbResult.Tables[0].Rows[i]["product_id"].ToString()), "Product ID:  " + int.Parse(dbResult.Tables[0].Rows[i]["product_id"].ToString()) + "          Product Name:   " + dbResult.Tables[0].Rows[i]["product_name"].ToString() + "          Bank Name:   " + dbResult.Tables[0].Rows[i]["bank_name"].ToString()));
                        }
                    }
                }

                cmbTestDataProductID.SelectedIndex = 0;
            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }
        }

        private void FillcmbProduct()
        {
            cmbProduct.Items.Clear();
            cmbProduct.DisplayMember = "Value";
            cmbProduct.ValueMember = "Key";

            try
            {
                DataSet dbResult = null;
                string sSQL = "select * from product, bank where product_bank_id = bank_id and product_isactive = 1";

                using (SqlCommand cmd = new SqlCommand(sSQL))
                {
                    dbResult = clsDatabase.execDataSet("frmTestDataGenerator:FillcmbProduct", cmd);

                    if (clsDatabase.IsValidDataset(dbResult))
                    {
                        for (int i = 0; i < dbResult.Tables[0].Rows.Count; i++)
                        {
                            cmbProduct.Items.Add(new KeyValuePair<int, string>(int.Parse(dbResult.Tables[0].Rows[i]["product_id"].ToString()), "Product ID:  " + int.Parse(dbResult.Tables[0].Rows[i]["product_id"].ToString()) + "          Product Name:   " + dbResult.Tables[0].Rows[i]["product_name"].ToString() + "          Bank Name:   " + dbResult.Tables[0].Rows[i]["bank_name"].ToString()));
                        }
                    }
                }

                cmbProduct.SelectedIndex = 0;

            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }

        }


        private void FillcmbScoreHeader()
        {
            string TU_Node_Header = Global.GetSettingsValue("TU_XML_NODES_FOR_VICTOR_COMPUTATION");
            string[] stringSeparators = new string[] { "," };
            string[] TUNodes;
            TUNodes = TU_Node_Header.Split(stringSeparators, StringSplitOptions.RemoveEmptyEntries);

            cmbScoreHeader.Items.Clear();
            foreach (string str in TUNodes)
            {
                cmbScoreHeader.Items.Add(str);
            }
        }

        private void FillcmbMatrix()
        {
            cmbMatrix.Items.Clear();
            cmbMatrix.DisplayMember = "Value";
            cmbMatrix.ValueMember = "Key";
            cmbMatrixScoring.Items.Clear();
            cmbMatrixScoring.DisplayMember = "Value";
            cmbMatrixScoring.ValueMember = "Key";

            DataSet dbResult = null;
            string sSQL = "Select * from dbo.engine_Matrix_list";

            using (SqlCommand cmd = new SqlCommand(sSQL))
            {
                dbResult = clsDatabase.execDataSet("frmMaintenanceDecisionMatrix:FillcmbMatrix", cmd);

                if (clsDatabase.IsValidDataset(dbResult))
                {
                    for (int i = 0; i < dbResult.Tables[0].Rows.Count; i++)
                    {
                        cmbMatrix.Items.Add(new KeyValuePair<int, string>(int.Parse(dbResult.Tables[0].Rows[i]["engine_matrix_list_id"].ToString()), dbResult.Tables[0].Rows[i]["engine_matrix_list_code"].ToString()));
                        cmbMatrixScoring.Items.Add(new KeyValuePair<int, string>(int.Parse(dbResult.Tables[0].Rows[i]["engine_matrix_list_id"].ToString()), dbResult.Tables[0].Rows[i]["engine_matrix_list_row_score"].ToString() + "//" + dbResult.Tables[0].Rows[i]["engine_matrix_list_column_score"].ToString()));
                    }
                }
            }

            cmbMatrix.SelectedIndex = 0;


        }

        void FillScoreGrid()
        {

            String SQL;

            gridScore.Rows.Clear();
            gridScore.Columns.Clear();
            gridScore.RowHeadersWidth = 200;

            //custom score in the columns

            SQL = "select distinct engine_matrix_custom_score_low, engine_matrix_custom_score_high from " +
                "engine_matrix where engine_matrix_engine_matrix_list_id = @matrixid order by " +
                "engine_matrix_custom_score_low";

            int cols = 0;
            gridScore.RowCount = 1;

            DataSet dbResult = null;

            using (SqlCommand cmd = new SqlCommand(SQL))
            {
                cmd.Parameters.AddWithValue("@matrixid", SelectedMatrixListId);
                dbResult = clsDatabase.execDataSet("frmMaintenanceDecisionMatrix:cmdLoad_Click", cmd);

                if (clsDatabase.IsValidDataset(dbResult))
                {
                    for (int i = 0; i < dbResult.Tables[0].Rows.Count; i++)
                    {
                        gridScore.ColumnCount = cols + 1;
                        gridScore.Columns[cols].HeaderText = dbResult.Tables[0].Rows[i]["engine_matrix_custom_score_low"].ToString() + " - " + dbResult.Tables[0].Rows[i]["engine_matrix_custom_score_high"].ToString();
                        cols++;
                    }
                }
            }

            //vantage score in the rows
            SQL = "select distinct engine_matrix_vantage_score_low, engine_matrix_vantage_score_high from " +
                    "engine_matrix where engine_matrix_engine_matrix_list_id = @matrixid order by " +
                    "engine_matrix_vantage_score_low";



            int rows = 0;

            dbResult = null;

            using (SqlCommand cmd = new SqlCommand(SQL))
            {
                cmd.Parameters.AddWithValue("@matrixid", SelectedMatrixListId);
                dbResult = clsDatabase.execDataSet("frmMaintenanceDecisionMatrix:cmdLoad_Click", cmd);

                if (clsDatabase.IsValidDataset(dbResult))
                {
                    for (int i = 0; i < dbResult.Tables[0].Rows.Count; i++)
                    {
                        gridScore.RowCount = rows + 1;
                        gridScore.Rows[rows].HeaderCell.Value = dbResult.Tables[0].Rows[i]["engine_matrix_vantage_score_low"].ToString() + " - " + dbResult.Tables[0].Rows[i]["engine_matrix_vantage_score_high"].ToString();
                        rows++;
                    }
                }
            }


            SQL = " select engine_matrix_id,engine_matrix_deposit_required, engine_matrix_deposit_payment_type, engine_matrix_require_cvi " +
                "from engine_matrix where engine_matrix_engine_matrix_list_id = @matrixid order by " +
                "engine_matrix_custom_score_low, engine_matrix_vantage_score_low";


            using (SqlCommand cmd = new SqlCommand(SQL))
            {
                cmd.Parameters.AddWithValue("@matrixid", SelectedMatrixListId);
                dbResult = clsDatabase.execDataSet("frmMaintenanceDecisionMatrix:cmdLoad_Click", cmd);

                if (clsDatabase.IsValidDataset(dbResult))
                {
                    DataTableReader rd = dbResult.Tables[0].CreateDataReader();

                    for (int c = 0; c < cols; c++)
                    {
                        for (int r = 0; r < rows; r++)
                        {
                            rd.Read();
                            var engineMatrixInfo = new EngineMatrixInfo(rd);
                            gridScore.Rows[r].Cells[c].Value = engineMatrixInfo;

                            if (!engineMatrixInfo.BackColor.Equals(Color.White))
                                gridScore.Rows[r].Cells[c].Style.BackColor = engineMatrixInfo.BackColor;

                        }
                    }

                }
            }
            gridScore.Refresh();
        }

        #endregion functions



        public frmTestDataGenerator()
        {
            InitializeComponent();
        }






        private void cmdNext_Tab2_Click(object sender, EventArgs e)
        {
            if (SelectedProductTermID == 0)
            {
                MessageBox.Show("Please double click on this Grid Box to Select the Product Term Detail", "Cannot proceed in the next Tab.");
                return;
            }

            if (txtSSN.Text == "" || txtSSN.TextLength < 9)
            {
                MessageBox.Show("Invalid SSN Entry.", "Cannot proceed in the next Tab.");
                return;
            }

            if (cmbCampaignType.Text == "")
            {
                MessageBox.Show("Please select Campaign Type.", "Cannot proceed in the next Tab.");
                return;
            }
            if (CheckSSNDup())
            {
                MessageBox.Show("SSN and Product Combination already exists in the test data.", "Cannot proceed in the next Tab.");
                return;
            }


            tabControl1.TabPages["tabPage2"].Enabled = true;
            tabControl1.SelectedTab = tabControl1.TabPages["tabPage2"];

            if (!txtLocked)
            {
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@ssn", txtSSN.Text);
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@CampaignType", cmbCampaignType.Text);
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@ProductTermID", SelectedProductTermID.ToString());
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@ProductCode", SelectedProductCode);
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@ProductPricingStrategy", SelectedPricingStrategy);
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@Product", SelectedProduct);
            }

        }

        private void frmTestDataGenerator_Load(object sender, EventArgs e)
        {
            FillcmbProductTestData();
            FillcmbTestDataEngineIDs();
            FillcmbEngine();
            FillcmbProduct();
            FillcmbMatrix();
            FillcmbScoreHeader();

            tabControl1.TabPages["tabPage1"].Enabled = true;
            tabControl1.TabPages["tabPage2"].Enabled = false;
            tabControl1.TabPages["tabPage3"].Enabled = false;
            tabControl1.SelectedTab = tabControl1.TabPages["tabPage1"];
            
        }

        private void cmbEngineID_SelectedIndexChanged(object sender, EventArgs e)
        {
            string sSQL = "select testdata_template_id as [Template ID], testdata_template_result as [Expected Result], testdata_template_failedmetric as [Expected Failed Metric], testdata_template_EngineID as [Engine ID], testdata_template_use_xml_in_table as [Use Table XML], " +
                " testdata_template_sequence as [Sequence]  from testdata_template " +
                " where testdata_template_EngineID = " + SelectedEngineID + "order by testdata_template_sequence";

            InitializeDataGridEngineStep(sSQL);

        }

        private void InitializeVictor4Filter()
        {
            cmbSetFailedMetric.Items.Clear();
            cmbSetFailedMetric.Items.Add("No Filter");
            cmbSetFailedMetric.Items.Add("[Victor 2 Score] < 700");
                if (lblScoringUsed_col.Text == "VICTOR 4 500 NEVER PAY")
                    cmbSetFailedMetric.Items.Add("[FPD Score] < 600");
                else
                    cmbSetFailedMetric.Items.Add("[FPD Score] < 750");
                    
        }

        private void InitializeDataGridAvailableVictor4(DataSet dbResult)
        {
            try
            {
                grpAvailableVictor4Scores.Visible = true;
                
                // Automatically generate the DataGridView columns.
                dataGridViewAvailableVictor4.AutoGenerateColumns = true;

                // Set up the data source.
                bindingSource4.DataSource = dbResult.Tables[0];
                dataGridViewAvailableVictor4.DataSource = bindingSource4;

                //Automatically resize the visible rows.
                dataGridViewAvailableVictor4.AutoSizeRowsMode =
                DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders;
                dataGridViewAvailableVictor4.AutoResizeColumns();

                // Set the DataGridView control's border.
                dataGridViewAvailableVictor4.BorderStyle = BorderStyle.Fixed3D;

                // Put the cells in edit mode when user enters them.
                // datagridEngineStep.EditMode = DataGridViewEditMode.EditOnEnter;

                dataGridViewAvailableVictor4.SelectionMode = DataGridViewSelectionMode.FullRowSelect;

                InitializeVictor4Filter();
                
            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }
        }


        private void InitializeDataGridProductTerm(string sSQL)
        {
            try
            {

                // Automatically generate the DataGridView columns.
                datagridProductTerm.AutoGenerateColumns = true;

                // Set up the data source.
                bindingSource1.DataSource = GetData(sSQL);
                datagridProductTerm.DataSource = bindingSource1;

                //Automatically resize the visible rows.
                datagridProductTerm.AutoSizeRowsMode =
                DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders;
                datagridProductTerm.AutoResizeColumns();

                // Set the DataGridView control's border.
                datagridProductTerm.BorderStyle = BorderStyle.Fixed3D;

                // Put the cells in edit mode when user enters them.
                // datagridEngineStep.EditMode = DataGridViewEditMode.EditOnEnter;

                datagridProductTerm.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }
        }

        private void InitializeDataGridTestData()
        {
            try
            {
                string sSQL = "select product_name ProductName,testdata_template_engineid EngineID, testdata_template_sequence sequence, case when d.dmauthcode is null then '' else  d.dmauthcode end ReservationCode, " +
                        " testdata_generated_ssn SSN,  b.testdata_template_result Result, b.testdata_template_failedmetric Failedmetric  " +
                        " ,product_term_fdr_product_code 'Product_Code' " +
                        " ,ff_matrix_used 'Matrix_Code' " +
                        " ,a.testdata_generated_cvi_score CVI_Score " +
                        " ,testdata_param1_key P1Key,  testdata_param1_value P1value " +
                        " ,testdata_param2_key P2Key,  testdata_param2_value P2value " +
                        " ,testdata_param3_key P3Key,  testdata_param3_value P3value " +
                        " ,testdata_param4_key P4Key,  testdata_param4_value P4value " +
                        " ,testdata_param5_key P5Key,  testdata_param5_value P5value " +
                        " ,testdata_param6_key P6Key,  testdata_param6_value P6value " +
                        " ,testdata_param7_key P7Key,  testdata_param7_value P7value " +
                        " ,testdata_param8_key P8Key,  testdata_param8_value P8value " +
                        " ,testdata_param9_key P9Key,  testdata_param9_value P9value " +
                        " ,testdata_param10_key P10Key,  testdata_param10_value P10value " +
                        " ,testdata_param11_key P11Key,  testdata_param11_value P11value " +
                        " ,testdata_param12_key P12Key,  testdata_param12_value P12value " +
                        " ,testdata_param13_key P13Key,  testdata_param13_value P13value " +
                        " ,testdata_param14_key P14Key,  testdata_param14_value P14value " +
                        " ,testdata_param15_key P15Key,  testdata_param15_value P15value " +
                        " ,fname FirstName,  lname LastName " +
                        "  from testdata_generated a " +
                        " inner join testdata_template b on a.testdata_generated_testdata_template_id = b.testdata_template_id " +
                        " inner join product_term p on a.testdata_generated_product_term_id = p.product_term_id " +
                        " inner join product c on testdata_generated_product_id = c.product_id " +
                        " left outer join finder_files d on 'D'+ testdata_generated_ssn + '00' = dmauthcode " +
                        " where testdata_template_engineid=" + SelectedTetsDataEngineID + " and testdata_generated_product_id=" + SelectedTestDataProductID +
                        " order by testdata_generated_date_created desc";

                // Automatically generate the DataGridView columns.
                dataGridViewTestData.AutoGenerateColumns = true;


                DataSet dbResult = null;
                using (SqlCommand cmd = new SqlCommand(sSQL))
                {
                    dbResult = clsDatabase.execDataSet("frmTestDataGenerator:GetData", cmd);
                }
                if (!clsDatabase.IsValidDataset(dbResult))
                    MessageBox.Show("No data for this combination.", "No Test Data Saved", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                else
                {
                    // Set up the data source.
                    bindingSource3.DataSource = dbResult.Tables[0];
                    dataGridViewTestData.DataSource = bindingSource3;
                }

                //Automatically resize the visible rows.
                dataGridViewTestData.AutoSizeRowsMode =
                DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders;
                dataGridViewTestData.AutoResizeColumns();

                // Set the DataGridView control's border.
                dataGridViewTestData.BorderStyle = BorderStyle.Fixed3D;
                dataGridViewTestData.SelectionMode = DataGridViewSelectionMode.FullRowSelect;

            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }
        }

        private void InitializeDataGridEngineStep(string sSQL)
        {
            try
            {
                //// Set up the DataGridView.
                //datagridEngineStep.Dock = DockStyle.Fill;

                // Automatically generate the DataGridView columns.
                datagridEngineStep.AutoGenerateColumns = true;

                // Set up the data source.
                bindingSource2.DataSource = GetData(sSQL);
                datagridEngineStep.DataSource = bindingSource2;

                // //Automatically resize the visible rows.
                datagridEngineStep.AutoSizeRowsMode =
                DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders;
                datagridEngineStep.AutoResizeColumns();

                // Set the DataGridView control's border.
                datagridEngineStep.BorderStyle = BorderStyle.Fixed3D;

                // Put the cells in edit mode when user enters them.
               // datagridEngineStep.EditMode = DataGridViewEditMode.EditOnEnter;

                datagridEngineStep.SelectionMode = DataGridViewSelectionMode.FullRowSelect;

            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR",MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }
        }

        private static DataTable GetData(string sSQL)
        {
            DataSet dbResult = null;
            using (SqlCommand cmd = new SqlCommand(sSQL))
            {
                dbResult = clsDatabase.execDataSet("frmTestDataGenerator:GetData", cmd); 
            }

            return dbResult.Tables[0];
        }


        private void cmbProduct_SelectedIndexChanged(object sender, EventArgs e)
        {
            string sSQL = "select * from product_term where product_term_active = 1 and product_term_product_id =  " + SelectedProductID + " order by 1";
            InitializeDataGridProductTerm(sSQL);
        }

        private void cmbMatrix_SelectedIndexChanged(object sender, EventArgs e)
        {
            cmbMatrixScoring.SelectedIndex = cmbMatrix.SelectedIndex;
            FillScoreGrid();
            lstScores.Items.Clear();

            //if (lblScoringUsed_col.Text.ToLower().Contains("victor 4"))
            //{
            //    bool pfdColExists = false;
            //    bool victor2ColExists = false;

            //    for (int i = 0; i < cmbMatrixScoring.Items.Count; i++)
            //    {
            //        if (cmbMatrixScoring.Items[i].ToString().ToLower().Contains("fpd"))
            //            pfdColExists = true;

            //        if (cmbMatrixScoring.Items[i].ToString().ToLower().Contains("victor 2"))
            //            victor2ColExists = true;
            //    }
                
            //    if (!pfdColExists)
            //    {
            //        if (lblScoringUsed_col.Text.ToLower().Contains("500"))
            //            cmbMatrixScoring.Items.Add("VICTOR 4 500 FPD");
            //        else
            //            cmbMatrixScoring.Items.Add("VICTOR 4 750 FPD");
            //    }

            //    if (!victor2ColExists)
            //            cmbMatrixScoring.Items.Add("VICTOR 2");

            //}

        }

        private void cmdLoad_Click(object sender, EventArgs e)
        {
            
        }

        private void cmbMatrixScoring_SelectedIndexChanged(object sender, EventArgs e)
        {
            lblScoringUsed_row.Text = cmbMatrixScoring.Text.ToUpper().Substring(cmbMatrixScoring.Text.IndexOf("//") + 2);
            lblScoringUsed_col.Text = cmbMatrixScoring.Text.ToUpper().Substring(0, cmbMatrixScoring.Text.IndexOf("//"));
        }

        private int checkifscoreexists(string s)
        {
            for (int i = 0; i < lstScores.Items.Count; i++)
                        {
                            if (lstScores.Items[i].ToString().ToLower().Contains(s.ToLower()))
                                return i;
                        }
            return -1;
        }

        private void cmdAddScore_Click(object sender, EventArgs e)
        {

            bool xColExists = false;
            bool yColExists = false;

            for (int i = 0; i < lstScores.Items.Count; i++)
            {
                if (lstScores.Items[i].ToString().ToLower().Contains(lblScoringUsed_col.Text.ToLower()))
                    yColExists = true;

                if (lstScores.Items[i].ToString().ToLower().Contains(lblScoringUsed_row.Text.ToLower()))
                    xColExists = true;
            }

            if (!yColExists || !xColExists)
            {
                MessageBox.Show("Please pick a score first in the Grid.");
                return;
            }

            int number;

            if (txtTUNodeScore.Text != "")
            {
                bool result = Int32.TryParse(txtTUNodeScore.Text, out number);

                if (!cmbScoreHeader.Text.ToString().ToLower().Contains("attr"))
                {
                    if (number < 0 || number > 1000)
                    {
                        MessageBox.Show("Invalid Score, please input 0 to 1000 value.", "Invalid Score");
                        return;
                    }
                }


                if (result)
                {
                    int scorerowid;
                    scorerowid = checkifscoreexists(cmbScoreHeader.Text.ToString().ToLower());
                    if (scorerowid >= 0)
                    {
                        DialogResult result1 = MessageBox.Show("Do you want to replace " + cmbScoreHeader.Text.ToString()  + " score in the list?", "Confirmation", MessageBoxButtons.YesNoCancel);
                        if (result1 == DialogResult.Yes)
                        {
                            lstScores.Items[scorerowid] = cmbScoreHeader.Text.ToString() + ":  " + txtTUNodeScore.Text;
                        }
                    }
                    else
                        lstScores.Items.Add(cmbScoreHeader.Text.ToString() + ":  " + txtTUNodeScore.Text);
                }
                else
                    MessageBox.Show("Invalid Score, please input numerical value.", "Invalid Score");
            }
            else
                MessageBox.Show("Invalid Score, please input numerical value.", "Invalid Score");

        }

        private void cmdSave_Click(object sender, EventArgs e)
        {
            string SSNs = "";


            if (lstScores.Items.Count < 2)
            {
                MessageBox.Show("Insufficient scores being saved.", "Invalid Test Data");
                return;
            }
            if (cmbCVIScore.Text == "")
            {
                MessageBox.Show("Value needed for CVI Score.", "Invalid Test Data");
                return;
            }

        DialogResult result = MessageBox.Show("Do you want to Save this test data Detail?", "Confirmation", MessageBoxButtons.YesNoCancel);
        if (result != DialogResult.Yes)
             return;
            
            
        string sSQL = "";
        string param1_key = "";
        string param1_value = "";
        string param2_key = "";
        string param2_value = "";
        string param3_key = "";
        string param3_value = "";
        string param4_key = "";
        string param4_value = "";
        string param5_key = "";
        string param5_value = "";
        string param6_key = "";
        string param6_value = "";
        string param7_key = "";
        string param7_value = "";
        string param8_key = "";
        string param8_value = "";
        string param9_key = "";
        string param9_value = "";
        string param10_key = "";
        string param10_value = "";
        string param11_key = "";
        string param11_value = "";
        string param12_key = "";
        string param12_value = "";
        string param13_key = "";
        string param13_value = "";
        string param14_key = "";
        string param14_value = "";
        string param15_key = "";
        string param15_value = "";

        string substring0 = "";
        string substring1 = "";

        TextInfo textInfo = new CultureInfo("en-US", false).TextInfo;
        for (int i = 0; i < lstScores.Items.Count; i++)
        {
            String value = textInfo.ToTitleCase(lstScores.Items[i].ToString().ToLower()).Replace("Fpd", "FPD");
            Char delimiter = ':';
            String[] substrings = value.Split(delimiter);

            textInfo.ToTitleCase(substrings[0].ToString().Trim());

            substring0 = substrings[0].ToString().Trim();
            substring1 = substrings[1].ToString().Trim();

            if (value.ToLower().Contains("attr 13") || value.ToLower().Contains("attr 14"))
                substring1 = substring1.PadLeft(10, '0');

            switch (i)
            {
                case 0:
                    param1_key = substring0;
                    param1_value = substring1;
                    break;
                case 1:
                    param2_key = substring0;
                    param2_value = substring1;
                    break;
                case 2:
                    param3_key = substring0;
                    param3_value = substring1;
                    break;
                case 3:
                    param4_key = substring0;
                    param4_value = substring1;
                    break;
                case 4:
                    param5_key = substring0;
                    param5_value = substring1;
                    break;
                case 5:
                    param6_key = substring0;
                    param6_value = substring1;
                    break;
                case 6:
                    param7_key = substring0;
                    param7_value = substring1;
                    break;
                case 7:
                    param8_key = substring0;
                    param8_value = substring1;
                    break;
                case 8:
                    param9_key = substring0;
                    param9_value = substring1;
                    break;
                case 9:
                    param10_key = substring0;
                    param10_value = substring1;
                    break;
                case 10:
                    param11_key = substring0;
                    param11_value = substring1;
                    break;
                case 11:
                    param12_key = substring0;
                    param12_value = substring1;
                    break;
                case 12:
                    param13_key = substring0;
                    param13_value = substring1;
                    break;
                case 13:
                    param14_key = substring0;
                    param14_value = substring1;
                    break;
                case 14:
                    param15_key = substring0;
                    param15_value = substring1;
                    break;
                default:
                    param1_key = "";
                    param1_value = "";
                    break;
            } 



        }

        int number;
        bool result3 = Int32.TryParse(cmbResaveCount.Text, out number);

        if (number > 1)
        {
            DialogResult result1 = MessageBox.Show("Please confirm number of copy for this scenario is " + cmbResaveCount.Text + ".", "Confirmation needed", MessageBoxButtons.YesNoCancel);
            if (result1 != DialogResult.Yes)
                return;
        }

       
        if ((number <= 0 || number > 100) || !result3)
        {
            MessageBox.Show("Please only input 1 - 100.", "Invalid Number of Copy");
            return;
        }

        
        sSQL = "INSERT INTO [dbo].[testdata_generated]([testdata_generated_testdata_template_id],[testdata_generated_ssn],[testdata_generated_product_id]" +
                  " ,[testdata_generated_product_term_id],[testdata_generated_cvi_score],[testdata_param1_key],[testdata_param1_value],[testdata_param2_key],[testdata_param2_value]" +
                   ",[testdata_param3_key],[testdata_param3_value],[testdata_param4_key],[testdata_param4_value],[testdata_param5_key],[testdata_param5_value],[testdata_param6_key]" +
                   ",[testdata_param6_value],[testdata_param7_key],[testdata_param7_value],[testdata_param8_key],[testdata_param8_value],[testdata_param9_key],[testdata_param9_value]" +
                   ",[testdata_param10_key],[testdata_param10_value],[testdata_param11_key],[testdata_param11_value],[testdata_param12_key],[testdata_param12_value],[testdata_param13_key]" +
                   ",[testdata_param13_value],[testdata_param14_key],[testdata_param14_value],[testdata_param15_key],[testdata_param15_value])" +
             "VALUES" +
                  " (@template_id,@ssn,@product_id,@product_term_id,@cvi_score,@param1_key,@param1_value " +
                  " ,@param2_key,@param2_value,@param3_key,@param3_value,@param4_key,@param4_value,@param5_key " +
                  " ,@param5_value,@param6_key,@param6_value,@param7_key,@param7_value,@param8_key,@param8_value " +
                  " ,@param9_key,@param9_value,@param10_key,@param10_value,@param11_key,@param11_value,@param12_key " +
                  " ,@param12_value,@param13_key,@param13_value,@param14_key,@param14_value,@param15_key,@param15_value )";

            try
            {

                for (int i = 0; i < Int32.Parse(cmbResaveCount.Text); i++)
                {
                    
                    if ((i > 0) || CheckSSNDup())
                    {
                        do
                        {
                            txtSSN.Text = (Int32.Parse(txtSSN.Text) + 1).ToString();
                        } while (CheckSSNDup());
                    }

                    if (SSNs != "")
                        SSNs = SSNs + ", " + txtSSN.Text;
                    else
                        SSNs = txtSSN.Text;

                    using (SqlCommand cmd = new SqlCommand(sSQL))
                    {
                        cmd.Parameters.AddWithValue("@template_id", SelectedTemplateID);
                        cmd.Parameters.AddWithValue("@ssn", txtSSN.Text);
                        cmd.Parameters.AddWithValue("@product_id", SelectedProductID);
                        cmd.Parameters.AddWithValue("@product_term_id", SelectedProductTermID);
                        cmd.Parameters.AddWithValue("@cvi_score", cmbCVIScore.Text);

                        cmd.Parameters.AddWithValue("@param1_key", param1_key);
                        cmd.Parameters.AddWithValue("@param1_value", param1_value);
                        cmd.Parameters.AddWithValue("@param2_key", param2_key);
                        cmd.Parameters.AddWithValue("@param2_value", param2_value);
                        cmd.Parameters.AddWithValue("@param3_key", param3_key);
                        cmd.Parameters.AddWithValue("@param3_value", param3_value);
                        cmd.Parameters.AddWithValue("@param4_key", param4_key);
                        cmd.Parameters.AddWithValue("@param4_value", param4_value);
                        cmd.Parameters.AddWithValue("@param5_key", param5_key);
                        cmd.Parameters.AddWithValue("@param5_value", param5_value);
                        cmd.Parameters.AddWithValue("@param6_key", param6_key);
                        cmd.Parameters.AddWithValue("@param6_value", param6_value);
                        cmd.Parameters.AddWithValue("@param7_key", param7_key);
                        cmd.Parameters.AddWithValue("@param7_value", param7_value);
                        cmd.Parameters.AddWithValue("@param8_key", param8_key);
                        cmd.Parameters.AddWithValue("@param8_value", param8_value);
                        cmd.Parameters.AddWithValue("@param9_key", param9_key);
                        cmd.Parameters.AddWithValue("@param9_value", param9_value);
                        cmd.Parameters.AddWithValue("@param10_key", param10_key);
                        cmd.Parameters.AddWithValue("@param10_value", param10_value);
                        cmd.Parameters.AddWithValue("@param11_key", param11_key);
                        cmd.Parameters.AddWithValue("@param11_value", param11_value);
                        cmd.Parameters.AddWithValue("@param12_key", param12_key);
                        cmd.Parameters.AddWithValue("@param12_value", param12_value);
                        cmd.Parameters.AddWithValue("@param13_key", param13_key);
                        cmd.Parameters.AddWithValue("@param13_value", param13_value);
                        cmd.Parameters.AddWithValue("@param14_key", param14_key);
                        cmd.Parameters.AddWithValue("@param14_value", param14_value);
                        cmd.Parameters.AddWithValue("@param15_key", param15_key);
                        cmd.Parameters.AddWithValue("@param15_value", param15_value);
                        clsDatabase.execSQL("clsDecisionEngine.doDecision", cmd);


                        if (cmbCampaignType.Text == "DM")
                        {
                            //Run insert statement here
                            string tSQL = "INSERT INTO [dbo].[finder_files] " +
                               " ([dmauthcode],[ssn],[fname],[mname],[lname],[title],[suffix],[email],[address1],[address2],[city],[state] " +
                               "  ,[zip],[zip4],[birthdate],[vscore],[custscore],[datamatrix],[clientcode],[campcode],[listcode],[respcode],[eor] " +
                               "  ,[batchadd],[ncoaindex],[ncoatype],[ncoaaction],[ncoaresult],[pkgtype],[newrespcode],[icsver],[brandid],[ff_batchnbr],[bureauid] " +
                               "  ,[offer_id],[vscore3],[terms_id],[Card],[new_custom_risk_score],[perm_id],[engine_id],[ff_expiration_date],[ff_matrix_used],[ff_expiration_date2] " +
                               "  ,[ff_pricing_strategy_code],[rewards],[ff_product_code],[ecfr06]) " +
                               "  select @dmauthcode,@ssn,[fname],[mname],[lname],[title],[suffix],[email],[address1],[address2],[city],[state] " +
                               "  ,[zip],[zip4],[birthdate],[vscore],[custscore],[datamatrix],[clientcode],[campcode],[listcode],[respcode],[eor] " +
                               "  ,[batchadd],[ncoaindex],[ncoatype],[ncoaaction],[ncoaresult],[pkgtype],[newrespcode],[icsver],[brandid],[ff_batchnbr],[bureauid] " +
                               "  ,[offer_id],[vscore3],[terms_id],@productname,[new_custom_risk_score],[perm_id],@engine_id,dateadd(Day, 60, getdate()),@matrixused,[ff_expiration_date2] " +
                               "  ,@PricingStrategyCode,[rewards],@product_code,[ecfr06] " +
                               "  from finder_files_template ";

                            using (SqlCommand tcmd = new SqlCommand(tSQL))
                            {
                                tcmd.Parameters.AddWithValue("@dmauthcode", "D" + txtSSN.Text + "00");
                                tcmd.Parameters.AddWithValue("@ssn", "#" + txtSSN.Text.Substring(1));
                                tcmd.Parameters.AddWithValue("@productname", SelectedProduct);
                                tcmd.Parameters.AddWithValue("@engine_id", SelectedEngineID);
                                tcmd.Parameters.AddWithValue("@PricingStrategyCode", SelectedPricingStrategy);
                                tcmd.Parameters.AddWithValue("@product_code", SelectedProductCode);
                                tcmd.Parameters.AddWithValue("@matrixused", cmbMatrix.Text);
                                try
                                {
                                    clsDatabase.execSQL("clsDecisionEngine", tcmd);
                                }
                                catch (SqlException sqlEx)
                                {
                                    MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                                    return;
                                }
                            }
                        }
                    }
                }

                MessageBox.Show("Successfully Generated " + cmbResaveCount.Text + " TestData!", "Success", MessageBoxButtons.OK, MessageBoxIcon.Information);

                tabControl1.TabPages["tabPage4"].Enabled = true;
                tabControl1.SelectedTab = tabControl1.TabPages["tabPage4"];
                FillcmbTestDataEngineIDs();
                FillcmbProductTestData();
                cmbTestDataProductID.SelectedIndex = cmbTestDataProductID.FindStringExact(cmbProduct.Text);
                cmbTestDataEngineIDs.SelectedIndex = cmbTestDataEngineIDs.FindStringExact(cmbEngineID.Text);
                InitializeDataGridTestData();

                if (!txtLocked)
                {
                    rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@NumberOfGeneratedData", cmbResaveCount.Text);
                    rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@MultiSSN", SSNs);

                    for (int i = 0; i < lstScores.Items.Count; i++)
                    {
                        rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + lstScores.Items[i].ToString() + Environment.NewLine;

                    }
                    txtLocked = true;
                }
                
            }
            catch (SqlException sqlEx)
            {
                MessageBox.Show(sqlEx.Errors.ToString(), "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }
        }

        private void txtTUNodeScore_TextChanged(object sender, EventArgs e)
        {

        }

        private void cmdClear_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Do you want to proceed clearing the list?", "Scores will be cleared", MessageBoxButtons.YesNo) == DialogResult.Yes)
                lstScores.Items.Clear();

        }

        private void datagridProductTerm_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{

            //    var gridCell = datagridProductTerm.Rows[e.RowIndex].Cells[0].Value;

            //    SelectedProductTermID = Int32.Parse(gridCell.ToString());
            //    MessageBox.Show("Product Term ID " + SelectedProductTermID + " has been selected.");

            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show("Try again.", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            //    System.Threading.Thread.CurrentThread.Abort();
            //}

        }

        private void datagridEngineStep_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            //try
            //{

            //    var gridCell = datagridEngineStep.Rows[e.RowIndex].Cells[0].Value;

            //    SelectedTemplateID = Int32.Parse(gridCell.ToString());
            //    MessageBox.Show("Template ID " + SelectedTemplateID + " has been selected.");

            //}
            //catch (Exception ex)
            //{
            //    MessageBox.Show("Try again.", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            //}
        }

        private void cmdNextStep3_Click(object sender, EventArgs e)
        {
            if (SelectedTemplateID == 0)
            {
                MessageBox.Show("Please double click on this Grid Box to Select the Template ID", "Cannot proceed in the next Tab.");
                return;
            }
            tabControl1.TabPages["tabPage3"].Enabled = true;
            tabControl1.SelectedTab = tabControl1.TabPages["tabPage3"];

            if (!txtLocked)
            {
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@EngineID", SelectedEngineID.ToString());
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@EngineDesc", cmbEngineID.Text);
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@ExpectedResult", SelectedResult);
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@ExpectedFailedMetric", SelectedFailedMetric);
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text.Replace("@TemplateID", SelectedTemplateID.ToString());
            }

        }


        private void datagridProductTerm_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                var gridCell = datagridProductTerm.Rows[e.RowIndex].Cells[0].Value;

                SelectedProductTermID = Int32.Parse(gridCell.ToString());
                MessageBox.Show("Product Term ID " + SelectedProductTermID + " has been selected.");

                var gridCell_product = datagridProductTerm.Rows[e.RowIndex].Cells[34].Value;
                var gridCell_productcode = datagridProductTerm.Rows[e.RowIndex].Cells[1].Value;
                var gridCell_pricingstrategy = datagridProductTerm.Rows[e.RowIndex].Cells[8].Value;

                SelectedProduct = gridCell_product.ToString();
                SelectedProductCode = gridCell_productcode.ToString();
                SelectedPricingStrategy = gridCell_pricingstrategy.ToString(); 


            }
            catch (Exception ex)
            {
                MessageBox.Show("Try again.", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                System.Threading.Thread.CurrentThread.Abort();
            }
        }

        private void datagridEngineStep_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            try
            {

                var gridCell = datagridEngineStep.Rows[e.RowIndex].Cells[0].Value;

                SelectedTemplateID = Int32.Parse(gridCell.ToString());

                var gridCellResult = datagridEngineStep.Rows[e.RowIndex].Cells[1].Value;
                SelectedResult = gridCellResult.ToString();

                var gridCellFailedMetric = datagridEngineStep.Rows[e.RowIndex].Cells[2].Value;
                SelectedFailedMetric = gridCellFailedMetric.ToString();

                MessageBox.Show("Template ID " + SelectedTemplateID + " has been selected.");

            }
            catch (Exception ex)
            {
                MessageBox.Show("Try again.", "ERROR", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
            }
        }

        private void cmdBackStep1_Click(object sender, EventArgs e)
        {
            tabControl1.TabPages["tabPage2"].Enabled = false;
            tabControl1.TabPages["tabPage1"].Enabled = true;
            tabControl1.SelectedTab = tabControl1.TabPages["tabPage1"];
        }

        private void cmdPreviousPage3_Click(object sender, EventArgs e)
        {
            tabControl1.TabPages["tabPage3"].Enabled = false;
            tabControl1.TabPages["tabPage2"].Enabled = true;
            tabControl1.SelectedTab = tabControl1.TabPages["tabPage2"];
        }

        private void tabControl1_Selecting(object sender, TabControlCancelEventArgs e)
        {
            e.Cancel = !e.TabPage.Enabled;
        }

        private void lblScoringUsed_col_TextChanged(object sender, EventArgs e)
        {
            if (lblScoringUsed_col.Text.ToLower().Contains("victor 4"))
                grpVictor4AddlScore.Visible = true;
            else 
                grpVictor4AddlScore.Visible = false;
        }

        private void cmbTestDataEngineIDs_SelectedIndexChanged(object sender, EventArgs e)
        {

            
        }

        private void cmbTestDataProductID_SelectedIndexChanged(object sender, EventArgs e)
        {
            
        }

        private void cmdViewTestData_Click(object sender, EventArgs e)
        {
            InitializeDataGridTestData();
        }

        private void cmdExportToFile_Click(object sender, EventArgs e)
        {

        }

        private void dataGridViewAvailableVictor4_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            int scorerowid;
            scorerowid = checkifscoreexists(lblScoringUsed_row.Text.ToLower());

            if (scorerowid >= 0)
            {
                DialogResult result1 = MessageBox.Show("Do you want to replace " + lblScoringUsed_row.Text + " score in the list?", "Confirmation", MessageBoxButtons.YesNoCancel);
                if (result1 == DialogResult.Yes)
                {
                    lstScores.Items[scorerowid] = lblScoringUsed_row.Text + ":  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["60 Plus Score"].Value;
                    scorerowid = checkifscoreexists(lblScoringUsed_col.Text.ToLower());
                    if (scorerowid >= 0)
                        lstScores.Items[scorerowid] = lblScoringUsed_col.Text + ":  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Neverpay Score"].Value;
                    else
                        lstScores.Items.Add(lblScoringUsed_col.Text + ":  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Neverpay Score"].Value);

                    if (lblScoringUsed_col.Text == "VICTOR 4 500 NEVER PAY")
                    {
                        scorerowid = checkifscoreexists("VICTOR 4 500 FPD");
                        if (scorerowid >= 0)
                            lstScores.Items[scorerowid] = "VICTOR 4 500 FPD:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["FPD Score"].Value;
                        else
                            lstScores.Items.Add("VICTOR 4 500 FPD:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["FPD Score"].Value);

                        scorerowid = checkifscoreexists("VICTOR 2");
                        if (scorerowid >= 0)
                            lstScores.Items[scorerowid] = "VICTOR 2:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Victor 2 Score"].Value;
                        else
                            lstScores.Items.Add("VICTOR 2:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Victor 2 Score"].Value);
                    }

                    else if (lblScoringUsed_col.Text == "VICTOR 4 750 NEVER PAY")
                    {
                        scorerowid = checkifscoreexists("VICTOR 4 750 FPD");
                        if (scorerowid >= 0)
                            lstScores.Items[scorerowid] = "VICTOR 4 750 FPD:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["FPD Score"].Value;
                        else
                            lstScores.Items.Add("VICTOR 4 750 FPD:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["FPD Score"].Value);

                        scorerowid = checkifscoreexists("VICTOR 2");
                        if (scorerowid >= 0)
                            lstScores.Items[scorerowid] = "VICTOR 2:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Victor 2 Score"].Value;
                        else
                            lstScores.Items.Add("VICTOR 2:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Victor 2 Score"].Value);
                    }
                }
            }
            else
            {
                lstScores.Items.Add(lblScoringUsed_row.Text + ":  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["60 Plus Score"].Value);
                lstScores.Items.Add(lblScoringUsed_col.Text + ":  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Neverpay Score"].Value);
                if (lblScoringUsed_col.Text == "VICTOR 4 500 NEVER PAY")
                {
                    lstScores.Items.Add("VICTOR 4 500 FPD:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["FPD Score"].Value);
                    lstScores.Items.Add("VICTOR 2:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Victor 2 Score"].Value);
                }
                else if (lblScoringUsed_col.Text == "VICTOR 4 750 NEVER PAY")
                {
                    lstScores.Items.Add("VICTOR 4 750 FPD:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["FPD Score"].Value);
                    lstScores.Items.Add("VICTOR 2:  " + dataGridViewAvailableVictor4.Rows[e.RowIndex].Cells["Victor 2 Score"].Value);
                }

            }
        }

        private void gridScore_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex != -1 && e.ColumnIndex != -1)
            {
                var gridCell = gridScore.Rows[e.RowIndex].Cells[e.ColumnIndex];
                if (gridCell.Value != null)
                {

                    DialogResult result = MessageBox.Show("Do you want to add this score in the list?", "Confirmation", MessageBoxButtons.YesNoCancel);
                    if (result == DialogResult.Yes)
                    {


                        String value = gridScore.Rows[e.RowIndex].HeaderCell.Value.ToString();
                        Char delimiter = '-';
                        String[] substrings = value.Split(delimiter);
                        int colScore1 = Int32.Parse(substrings[0].ToString());
                        int rowScore1 = Int32.Parse(substrings[1].ToString());


                        value = gridScore.Columns[e.ColumnIndex].HeaderCell.Value.ToString();
                        substrings = value.Split(delimiter);
                        int colScore2 = Int32.Parse(substrings[0].ToString());
                        int rowScore2 = Int32.Parse(substrings[1].ToString());


                        scr1 = (colScore1 + rowScore1) / 2;
                        scr2 = (colScore2 + rowScore2) / 2;

                        //int scr2 = (Int32.Parse(substrings[0].ToString()) + Int32.Parse(substrings[1].ToString())) / 2;

                        //lstScores.Items.Add(lblScoringUsed_row.Text + ":  " + gridScore.Rows[e.RowIndex].HeaderCell.Value.ToString());
                        //lstScores.Items.Add(lblScoringUsed_col.Text + ":  " + gridScore.Rows[e.ColumnIndex].HeaderCell.Value.ToString());


                        string sSQL = "";
                        string engine_matrix_list_column_score = ""; //Credit Vision, Custom, Victor 2, Victor 4 500 Never Pay, Victor 4 750 Never Pay
                        string engine_matrix_list_row_score = ""; //Vantage 2, Vantage 3, Victor 4 500 6 Month, Victor 4 750 6 Month
                        string engine_matrix_list_fpd_score = "";
                        if ((lblScoringUsed_col.Text == "VICTOR 4 500 NEVER PAY") || (lblScoringUsed_col.Text == "VICTOR 4 750 NEVER PAY"))
                        {
                            if (lblScoringUsed_col.Text == "VICTOR 4 500 NEVER PAY")
                            {
                                engine_matrix_list_column_score = "score_np";
                                engine_matrix_list_row_score = "score_60plus";
                                engine_matrix_list_fpd_score = "score_fpd";
                            }
                            else if (lblScoringUsed_col.Text == "VICTOR 4 750 NEVER PAY")
                            {
                                engine_matrix_list_column_score = "score_np_750";
                                engine_matrix_list_row_score = "score_60plus_750";
                                engine_matrix_list_fpd_score = "score_fpd_750";
                            }


                            sSQL = "SELECT applicant_source_campaign_type campaign, " + engine_matrix_list_row_score + " as [60 plus score],  " + engine_matrix_list_column_score +
                                        " as [Neverpay score], " + engine_matrix_list_fpd_score + " as [FPD score], applicant_victor2_score  as [Victor 2 score]" +
                                        " FROM TESTDATA_TEMPLATE_VICTOR4 " +
                                        " where applicant_source_campaign_type = '" + cmbCampaignType.Text + "' " +
                                        " and " + engine_matrix_list_row_score + " between @colScore1 and @rowScore1 and " +
                                        engine_matrix_list_column_score + " between @colScore2 and @rowScore2";

                            DataSet dbResult = null;
                            using (SqlCommand cmd = new SqlCommand(sSQL))
                            {
                                cmd.Parameters.AddWithValue("@colScore1", colScore1);
                                cmd.Parameters.AddWithValue("@rowScore1", rowScore1);
                                cmd.Parameters.AddWithValue("@colScore2", colScore2);
                                cmd.Parameters.AddWithValue("@rowScore2", rowScore2);
                                dbResult = clsDatabase.execDataSet("frmTestDataGenerator:FillcmbMatrix", cmd);

                                if (clsDatabase.IsValidDataset(dbResult))
                                {
                                    //for (int i = 0; i < dbResult.Tables[0].Rows.Count; i++)
                                    //{
                                    //    scr1 = int.Parse(dbResult.Tables[0].Rows[i][engine_matrix_list_row_score].ToString());
                                    //    scr2 = int.Parse(dbResult.Tables[0].Rows[i][engine_matrix_list_column_score].ToString());
                                    //    scr3 = int.Parse(dbResult.Tables[0].Rows[i][engine_matrix_list_fpd_score].ToString());
                                    //    scr4 = int.Parse(dbResult.Tables[0].Rows[i]["applicant_victor2_score"].ToString());
                                    //}

                                    //pass the dbresult to the grid
                                    InitializeDataGridAvailableVictor4(dbResult);
                                    
                                    return;
                                }
                                else
                                {
                                    MessageBox.Show("No data found that match the criteria, please select a different score.", "No Data found");
                                }
                            }
                        }

                        int scorerowid;
                        scorerowid = checkifscoreexists(lblScoringUsed_row.Text.ToLower());

                        if (scorerowid >= 0)
                        {
                            DialogResult result1 = MessageBox.Show("Do you want to replace " + lblScoringUsed_row.Text + " score in the list?", "Confirmation", MessageBoxButtons.YesNoCancel);
                            if (result1 == DialogResult.Yes)
                            {
                                lstScores.Items[scorerowid] = lblScoringUsed_row.Text + ":  " + scr1;
                                scorerowid = checkifscoreexists(lblScoringUsed_col.Text.ToLower());
                                if (scorerowid >= 0)
                                    lstScores.Items[scorerowid] = lblScoringUsed_col.Text + ":  " + scr2;
                                else
                                    lstScores.Items.Add(lblScoringUsed_col.Text + ":  " + scr2);

                                //if (lblScoringUsed_col.Text == "VICTOR 4 500 NEVER PAY")
                                //{
                                //    scorerowid = checkifscoreexists("VICTOR 4 500 FPD");
                                //    if (scorerowid >= 0)
                                //        lstScores.Items[scorerowid] = "VICTOR 4 500 FPD:  " + scr3;
                                //    else 
                                //        lstScores.Items.Add("VICTOR 4 500 FPD:  " + scr3);

                                //    scorerowid = checkifscoreexists("VICTOR 2");
                                //    if (scorerowid >= 0)
                                //        lstScores.Items[scorerowid] = "VICTOR 2:  " + scr4;
                                //    else 
                                //        lstScores.Items.Add("VICTOR 2:  " + scr4);
                                //}

                                //else if (lblScoringUsed_col.Text == "VICTOR 4 750 NEVER PAY")
                                //{
                                //    scorerowid = checkifscoreexists("VICTOR 4 750 FPD");
                                //    if (scorerowid >= 0)
                                //        lstScores.Items[scorerowid] = "VICTOR 4 750 FPD:  " + scr3;
                                //    else
                                //        lstScores.Items.Add("VICTOR 4 750 FPD:  " + scr3);

                                //    scorerowid = checkifscoreexists("VICTOR 2");
                                //    if (scorerowid >= 0)
                                //        lstScores.Items[scorerowid] = "VICTOR 2:  " + scr4;
                                //    else
                                //        lstScores.Items.Add("VICTOR 2:  " + scr4);
                                //}
                            }
                        }
                        else
                        {
                            lstScores.Items.Add(lblScoringUsed_row.Text + ":  " + scr1);
                            lstScores.Items.Add(lblScoringUsed_col.Text + ":  " + scr2);
                            if (lblScoringUsed_col.Text == "VICTOR 4 500 NEVER PAY")
                            {
                                lstScores.Items.Add("VICTOR 4 500 FPD:  " + scr3);
                                lstScores.Items.Add("VICTOR 2:  " + scr4);
                            }
                            else if (lblScoringUsed_col.Text == "VICTOR 4 750 NEVER PAY")
                            {
                                lstScores.Items.Add("VICTOR 4 750 FPD:  " + scr3);
                                lstScores.Items.Add("VICTOR 2:  " + scr4);
                            }

                        }




                        //if (lblScoringUsed_col.Text == "VICTOR 4 500 NEVER PAY")
                        //{
                        //    scorerowid = checkifscoreexists("VICTOR 4 500 FPD");
                        //    if (scorerowid >= 0)
                        //    {
                        //        DialogResult result1 = MessageBox.Show("Do you want to replace VICTOR 4 500 FPD score in the list?", "Confirmation", MessageBoxButtons.YesNoCancel);
                        //        if (result1 == DialogResult.Yes)
                        //            lstScores.Items[scorerowid] = "VICTOR 4 500 FPD:  " + scr3;
                        //    }
                        //    else
                        //    {
                        //        lstScores.Items.Add("VICTOR 4 500 FPD:  " + scr3);
                        //    }

                        //    scorerowid = checkifscoreexists("VICTOR 2");
                        //    if (scorerowid >= 0)
                        //    {
                        //        DialogResult result1 = MessageBox.Show("Do you want to replace VICTOR 2 score in the list?", "Confirmation", MessageBoxButtons.YesNoCancel);
                        //        if (result1 == DialogResult.Yes)
                        //            lstScores.Items[scorerowid] = "VICTOR 2:  " + scr4;
                        //    }
                        //    else
                        //    {
                        //        lstScores.Items.Add("VICTOR 2:  " + scr4);
                        //    }


                        //}
                        //else if (lblScoringUsed_col.Text == "VICTOR 4 750 NEVER PAY")
                        //{

                        //    scorerowid = checkifscoreexists("VICTOR 4 750 FPD");
                        //    if (scorerowid >= 0)
                        //    {
                        //        DialogResult result1 = MessageBox.Show("Do you want to replace VICTOR 4 750 FPD score in the list?", "Confirmation", MessageBoxButtons.YesNoCancel);
                        //        if (result1 == DialogResult.Yes)
                        //            lstScores.Items[scorerowid] = "VICTOR 4 750 FPD:  " + scr3;
                        //    }
                        //    else
                        //    {
                        //        lstScores.Items.Add("VICTOR 4 750 FPD:  " + scr3);
                        //    }

                        //    scorerowid = checkifscoreexists("VICTOR 2");
                        //    if (scorerowid >= 0)
                        //    {
                        //        DialogResult result1 = MessageBox.Show("Do you want to replace VICTOR 2 score in the list?", "Confirmation", MessageBoxButtons.YesNoCancel);
                        //        if (result1 == DialogResult.Yes)
                        //            lstScores.Items[scorerowid] = "VICTOR 2:  " + scr4;
                        //    }
                        //    else
                        //    {
                        //        lstScores.Items.Add("VICTOR 2:  " + scr4);
                        //    }
                        //}

                    }

                }
            }
        }


        private void cmdHideGroupAvailableVictor4_Click(object sender, EventArgs e)
        {
            grpAvailableVictor4Scores.Visible = false;
        }

        private void cmbSetFailedMetric_SelectedIndexChanged(object sender, EventArgs e)
        {

            DialogResult result1 = MessageBox.Show("Do you want to apply this filter ( " + cmbSetFailedMetric.Text + ")?", "Confirmation", MessageBoxButtons.YesNoCancel);
            if (result1 == DialogResult.Yes)
            {

                if (cmbSetFailedMetric.Text == "No Filter")
                {
                    dataGridViewAvailableVictor4.DataSource = bindingSource4;
                    return;
                }
                else
                    dataGridViewAvailableVictor4.DataSource = bindingSource4;

                BindingSource bs = (BindingSource)dataGridViewAvailableVictor4.DataSource; 
                DataTable tCxC = (DataTable) bs.DataSource;

                DataView dv;
                DataSet DS = new DataSet();
                dv = new DataView(tCxC, cmbSetFailedMetric.Text, "", DataViewRowState.CurrentRows);
                DS.Tables.Add(dv.ToTable());
                dataGridViewAvailableVictor4.DataSource = DS.Tables[0];

            }
            
        }

        private void dataGridViewAvailableVictor4_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void grpAvailableVictor4Scores_Enter(object sender, EventArgs e)
        {

        }

        private void cmdNewTestData_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Do you want to create new Test Data Details and clear the current setup?", "New Test Data", MessageBoxButtons.YesNo) == DialogResult.No)
                return;
            
            txtLocked = false;
            rtxtTestDataDetails.Text = "Generate TEST SSN Data Details:" + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "General Information:" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "First Name:  FRED" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Last Name:  JONES" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "SSN:  @ssn" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Campaign Type:  @CampaignType" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product:  @Product" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product Term ID:  @ProductTermID" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product Code:  @ProductCode" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product Pricing Strategy:  @ProductPricingStrategy" + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Decision Engine:" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Engine ID:  @EngineID" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Engine Description:  @EngineDesc" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Expected Result:  @ExpectedResult" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Expected Failed Metric:  @ExpectedFailedMetric" + Environment.NewLine  + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Template:" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "TemplateID:  @TemplateID" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Number of Generated Data:  @NumberOfGeneratedData" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "SSN's:  @MultiSSN" + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Scores:" + Environment.NewLine;

            
            FillcmbProductTestData();
            FillcmbTestDataEngineIDs();
            FillcmbEngine();
            FillcmbProduct();
            FillcmbMatrix();
            FillcmbScoreHeader();

            tabControl1.TabPages["tabPage1"].Enabled = true;
            tabControl1.TabPages["tabPage2"].Enabled = false;
            tabControl1.TabPages["tabPage3"].Enabled = false;
            tabControl1.SelectedTab = tabControl1.TabPages["tabPage1"];

            txtSSN.Text = "";
            txtFname.Text = "FRED";
            txtLname.Text = "JONES";
            cmbCampaignType.Text = "";
            lstScores.Items.Clear();
            cmbCVIScore.Text = "";
            txtTUNodeScore.Text = "";
            
            

                                        
        }

        private void cmdReuseDetails_Click(object sender, EventArgs e)
        {
            if (MessageBox.Show("Do you want to proceed re-using Test Data Details of the current setup?", "Re-use Test Data", MessageBoxButtons.YesNo) == DialogResult.No)
                return;

            tabControl1.TabPages["tabPage1"].Enabled = true;
            tabControl1.TabPages["tabPage2"].Enabled = false;
            tabControl1.TabPages["tabPage3"].Enabled = false;
            tabControl1.SelectedTab = tabControl1.TabPages["tabPage1"];

            txtLocked = false;
            rtxtTestDataDetails.Text = "Generate TEST SSN Data Details:" + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "General Information:" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "First Name:  FRED" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Last Name:  JONES" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "SSN:  @ssn" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Campaign Type:  @CampaignType" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product:  @Product" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product Term ID:  @ProductTermID" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product Code:  @ProductCode" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product Pricing Strategy:  @ProductPricingStrategy" + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Decision Engine:" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Engine ID:  @EngineID" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Engine Description:  @EngineDesc" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Expected Result:  @ExpectedResult" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Expected Failed Metric:  @ExpectedFailedMetric" + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Template:" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "TemplateID:  @TemplateID" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Number of Generated Data:  @NumberOfGeneratedData" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "SSN's:  @MultiSSN" + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Scores:" + Environment.NewLine;

            txtSSN.Text = "";
        }




        private void dataGridViewTestData_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            var gridCell_ProductName = dataGridViewTestData.Rows[e.RowIndex].Cells[0].Value;                         //ProductName
            var gridCell_Engine = dataGridViewTestData.Rows[e.RowIndex].Cells[1].Value;                              //Engine
            var gridCell_Reservation = dataGridViewTestData.Rows[e.RowIndex].Cells[3].Value;                         //Reservation
            var gridCell_SSN = dataGridViewTestData.Rows[e.RowIndex].Cells[4].Value;                                 //SSN
            var gridCell_ExpectedResult = dataGridViewTestData.Rows[e.RowIndex].Cells[5].Value;                      //Expected Result
            var gridCell_ExpectedFailedMetric = dataGridViewTestData.Rows[e.RowIndex].Cells[6].Value;                //Expected Failed Metric
            var gridCell_Product_Code = dataGridViewTestData.Rows[e.RowIndex].Cells[7].Value;                        //Product Code
            var gridCell_MatrixCode = dataGridViewTestData.Rows[e.RowIndex].Cells[8].Value;                          // Matrix Code
            var gridCell_CVIScore = dataGridViewTestData.Rows[e.RowIndex].Cells[9].Value;                            //CVI Score
            var gridCell_ScoreParam1Header = dataGridViewTestData.Rows[e.RowIndex].Cells[10].Value;                  //ScoreParam1Header
            var gridCell_ScoreParam1Value = dataGridViewTestData.Rows[e.RowIndex].Cells[11].Value;                   //ScoreParam1Value
            var gridCell_ScoreParam2Header = dataGridViewTestData.Rows[e.RowIndex].Cells[12].Value;                  //ScoreParam2Header
            var gridCell_ScoreParam2Value = dataGridViewTestData.Rows[e.RowIndex].Cells[13].Value;                   //ScoreParam2Value
            var gridCell_ScoreParam3Header = dataGridViewTestData.Rows[e.RowIndex].Cells[14].Value;                  //ScoreParam3Header
            var gridCell_ScoreParam3Value = dataGridViewTestData.Rows[e.RowIndex].Cells[15].Value;                   //ScoreParam3Value
            var gridCell_ScoreParam4Header = dataGridViewTestData.Rows[e.RowIndex].Cells[16].Value;                  //ScoreParam4Header
            var gridCell_ScoreParam4Value = dataGridViewTestData.Rows[e.RowIndex].Cells[17].Value;                   //ScoreParam4Value
            var gridCell_ScoreParam5Header = dataGridViewTestData.Rows[e.RowIndex].Cells[18].Value;                  //ScoreParam5Header
            var gridCell_ScoreParam5Value = dataGridViewTestData.Rows[e.RowIndex].Cells[19].Value;                   //ScoreParam5Value
            var gridCell_ScoreParam6Header = dataGridViewTestData.Rows[e.RowIndex].Cells[20].Value;                  //ScoreParam6Header
            var gridCell_ScoreParam6Value = dataGridViewTestData.Rows[e.RowIndex].Cells[21].Value;                   //ScoreParam6Value
            var gridCell_ScoreParam7Header = dataGridViewTestData.Rows[e.RowIndex].Cells[22].Value;                  //ScoreParam7Header
            var gridCell_ScoreParam7Value = dataGridViewTestData.Rows[e.RowIndex].Cells[23].Value;                   //ScoreParam7Value
            var gridCell_ScoreParam8Header = dataGridViewTestData.Rows[e.RowIndex].Cells[24].Value;                  //ScoreParam8Header
            var gridCell_ScoreParam8Value = dataGridViewTestData.Rows[e.RowIndex].Cells[25].Value;                   //ScoreParam8Value
            var gridCell_ScoreParam9Header = dataGridViewTestData.Rows[e.RowIndex].Cells[26].Value;                  //ScoreParam9Header
            var gridCell_ScoreParam9Value = dataGridViewTestData.Rows[e.RowIndex].Cells[27].Value;                   //ScoreParam9Value
            var gridCell_ScoreParam10Header = dataGridViewTestData.Rows[e.RowIndex].Cells[28].Value;                 //ScoreParam10Header
            var gridCell_ScoreParam10Value = dataGridViewTestData.Rows[e.RowIndex].Cells[29].Value;                  //ScoreParam10Value
            var gridCell_ScoreParam11Header = dataGridViewTestData.Rows[e.RowIndex].Cells[30].Value;                 //ScoreParam11Header
            var gridCell_ScoreParam11Value = dataGridViewTestData.Rows[e.RowIndex].Cells[31].Value;                  //ScoreParam11Value
            var gridCell_ScoreParam12Header = dataGridViewTestData.Rows[e.RowIndex].Cells[32].Value;                 //ScoreParam12Header
            var gridCell_ScoreParam12Value = dataGridViewTestData.Rows[e.RowIndex].Cells[33].Value;                  //ScoreParam12Value
            var gridCell_ScoreParam13Header = dataGridViewTestData.Rows[e.RowIndex].Cells[34].Value;                 //ScoreParam13Header
            var gridCell_ScoreParam13Value = dataGridViewTestData.Rows[e.RowIndex].Cells[35].Value;                  //ScoreParam13Value
            var gridCell_ScoreParam14Header = dataGridViewTestData.Rows[e.RowIndex].Cells[36].Value;                 //ScoreParam14Header
            var gridCell_ScoreParam14Value = dataGridViewTestData.Rows[e.RowIndex].Cells[37].Value;                  //ScoreParam14Value
            var gridCell_ScoreParam15Header = dataGridViewTestData.Rows[e.RowIndex].Cells[38].Value;                 //ScoreParam15Header
            var gridCell_ScoreParam15Value = dataGridViewTestData.Rows[e.RowIndex].Cells[39].Value;                  //ScoreParam15Value
            var gridCell_FirstName = dataGridViewTestData.Rows[e.RowIndex].Cells[40].Value;                          //FirstName
            var gridCell_LastName = dataGridViewTestData.Rows[e.RowIndex].Cells[41].Value;                          //LastName


            rtxtTestDataDetails.Text = "";
            rtxtTestDataDetails.Text = "Saved TEST SSN Data Details:" + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "General Information:" + Environment.NewLine;
            if (gridCell_Reservation.ToString() != "")
            {
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "First Name:  " + gridCell_FirstName.ToString() + Environment.NewLine;
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Last Name:  " + gridCell_LastName.ToString() + Environment.NewLine;
            }
            else
            {
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "First Name:  {User Defined}"  + Environment.NewLine;
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Last Name:  {User Defined}"  + Environment.NewLine;
            }

            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "SSN:  " + gridCell_SSN.ToString() + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Reservation Number:  " + gridCell_Reservation.ToString() + Environment.NewLine;
            if (gridCell_Reservation.ToString() == "")
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Campaign Type:  DM" + Environment.NewLine;
            else
                rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Campaign Type:  Internet" + Environment.NewLine;


            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product:  " + gridCell_ProductName.ToString()  + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Product Code:  " + gridCell_Product_Code.ToString() + Environment.NewLine + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Decision Engine:" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Engine ID:  " + gridCell_Engine.ToString() + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Expected Result:  " + gridCell_ExpectedResult.ToString()  + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Expected Failed Metric:  " + gridCell_ExpectedFailedMetric.ToString()  + Environment.NewLine + Environment.NewLine;

            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + "Scores:" + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam1Header +  ":" + gridCell_ScoreParam1Value + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam2Header + ":" + gridCell_ScoreParam2Value + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam3Header + ":" + gridCell_ScoreParam3Value + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam4Header + ":" + gridCell_ScoreParam4Value + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam5Header + ":" + gridCell_ScoreParam5Value + Environment.NewLine;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam6Header + ":" + gridCell_ScoreParam6Value + Environment.NewLine;
            if (gridCell_ScoreParam7Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam7Header + ":" + gridCell_ScoreParam7Value + Environment.NewLine;
            if (gridCell_ScoreParam8Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam8Header + ":" + gridCell_ScoreParam8Value + Environment.NewLine;
            if (gridCell_ScoreParam9Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam9Header + ":" + gridCell_ScoreParam9Value + Environment.NewLine;
            if (gridCell_ScoreParam10Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam10Header + ":" + gridCell_ScoreParam10Value + Environment.NewLine;
            if (gridCell_ScoreParam11Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam11Header + ":" + gridCell_ScoreParam11Value + Environment.NewLine;
            if (gridCell_ScoreParam12Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam12Header + ":" + gridCell_ScoreParam12Value + Environment.NewLine;
            if (gridCell_ScoreParam13Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam13Header + ":" + gridCell_ScoreParam13Value + Environment.NewLine;
            if (gridCell_ScoreParam14Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam14Header + ":" + gridCell_ScoreParam14Value + Environment.NewLine;
            if (gridCell_ScoreParam15Header.ToString() == "")
                return;
            rtxtTestDataDetails.Text = rtxtTestDataDetails.Text + gridCell_ScoreParam15Header + ":" + gridCell_ScoreParam15Value + Environment.NewLine;

        }
    }
}