using Oracle.ManagedDataAccess.Client;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Web;
using System.Web.Services;
using System.Xml;

/// <summary>
/// Summary description for Data_Operations
/// </summary>
[WebService(Namespace = "http://tempuri.org/")]
[WebServiceBinding(ConformsTo = WsiProfiles.BasicProfile1_1)]
// To allow this Web Service to be called from script, using ASP.NET AJAX, uncomment the following line. 
// [System.Web.Script.Services.ScriptService]
public class SAP_MES_DataExchange : System.Web.Services.WebService
{

    public SAP_MES_DataExchange()
    {

        //Uncomment the following line if using designed components 
        //InitializeComponent(); 
    }
    OracleConnection conerp;

    #region WebMethods

    [WebMethod]
    public Cls_Data_Return ConnectionCheck()
    {
        try
        {
            //string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
            string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
            conerp = new OracleConnection(constrerp);
            conerp.Open();

            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Success";
            retob.Message = "Connection Success";
            return retob;
        }
        catch (Exception ex)
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            conerp.Close();
            conerp.Dispose();
        }

    }

    [WebMethod]
    public Cls_Data_Return SyncMES003_MaterialCode(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        int? ORG_ID = null;
                        string ITEM_NO = null;
                        string NAME_T = null;
                        string NAME_J_T = null;
                        string UNIT = null;
                        string BOM_UNIT = null;
                        decimal? B_U = null;
                        string ITEM_TYPE = null;
                        string ITEM_MAJORTYPE = null;
                        string ITEM_MIDDLETYPE = null;
                        string VALID_DATE = null;
                        string UNVAL_DATE = null;
                        int? WKWY_ID = null;
                        string VEND_NO = null;
                        string COLUMN2 = null;
                        int? STATUS = null;
                        string GRT_DEPT = "22";
                        string GRT_USER = "22";
                        string LAST_USER = "22";
                        string LAST_DATE = null;
                        decimal? UNIT_WEIGHT = null;
                        string COLOR_NO = null;
                        string COLOR_NAME = null;
                        string FABRIC_WIDTH = null;
                        string INSERT_DATE = null;
                        string OLD_ITEM_NO = null;
                        string IS_SIZE = null;
                        string AD_ITEM_NO = null;
                        string THICKNESS_NO = null;
                        string BASE_MODE = null;
                        string CMPT_NO = null;
                        string material_specifications = null;
                        string Parent_item_no = null;
                        string IS_BATCH_MANAGEMENT = null;
                        string VEND_NO_PRD = null;
                        string MTART = null;
                        string ATTYP1 = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("WERKS"))
                                ORG_ID = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMAKT1"))
                                NAME_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMAKT2"))
                                NAME_J_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MEINS"))
                                UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AUSME"))
                                BOM_UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("B_U"))
                                B_U = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("MATKL"))
                                ITEM_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ITEM_MAJORTYPE"))
                                ITEM_MAJORTYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ITEM_MIDDLETYPE"))
                                ITEM_MIDDLETYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ERSDA"))
                                VALID_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UNVAL_DATE"))
                                UNVAL_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WKWY_ID"))
                                WKWY_ID = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZVENDOR"))
                                VEND_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCGFS"))
                                COLUMN2 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STATUS"))
                                STATUS = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("GRT_DEPT"))
                                GRT_DEPT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("GRT_USER"))
                                GRT_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_USER"))
                                LAST_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_DATE"))
                                LAST_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BRGEW"))
                                UNIT_WEIGHT = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("COLOR_NO"))
                                COLOR_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("COLOR_NAME"))
                                COLOR_NAME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZFK"))
                                FABRIC_WIDTH = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INSERT_DATE"))
                                INSERT_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZJLH"))
                                OLD_ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ATTYP"))
                                IS_SIZE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZKHLH"))
                                AD_ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZHD"))
                                THICKNESS_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZDD2"))
                                BASE_MODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCZ"))
                                CMPT_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZGG"))
                                material_specifications = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PARENT_ITEM_NO"))
                                Parent_item_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("XCHPF"))
                                IS_BATCH_MANAGEMENT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VEND_NO_PRD"))
                                VEND_NO_PRD = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MTART"))
                                MTART = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ATTYP1"))
                                ATTYP1 = dbNodes[c].InnerText;
                        }


                        string sql = "select * from bdm_rd_item where ITEM_NO='" + ITEM_NO + "'";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to WMS
                            sql = "UPDATE  bdm_rd_item set ORG_ID='" + ORG_ID + "',NAME_T='" + NAME_T + "',NAME_J_T='" + NAME_J_T + "',UNIT='" + UNIT + "'," +
                                  "BOM_UNIT='" + BOM_UNIT + "',B_U='" + B_U + "',ITEM_TYPE='" + ITEM_TYPE + "',ITEM_MAJORTYPE='" + ITEM_MAJORTYPE + "'," +
                                  "ITEM_MIDDLETYPE='" + ITEM_MIDDLETYPE + "',VALID_DATE = to_date('" + VALID_DATE + "','yyyy-mm-dd'),UNVAL_DATE=to_date('" + UNVAL_DATE + "','yyyy-mm-dd')," +
                                  "WKWY_ID='" + WKWY_ID + "',VEND_NO='" + VEND_NO + "',COLUMN2='" + COLUMN2 + "',STATUS='" + STATUS + "',GRT_DEPT='" + GRT_DEPT + "'," +
                                  "GRT_USER='" + GRT_USER + "',LAST_USER='" + LAST_USER + "',LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd'),UNIT_WEIGHT='" + UNIT_WEIGHT + "'," +
                                  "COLOR_NO='" + COLOR_NO + "',COLOR_NAME='" + COLOR_NAME + "',FABRIC_WIDTH='" + FABRIC_WIDTH + "',INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd')	," +
                                  "OLD_ITEM_NO='" + OLD_ITEM_NO + "',IS_SIZE='" + IS_SIZE + "',AD_ITEM_NO='" + AD_ITEM_NO + "',THICKNESS_NO='" + THICKNESS_NO + "'," +
                                  "BASE_MODE='" + BASE_MODE + "',CMPT_NO='" + CMPT_NO + "',material_specifications='" + material_specifications + "'," +
                                  "Parent_item_no='" + Parent_item_no + "',IS_BATCH_MANAGEMENT='" + IS_BATCH_MANAGEMENT + "',ITEM_NO1='-',VEND_NO_PRD='" + VEND_NO_PRD + "', KIND_TYPE='" + MTART + "'" +
                                  ", COLUMN1='" + ATTYP1 + "'  where ITEM_NO='" + ITEM_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to WMS
                            sql = "INSERT INTO bdm_rd_item(ORG_ID,ITEM_NO,NAME_T,NAME_J_T,UNIT,BOM_UNIT,B_U,ITEM_TYPE,ITEM_MAJORTYPE,ITEM_MIDDLETYPE,VALID_DATE," +
                                  "UNVAL_DATE,WKWY_ID,VEND_NO,COLUMN2,STATUS,GRT_DEPT,GRT_USER,LAST_USER,LAST_DATE,UNIT_WEIGHT,COLOR_NO,COLOR_NAME,FABRIC_WIDTH," +
                                  "INSERT_DATE,OLD_ITEM_NO,IS_SIZE,AD_ITEM_NO,THICKNESS_NO,BASE_MODE,CMPT_NO,material_specifications,Parent_item_no,ITEM_NO1,IS_BATCH_MANAGEMENT,VEND_NO_PRD, KIND_TYPE, COLUMN1) " +
                            "VALUES ('" + ORG_ID + "','" + ITEM_NO + "','" + NAME_T + "','" + NAME_J_T + "','" + UNIT + "','" + BOM_UNIT + "','" + B_U + "'," +
                                     "'" + ITEM_TYPE + "','" + ITEM_MAJORTYPE + "','" + ITEM_MIDDLETYPE + "',to_date('" + VALID_DATE + "','yyyy-mm-dd'),to_date('" + UNVAL_DATE + "','yyyy-mm-dd')," +
                                     "'" + WKWY_ID + "','" + VEND_NO + "','" + COLUMN2 + "','" + STATUS + "','" + GRT_DEPT + "','" + GRT_USER + "'," +
                                     "'" + LAST_USER + "',to_date('" + LAST_DATE + "','yyyy-mm-dd'),'" + UNIT_WEIGHT + "','" + COLOR_NO + "','" + COLOR_NAME + "'," +
                                     "'" + FABRIC_WIDTH + "',to_date('" + INSERT_DATE + "','yyyy-mm-dd')	,'" + OLD_ITEM_NO + "','" + IS_SIZE + "','" + AD_ITEM_NO + "'," +
                                     "'" + THICKNESS_NO + "','" + BASE_MODE + "','" + CMPT_NO + "','" + material_specifications + "','" + Parent_item_no + "','-','" + IS_BATCH_MANAGEMENT + "','" + VEND_NO_PRD + "','" + MTART + "','" + ATTYP1 + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES004_SupplierInfo(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {


                        int? ID = Convert.ToInt32(DateTime.Now.ToString("HHmmssffff"));
                        string suppliers_code = null;
                        string suppliers_name = null;
                        string phone = null;
                        string zip_code = null;
                        string address = null;
                        string note = null;
                        string udf01 = null;

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("LIFNR"))
                                suppliers_code = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("NAME2"))
                                suppliers_name = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("TELF1"))
                                phone = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PSTLZ"))
                                zip_code = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ADRNR"))
                                address = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTEXT"))
                                note = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCGFS"))
                                udf01 = dbNodes[c].InnerText;
                        }


                        string sql = "select * from BASE003M where suppliers_code='" + suppliers_code + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  BASE003M set suppliers_name='" + suppliers_name + "',phone='" + phone + "',zip_code='" + zip_code + "',address='" + address + "',note='" + note + "',udf01='" + udf01 + "' where suppliers_code='" + suppliers_code + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO BASE003M(ID,suppliers_code,suppliers_name,phone,zip_code,address,note,udf01) " +
                            "VALUES ('" + ID + "','" + suppliers_code + "','" + suppliers_name + "','" + phone + "','" + zip_code + "','" + address + "','" + note + "','" + udf01 + "' )"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES005_ArticleInfo(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {

                        string PROD_NO = null;
                        string NAME_S = null;
                        string NAME_T = null;
                        string NAME_E = null;
                        string COLOR_WAY = null;
                        string MATERIAL_WAY = null;
                        string UNIT = null;
                        string SEG_NO = null;
                        string SHOE_NO = null;
                        string SIZE_TYPE = null;
                        string MOLD_NO = null;
                        int? STATUS = null;
                        string GRT_DEPT = null;
                        string GRT_USER = null;
                        string LAST_USER = null;
                        string LAST_DATE = null;
                        string LAST_NO = null;
                        string CUT_NO = null;
                        decimal? UNIT_WEIGHT = null;
                        string DEVELOP_TYPE = null;
                        string DEVELOP_SEASON = null;
                        string PRODUCT_MONTH = null;
                        string BOTTOM_NEW = null;
                        string VAMP_NEW = null;
                        string IS_SIZE = "Y";
                        string AD_ITEM_NO = null;
                        string AUTO_STITCHING_PZ = null;
                        string SHOE_LAST_NEW = null;
                        string BLACK_BOX_PZ = null;
                        string PRODUCT_ID = null;
                        string COL2 = null;//开发方式描述
                        string COL3 = null; //开发类型描述
                        string TEST_LEVEL = null; //Test Level
                        string COL1 = null; //F / C(CW)(K)
                        string CWA_DATE = null;//签CWA日期
                        string BOM_DATE = null;//BOM冻结日期
                        string USER_FDD = null;//FDD
                        string USER_TECHNICAL = null;//技术鞋型负责人
                        string USER_SECTION = null;//开发课长
                        string USER_MASTER_EDITOR = null;//主版师
                        string COLORWAY_NO = null;

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("MATNR"))
                                PROD_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMAKT1"))
                                NAME_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMAKT2"))
                                NAME_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMAKT5"))
                                NAME_E = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCOLOR"))
                                COLORWAY_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_WAY"))
                                MATERIAL_WAY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MEINS"))
                                UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZXB"))
                                SEG_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZXL"))
                                SHOE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTZ"))
                                SIZE_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZDD"))
                                MOLD_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZZT"))
                                STATUS = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("GRT_DEPT"))
                                GRT_DEPT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ERNAM"))
                                GRT_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AENAM"))
                                LAST_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAEDA"))
                                LAST_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZXT"))
                                LAST_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZDD2"))
                                CUT_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UNIT_WEIGHT"))
                                UNIT_WEIGHT = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZLX"))
                                DEVELOP_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZJJ"))
                                DEVELOP_SEASON = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZYF"))
                                PRODUCT_MONTH = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZXDD"))
                                BOTTOM_NEW = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZXXM"))
                                VAMP_NEW = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AD_ITEM_NO"))
                                AD_ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZDNZC"))
                                AUTO_STITCHING_PZ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZXXT"))
                                SHOE_LAST_NEW = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZHHZX"))
                                BLACK_BOX_PZ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("COL2"))
                                COL2 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("COL3"))
                                COL3 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("TEST_LEVEL"))
                                TEST_LEVEL = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("COL1"))
                                COL1 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CWA_DATE"))
                                CWA_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BOM_DATE"))
                                BOM_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("USER_FDD"))
                                USER_FDD = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZJSXXFZR"))
                                USER_TECHNICAL = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZKZ"))
                                USER_SECTION = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZZBS"))
                                USER_MASTER_EDITOR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCOLOR_NM"))
                                COLOR_WAY = dbNodes[c].InnerText;

                        }


                        string sql = "select * from bdm_rd_prod where PROD_NO='" + PROD_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  bdm_rd_prod set PROD_NO='" + PROD_NO + "', NAME_S='" + NAME_S + "', NAME_T='" + NAME_T + "', NAME_E='" + NAME_E + "', COLOR_WAY='" + COLOR_WAY + "', MATERIAL_WAY='" + MATERIAL_WAY + "', UNIT='" + UNIT + "', SEG_NO='" + SEG_NO + "', SHOE_NO='" + SHOE_NO + "', SIZE_TYPE='" + SIZE_TYPE + "', MOLD_NO='" + MOLD_NO + "', STATUS='" + STATUS + "', GRT_DEPT='" + GRT_DEPT + "', GRT_USER='" + GRT_USER + "', LAST_USER='" + LAST_USER + "', LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd'), LAST_NO='" + LAST_NO + "', CUT_NO='" + CUT_NO + "',UNIT_WEIGHT='" + UNIT_WEIGHT + "', DEVELOP_TYPE='" + DEVELOP_TYPE + "', DEVELOP_SEASON='" + DEVELOP_SEASON + "', PRODUCT_MONTH='" + PRODUCT_MONTH + "', BOTTOM_NEW='" + BOTTOM_NEW + "', VAMP_NEW='" + VAMP_NEW + "', IS_SIZE='" + IS_SIZE + "', AD_ITEM_NO='" + AD_ITEM_NO + "', AUTO_STITCHING_PZ='" + AUTO_STITCHING_PZ + "', SHOE_LAST_NEW='" + SHOE_LAST_NEW + "', BLACK_BOX_PZ='" + BLACK_BOX_PZ + "', PRODUCT_ID='" + PRODUCT_ID + "',COL2='" + COL2 + "',COL3='" + COL3 + "',TEST_LEVEL='" + TEST_LEVEL + "', COL1='" + COL1 + "',CWA_DATE=to_date('" + CWA_DATE + "','yyyy-mm-dd'),BOM_DATE=to_date('" + BOM_DATE + "','yyyy-mm-dd'),USER_FDD='" + USER_FDD + "',USER_TECHNICAL='" + USER_TECHNICAL + "',USER_SECTION='" + USER_SECTION + "',USER_MASTER_EDITOR='" + USER_MASTER_EDITOR + "',COLORWAY_NO='" + COLORWAY_NO + "' where PROD_NO='" + PROD_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            sql = "INSERT INTO bdm_rd_prod(ORG_ID,PROD_NO, NAME_S, NAME_T, NAME_E, COLOR_WAY, MATERIAL_WAY, UNIT, SEG_NO, SHOE_NO, SIZE_TYPE," +
                                " MOLD_NO, STATUS, GRT_DEPT, GRT_USER, LAST_USER, LAST_DATE, LAST_NO, CUT_NO, UNIT_WEIGHT, DEVELOP_TYPE, DEVELOP_SEASON, PRODUCT_MONTH," +
                                " BOTTOM_NEW, VAMP_NEW, IS_SIZE, AD_ITEM_NO, AUTO_STITCHING_PZ, SHOE_LAST_NEW, BLACK_BOX_PZ, PRODUCT_ID,col2,col3,TEST_LEVEL,COL1,CWA_DATE,BOM_DATE,USER_FDD,USER_TECHNICAL,USER_SECTION,USER_MASTER_EDITOR,COLORWAY_NO) " +
                            "VALUES ('200','" + PROD_NO + "', '" + NAME_S + "','" + NAME_T + "','" + NAME_E + "','" + COLOR_WAY + "','" + MATERIAL_WAY + "','" + UNIT + "'," +
                            "'" + SEG_NO + "','" + SHOE_NO + "','" + SIZE_TYPE + "','" + MOLD_NO + "','" + STATUS + "','" + GRT_DEPT + "','" + GRT_USER + "'," +
                            "'" + LAST_USER + "',to_date('" + LAST_DATE + "','yyyy-mm-dd'),'" + LAST_NO + "','" + CUT_NO + "','" + UNIT_WEIGHT + "','" + DEVELOP_TYPE + "'," +
                            "'" + DEVELOP_SEASON + "','" + PRODUCT_MONTH + "','" + BOTTOM_NEW + "','" + VAMP_NEW + "','" + IS_SIZE + "','" + AD_ITEM_NO + "'," +
                            "'" + AUTO_STITCHING_PZ + "','" + SHOE_LAST_NEW + "','" + BLACK_BOX_PZ + "','" + PRODUCT_ID + "','" + COL2 + "','" + COL3 + "','" + TEST_LEVEL + "','" + COL1 + "',to_date('" + CWA_DATE + "','yyyy-mm-dd'),to_date('" + BOM_DATE + "','yyyy-mm-dd'),'" + USER_FDD + "','" + USER_TECHNICAL + "','" + USER_SECTION + "','" + USER_MASTER_EDITOR + "','" + COLORWAY_NO + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES006_ModelInfo(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {

                        string SHOE_NO = null;
                        string NAME_S = null;
                        string NAME_T = null;
                        string NAME_E = null;
                        string SIZE_TYPE = null;
                        string BASE_SIZENO = null;
                        int? STATUS = null;
                        string GRT_DEPT = null;
                        string GRT_USER = null;
                        string LAST_USER = null;
                        string LAST_DATE = null;
                        string INSERT_DATE = null;
                        string STYLE_SEQ = null;



                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("MATNR"))
                                SHOE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMAKT1"))
                                NAME_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMAKT2"))
                                NAME_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMAKT5"))
                                NAME_E = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SIZE_TYPE"))
                                SIZE_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZJBM"))
                                BASE_SIZENO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZZT"))
                                STATUS = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("GRT_DEPT"))
                                GRT_DEPT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ERNAM"))
                                GRT_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AENAM"))
                                LAST_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAEDA"))
                                LAST_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ERSDA"))
                                INSERT_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STYLE_SEQ"))
                                STYLE_SEQ = dbNodes[c].InnerText;
                        }


                        string sql = "select * from bdm_rd_style where ORG_ID='200' and SHOE_NO='" + SHOE_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  bdm_rd_style set SHOE_NO='" + SHOE_NO + "', NAME_S='" + NAME_S + "', NAME_T='" + NAME_T + "', NAME_E='" + NAME_E + "', SIZE_TYPE='" + SIZE_TYPE + "', BASE_SIZENO='" + BASE_SIZENO + "', STATUS='" + STATUS + "', GRT_DEPT='" + GRT_DEPT + "', GRT_USER='" + GRT_USER + "', LAST_USER='" + LAST_USER + "', LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd'), INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd'), STYLE_SEQ='" + STYLE_SEQ + "' where ORG_ID='200' and SHOE_NO='" + SHOE_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO bdm_rd_style(ORG_ID,SHOE_NO, NAME_S, NAME_T, NAME_E, SIZE_TYPE, BASE_SIZENO, STATUS, GRT_DEPT, GRT_USER, LAST_USER, LAST_DATE, INSERT_DATE, STYLE_SEQ) " +
                            "VALUES ('200','" + SHOE_NO + "', '" + NAME_S + "','" + NAME_T + "','" + NAME_E + "','" + SIZE_TYPE + "','" + BASE_SIZENO + "','" + STATUS + "','" + GRT_DEPT + "','" + GRT_USER + "','" + LAST_USER + "',to_date('" + LAST_DATE + "','yyyy-mm-dd'),to_date('" + INSERT_DATE + "','yyyy-mm-dd'),'" + STYLE_SEQ + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES007_WorkCenter(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        int? ID = Convert.ToInt32(DateTime.Now.ToString("HHmmssffff"));
                        string org = null;
                        string productionline_no = null;
                        string IsReport = null;
                        string process_no = null;
                        string CostCenter_code = null;
                        string createby = null;
                        string createdate = null;
                        string createtime = null;
                        string productionline_name = null;

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("WERKS"))
                                org = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ARBPL"))
                                productionline_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VERAN"))
                                IsReport = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KTSCH"))
                                process_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KOSTL"))
                                CostCenter_code = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UNAME"))
                                createby = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATEDATE"))
                                createdate = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATETIME"))
                                createtime = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PRODUCTIONLINE_NAME"))
                                productionline_name = dbNodes[c].InnerText;
                        }


                        string sql = "select * from BASE016M where PRODUCTIONLINE_NO='" + productionline_no + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  BASE016M set org='" + org + "', productionline_no='" + productionline_no + "', IsReport='" + IsReport + "', process_no='" + process_no + "', CostCenter_code='" + CostCenter_code + "', createby='" + createby + "', createdate=to_date('" + createdate + "','yyyy-mm-dd'), createtime='" + createtime + "', productionline_name='" + productionline_name + "' where productionline_no='" + productionline_no + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO BASE016M(ID,org, productionline_no, IsReport, process_no, CostCenter_code, createby, createdate, createtime, productionline_name) " +
                            "VALUES ('" + ID + "', '" + org + "','" + productionline_no + "','" + IsReport + "','" + process_no + "','" + CostCenter_code + "','" + createby + "','" + createdate + "','" + createtime + "','" + productionline_name + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES008_ProcessDetail(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string PROCEDURE_NO = null;
                        string PROCEDURE_NAME = null;
                        string PROCEDURE_DESCRIPTION = null;
                        string UDF01 = "-";
                        string UDF02 = "-";
                        string UDF03 = "-";
                        string UDF05 = "-";

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("VLSCH"))
                                PROCEDURE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("TXT"))
                                PROCEDURE_NAME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PROCEDURE_DESCRIPTION"))
                                PROCEDURE_DESCRIPTION = dbNodes[c].InnerText;

                        }

                        string sql = "select * from base025m where PROCEDURE_NO='" + PROCEDURE_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  base025m set PROCEDURE_NO='" + PROCEDURE_NO + "', PROCEDURE_NAME='" + PROCEDURE_NAME + "', PROCEDURE_DESCRIPTION='" + PROCEDURE_DESCRIPTION + "' where PROCEDURE_NO='" + PROCEDURE_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO base025m(PROCEDURE_NO, PROCEDURE_NAME,PROCEDURE_DESCRIPTION,UDF01,UDF02,UDF03,UDF05) " +
                            "VALUES ('" + PROCEDURE_NO + "', '" + PROCEDURE_NAME + "', '" + PROCEDURE_DESCRIPTION + "', '" + UDF01 + "', '" + UDF02 + "', '" + UDF03 + "', '" + UDF05 + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES009_Component(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string ORG_ID = "200";
                        string PART_NO = null;
                        string NAME_T = null;
                        string NAME_E = null;
                        string ROUT_NO = null;
                        string GRT_USER = null;
                        string LAST_USER = null;
                        string LAST_DATE = null;
                        string INSERT_DATE = null;

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("ZEZPNO"))
                                PART_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPTNM"))
                                NAME_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPTNME"))
                                NAME_E = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZROUT"))
                                ROUT_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZERNAM"))
                                GRT_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZLTNAM"))
                                LAST_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZLTDAT"))
                                LAST_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZRESDAT"))
                                INSERT_DATE = dbNodes[c].InnerText;

                        }

                        string sql = "select * from bdm_rd_part where ORG_ID='" + ORG_ID + "' and PART_NO='" + PART_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  bdm_rd_part set PART_NO='" + PART_NO + "', NAME_T='" + NAME_T + "', NAME_E='" + NAME_E + "', ROUT_NO='" + ROUT_NO + "', GRT_USER='" + GRT_USER + "', LAST_USER='" + LAST_USER + "', LAST_DATE=to_date( '" + LAST_DATE + "','yyyy-mm-dd'), INSERT_DATE=to_date( '" + INSERT_DATE + "','yyyy-mm-dd') where ORG_ID='" + ORG_ID + "' and PART_NO='" + PART_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO bdm_rd_part(ORG_ID, PART_NO, NAME_T,NAME_E,ROUT_NO,GRT_USER,LAST_USER,LAST_DATE,INSERT_DATE) " +
                            "VALUES ('" + ORG_ID + "', '" + PART_NO + "', '" + NAME_T + "', '" + NAME_E + "', '" + ROUT_NO + "', '" + GRT_USER + "', '" + LAST_USER + "',to_date( '" + LAST_DATE + "','yyyy-mm-dd'),to_date( '" + INSERT_DATE + "','yyyy-mm-dd') )"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES010_BOM_MasterData(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        Dictionary<string, string> bom = new Dictionary<string, string>();
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string ORG_ID = null;
                        string BOM_VER = null;
                        string PROD_NO = null;
                        string MATERIAL_NO = null;
                        string STAGE = null;
                        string STATUS = null;
                        string GRT_USER = null;
                        string LAST_USER = null;
                        string LAST_DATE = null;
                        string INSERT_DATE = null;
                        string BOM_NO = null;
                        string BOM_TYPE = "-";
                        string VER_TYPE = "1";
                        string ITEM_TYPE = "_";


                        //string ORG_ID = null;
                        //string BOM_NO = null;
                        string BOM_ALT = null;
                        string SUBMATERIAL_NO = null;
                        string PART_NO = null;
                        string ITEM_SEQ = null;
                        string BOM_SEQ = null;
                        string ROUT_NO = null;
                        string BOM_UNIT = null;
                        string LOSS = null;
                        string UNIT_QTY = null;




                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("ORG_ID"))
                                ORG_ID = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BOM_VER"))
                                BOM_VER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PROD_NO"))
                                PROD_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_NO"))
                                MATERIAL_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STAGE"))
                                STAGE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STATUS"))
                                STATUS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("GRT_USER"))
                                GRT_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_USER"))
                                LAST_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_DATE"))
                                LAST_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INSERT_DATE"))
                                INSERT_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BOM_NO"))
                                BOM_NO = dbNodes[c].InnerText;


                            else if (dbNodes[c].Name.Equals("BOM_ALT"))
                                BOM_ALT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SUBMATERIAL_NO"))
                                SUBMATERIAL_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PART_NO"))
                                PART_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ITEM_SEQ"))
                                ITEM_SEQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BOM_SEQ"))
                                BOM_SEQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ROUT_NO"))
                                ROUT_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BOM_UNIT"))
                                BOM_UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LOSS"))
                                LOSS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UNIT_QTY"))
                                UNIT_QTY = dbNodes[c].InnerText;

                        }


                        //判断字典是否已经存在,如果存在直接insert，不存在则add key，删除以前信息，在insert资料
                        if (bom.ContainsValue(string.Format("{0},{1},{2},{3}", ORG_ID, PROD_NO, BOM_VER, BOM_NO)) == false)
                        {
                            string sqlM = string.Format(@"delete from BDM_RD_BOM_M where ORG_ID='{0}' and PROD_NO='{1}' and BOM_VER='{2}' and BOM_NO='{3}'", ORG_ID, PROD_NO, BOM_VER, BOM_NO);
                            OracleCommand cmdM = new OracleCommand(sqlM, conMES);
                            cmdM = new OracleCommand(sqlM, conMES);
                            cmdM.CommandType = CommandType.Text;
                            cmdM.ExecuteNonQuery();

                            string sqlD = string.Format(@"delete from BDM_RD_BOM_ITEM where ORG_ID='{0}' and PROD_NO='{1}' and BOM_VER='{2}' and BOM_NO='{3}'", ORG_ID, PROD_NO, BOM_VER, BOM_NO);
                            OracleCommand cmdD = new OracleCommand(sqlD, conMES);
                            cmdD = new OracleCommand(sqlD, conMES);
                            cmdD.CommandType = CommandType.Text;
                            cmdD.ExecuteNonQuery();

                            bom.Add(string.Format("{0},{1},{2},{3}", ORG_ID, PROD_NO, BOM_VER, BOM_NO), string.Format("{0},{1},{2},{3}", ORG_ID, PROD_NO, BOM_VER, BOM_NO));
                        }


                        string sql = "select * from bdm_rd_bom_m where ORG_ID='" + ORG_ID + "' and PROD_NO='" + PROD_NO + "' and BOM_VER='" + BOM_VER + "' and BOM_NO='" + BOM_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  bdm_rd_bom_m set  MATERIAL_NO='" + MATERIAL_NO + "',STAGE='" + STAGE + "',STATUS='" + STATUS + "',GRT_USER='" + GRT_USER + "',LAST_USER='" + LAST_USER + "',LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd'),INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd'),BOM_TYPE='" + BOM_TYPE + "',VER_TYPE='" + VER_TYPE + "' where ORG_ID='" + ORG_ID + "' and PROD_NO='" + PROD_NO + "' and BOM_VER='" + BOM_VER + "' and BOM_NO='" + BOM_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO bdm_rd_bom_m(ORG_ID,BOM_VER,material_no,stage,STATUS,GRT_USER,LAST_USER,LAST_DATE,INSERT_DATE,BOM_NO,PROD_NO,BOM_TYPE,VER_TYPE) " +
                            "VALUES ('" + ORG_ID + "', '" + BOM_VER + "', '" + MATERIAL_NO + "', '" + STAGE + "', '" + STATUS + "', '" + GRT_USER + "','" + LAST_USER + "',to_date('" + LAST_DATE + "','yyyy-mm-dd'),to_date('" + INSERT_DATE + "','yyyy-mm-dd'),'" + BOM_NO + "','" + PROD_NO + "','" + BOM_TYPE + "','" + VER_TYPE + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                        sql = "select * from bdm_rd_bom_item where ORG_ID='" + ORG_ID + "' and PROD_NO='" + PROD_NO + "' and  BOM_TYPE='" + BOM_TYPE + "' and BOM_VER='" + BOM_VER + "' and  ITEM_SEQ='" + ITEM_SEQ + "' and  BOM_NO='" + BOM_NO + "'";

                        cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        da = new OracleDataAdapter(cmd);

                        dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  bdm_rd_bom_item set BOM_SEQ='" + BOM_SEQ + "',PART_NO='" + PART_NO + "', BOM_NO='" + BOM_NO + "',BOM_ALT='" + BOM_ALT + "',SUBMATERIAL_NO='" + SUBMATERIAL_NO + "',ROUT_NO='" + ROUT_NO + "',BOM_UNIT='" + BOM_UNIT + "',LOSS='" + LOSS + "',UNIT_QTY='" + UNIT_QTY + "',ITEM_TYPE='" + ITEM_TYPE + "' where ORG_ID='" + ORG_ID + "' and PROD_NO='" + PROD_NO + "' and  BOM_TYPE='" + BOM_TYPE + "' and BOM_VER='" + BOM_VER + "' and  ITEM_SEQ='" + ITEM_SEQ + "' and  BOM_NO='" + BOM_NO + "'";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO bdm_rd_bom_item(ORG_ID,BOM_NO,BOM_ALT,submaterial_no,PART_NO,ITEM_SEQ,BOM_SEQ,ROUT_NO,BOM_UNIT,LOSS,UNIT_QTY,PROD_NO,BOM_TYPE,BOM_VER,ITEM_TYPE) " +
                            "VALUES ('" + ORG_ID + "', '" + BOM_NO + "', '" + BOM_ALT + "', '" + SUBMATERIAL_NO + "', '" + PART_NO + "','" + ITEM_SEQ + "', '" + BOM_SEQ + "','" + ROUT_NO + "','" + BOM_UNIT + "','" + LOSS + "','" + UNIT_QTY + "','" + PROD_NO + "','" + BOM_TYPE + "','" + BOM_VER + "','" + ITEM_TYPE + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES011_TreatmentRouteMaster(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        int? ORG_ID = null;
                        string VERSION_M = null;
                        string STATUS = null;
                        string GRT_USER = null;
                        string GRT_DATE = null;
                        string LAST_USER = null;
                        string LAST_DATE = null;
                        string MATERIALS_NO = null;
                        string UDF01 = null;

                        string ROUTE_NO_T = null;
                        string VERSION_T = null;
                        string PROSS_NO = null;
                        string PROSS_NAME = null;
                        string SORT_T = null;
                        string SUN_PROSS_NO = null;
                        int? LEAD_DATE = null;
                        string CONTROL_NO = null;
                        string WORK_HOUSER = null;
                        string WORKHOUSE_UNITS = null;
                        string DESCRIPTION = null;
                        string NEXT_PROSS = null;


                        string ROUTE_NO_I = null;
                        string VERSION_I = null;
                        string SORT_I = null;
                        string SUBPROCESS_NO = null;
                        string BOM_NO = null;
                        string BOM_VER = null;
                        string BOM_CODE = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("ORG_ID"))
                                ORG_ID = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("VERSION_M"))
                                VERSION_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STATUS"))
                                STATUS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("GRT_USER"))
                                GRT_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("GRT_DATE"))
                                GRT_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_USER"))
                                LAST_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_DATE"))
                                LAST_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIALS_NO"))
                                MATERIALS_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF01"))
                                UDF01 = dbNodes[c].InnerText;


                            else if (dbNodes[c].Name.Equals("ROUTE_NO_T"))
                                ROUTE_NO_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VERSION_T"))
                                VERSION_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PROSS_NO"))
                                PROSS_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PROSS_NAME"))
                                PROSS_NAME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SORT_T"))
                                SORT_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SUN_PROSS_NO"))
                            {
                                if (dbNodes[c].InnerText == "" || dbNodes[c].InnerText == null)
                                    SUN_PROSS_NO = SORT_T;
                                else
                                    SUN_PROSS_NO = dbNodes[c].InnerText;
                            }
                            else if (dbNodes[c].Name.Equals("LEAD_DATE"))
                                LEAD_DATE = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("CONTROL_NO"))
                                CONTROL_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WORK_HOUSER"))
                                WORK_HOUSER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WORKHOUSE_UNITS"))
                                WORKHOUSE_UNITS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DESCRIPTION"))
                                DESCRIPTION = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("NEXT_PROSS"))
                                NEXT_PROSS = dbNodes[c].InnerText;


                            else if (dbNodes[c].Name.Equals("ROUTE_NO_I"))
                                ROUTE_NO_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VERSION_I"))
                                VERSION_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SORT_I"))
                                SORT_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SUBPROCESS_NO"))
                            {
                                if (dbNodes[c].InnerText == "" || dbNodes[c].InnerText == null)
                                    SUBPROCESS_NO = SORT_I;
                                else
                                    SUBPROCESS_NO = dbNodes[c].InnerText;
                            }
                            else if (dbNodes[c].Name.Equals("BOM_NO"))
                                BOM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BOM_VER"))
                                BOM_VER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BOM_CODE"))
                                BOM_CODE = dbNodes[c].InnerText;

                        }


                        string sql = "select * from sap_route_master where VERSION='" + VERSION_M + "' and ORG_ID='" + ORG_ID + "' and  UDF01='" + UDF01 + "' and  MATERIALS_NO='" + MATERIALS_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  sap_route_master set STATUS='" + STATUS + "',GRT_USER='" + GRT_USER + "'," +
                                "" + "GRT_DATE=to_date('" + GRT_DATE + "','yyyy-mm-dd'),LAST_USER='" + LAST_USER + "',LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd'),Materials_No='" + MATERIALS_NO + "'  where VERSION='" + VERSION_M + "' and ORG_ID='" + ORG_ID + "' and  UDF01='" + UDF01 + "' and  MATERIALS_NO='" + MATERIALS_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO sap_route_master(ORG_ID,VERSION,STATUS,GRT_USER,GRT_DATE,LAST_USER,LAST_DATE,Materials_No,UDF01) " +
                                   "VALUES ('" + ORG_ID + "','" + VERSION_M + "','" + STATUS + "','" + GRT_USER + "',to_date('" + GRT_DATE + "','yyyy-mm-dd')," +
                                   "'" + LAST_USER + "',to_date('" + LAST_DATE + "','yyyy-mm-dd'),'" + MATERIALS_NO + "','" + UDF01 + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                        sql = "select * from sap_route_master_task where ROUTE_NO='" + ROUTE_NO_T + "' and VERSION='" + VERSION_T + "' and SORT='" + SORT_T + "' and SUN_PROSS_NO='" + SUN_PROSS_NO + "' and MATERIALS_NO='" + MATERIALS_NO + "' ";

                        cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        da = new OracleDataAdapter(cmd);

                        dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  sap_route_master_task set PROSS_NO='" + PROSS_NO + "'," +
                                "" + "PROSS_NAME='" + PROSS_NAME + "',LEAD_DATE='" + LEAD_DATE + "'" +
                                ",CONTROL_NO='" + CONTROL_NO + "',WORK_HOUSER='" + WORK_HOUSER + "',WORKHOUSE_UNITS='" + WORKHOUSE_UNITS + "'," +
                                "DESCRIPTION='" + DESCRIPTION + "',NEXT_PROSS='" + NEXT_PROSS + "' where ROUTE_NO='" + ROUTE_NO_T + "' and VERSION='" + VERSION_T + "' and SORT='" + SORT_T + "' and SUN_PROSS_NO='" + SUN_PROSS_NO + "' and MATERIALS_NO='" + MATERIALS_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO sap_route_master_task(ROUTE_NO,VERSION,PROSS_NO,PROSS_NAME,SORT,SUN_PROSS_NO,LEAD_DATE,Control_No,WORK_HOUSER," +
                                  "WorkHouse_Units,Description,NEXT_PROSS,MATERIALS_NO) " +
                                   "VALUES ('" + ROUTE_NO_T + "','" + VERSION_T + "','" + PROSS_NO + "','" + PROSS_NAME + "','" + SORT_T + "'," +
                                   "'" + SUN_PROSS_NO + "','" + LEAD_DATE + "','" + CONTROL_NO + "','" + WORK_HOUSER + "','" + WORKHOUSE_UNITS + "'," +
                                   "'" + DESCRIPTION + "','" + NEXT_PROSS + "','" + MATERIALS_NO + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }



                        if (ROUTE_NO_I == null || ROUTE_NO_I == "")
                        {

                        }
                        else
                        {
                            sql = "select * from sap_route_master_item where ROUTE_NO='" + ROUTE_NO_I + "' and VERSION='" + VERSION_I + "' and SORT='" + SORT_I + "' and SUN_PROSS_NO='" + SUN_PROSS_NO + "' and BOM_NO='" + BOM_NO + "' and  BOM_VER='" + BOM_VER + "' ";

                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;

                            da = new OracleDataAdapter(cmd);

                            dtcheck = new DataTable();

                            da.Fill(dtcheck);

                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to MES
                                sql = "UPDATE  sap_route_master_item set BOM_CODE='" + BOM_CODE + "' where ROUTE_NO='" + ROUTE_NO_I + "' and VERSION='" + VERSION_I + "' and SORT='" + SORT_I + "' and SUN_PROSS_NO='" + SUN_PROSS_NO + "' and BOM_NO='" + BOM_NO + "' and  BOM_VER='" + BOM_VER + "' ";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to MES
                                sql = "INSERT INTO sap_route_master_item(Route_no,VERSION,SORT,SUN_PROSS_NO,BOM_NO,BOM_VER,BOM_CODE) " +
                                       "VALUES ('" + ROUTE_NO_I + "','" + VERSION_I + "','" + SORT_I + "','" + SUN_PROSS_NO + "','" + BOM_NO + "','" + BOM_VER + "','" + BOM_CODE + "')"; // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }
                        }
                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    //[WebMethod]
    //public Cls_Data_Return SyncMES012_Sales_order_information(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        //string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
    //        if (parentNode.Count > 0)
    //        {
    //            //IsValidXML = true;
    //            conMES.Open();
    //            objTrans = conMES.BeginTransaction();

    //            for (int p = 0; p < parentNode.Count; p++)
    //            {
    //                dbNodes = parentNode[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //bdm_se_order_master Table fields
    //                    int? ORG_ID_M = null;
    //                    string SE_ID_M = null;
    //                    string WORKORDER_NO_M = null;
    //                    int? SE_VER_M = null;
    //                    string SE_TYPE_M = null;
    //                    string SE_MARK_M = null;
    //                    string SE_CUSTID_M = null;
    //                    string PAY_CUSTID_M = null;
    //                    string ACC_CUSTID_M = null;
    //                    string MER_PO_M = null;
    //                    string SE_DAY_M = null;
    //                    string PROD_TYPE_M = null;
    //                    string PAY_NO_M = null;
    //                    string SEND_MODE_M = null;
    //                    string SEND_ADDR_M = null;
    //                    string NOTE_M = null;
    //                    int? STATUS_M = 7;
    //                    string GRT_DEPT_M = null;
    //                    string GRT_USER_M = null;
    //                    string LAST_USER_M = null;
    //                    string LAST_DATE_M = null;                       
    //                    string SE_YEAR_M = null;

    //                    //bdm_se_order_item Table fields
    //                    int? ORG_ID_I = null;
    //                    string SE_ID_I = null;
    //                    string WORKORDER_NO_I = null;
    //                    int? SE_SEQ_I = null;
    //                    int? SE_VER_I = null;
    //                    string SE_MARK_I = null;
    //                    string SHOE_NO_I = null;
    //                    string PROD_NO_I = null;
    //                    string PACK_TYPE_I = null;
    //                    Decimal? SE_QTY_I = null;
    //                    string CR_REQDATE_I = null;
    //                    string NST_I = null;
    //                    string NLT_I = null;
    //                    int? STATUS_I = null;
    //                    string NOTE_I = null;
    //                    string STD_DELIVERY_I = null;
    //                    string COLUMN7_I = null;
    //                    string LAST_DATE_I = null;
    //                    int? YG_QTY_I = null;
    //                    string ORDER_LEVEL_I = null;
    //                    string COL9_I = null;
    //                    string COL10_I = null;
    //                    string INSERT_DATE_I = null;
    //                    Decimal? LD_QTY_I = null;
    //                    string HOLD_OUT_I = null;
    //                    string RTC_I = null;
    //                    string LPD_I = null;
    //                    string LT_INFO_I = null;
    //                    string UNIT_I = null;
    //                    Decimal? SP_QTY_I = null;
    //                    string AS_FACTORY_I = null;

    //                    //bdm_se_order_size Table fields
    //                    int? ORG_ID_S = null;
    //                    string WORKORDER_NO_S = null;
    //                    string SE_ID_S = null;
    //                    int? SE_SEQ_S = null;
    //                    string SIZE_NO_S = null;
    //                    string CR_SIZE_S = null;
    //                    int? SIZE_SEQ_S = null;
    //                    Decimal? SE_QTY_S = null;
    //                    Decimal? PRICE_S = null;
    //                    string INSERT_DATE_S = null;
    //                    string LAST_DATE_S = null;
    //                    string UPC_S = null;
    //                    string ITEM_NO_S = null;
    //                    string PARENT_ITEM_NO_S = null;



    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //bdm_se_order_master Table fields
    //                        if (dbNodes[c].Name.Equals("ORG_ID_M"))
    //                            ORG_ID_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_ID_M"))
    //                            SE_ID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WORKORDER_NO_M"))
    //                            WORKORDER_NO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_VER_M"))
    //                            SE_VER_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_TYPE_M"))
    //                            SE_TYPE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_MARK_M"))
    //                            SE_MARK_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_CUSTID_M"))
    //                            SE_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PAY_CUSTID_M"))
    //                            PAY_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ACC_CUSTID_M"))
    //                            ACC_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MER_PO_M"))
    //                            MER_PO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_DAY_M"))
    //                            SE_DAY_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PROD_TYPE_M"))
    //                            PROD_TYPE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PAY_NO_M"))
    //                            PAY_NO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SEND_MODE_M"))
    //                            SEND_MODE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SEND_ADDR_M"))
    //                            SEND_ADDR_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("NOTE_M"))
    //                            NOTE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("STATUS_M"))
    //                        {
    //                            if (Convert.ToInt32(dbNodes[c].Name.Equals("STATUS_M")) == 0 || Convert.ToInt32(dbNodes[c].Name.Equals("STATUS_M")) == 1)
    //                            {
    //                                STATUS_M = 7;
    //                            }
    //                            else if (Convert.ToInt32(dbNodes[c].Name.Equals("STATUS_M")) == 9)
    //                            {
    //                                STATUS_M = 99;
    //                            }
    //                        }
    //                        else if (dbNodes[c].Name.Equals("GRT_DEPT_M"))
    //                            GRT_DEPT_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("GRT_USER_M"))
    //                            GRT_USER_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LAST_USER_M"))
    //                            LAST_USER_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LAST_DATE_M"))
    //                            LAST_DATE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_YEAR_M"))
    //                            SE_YEAR_M = dbNodes[c].InnerText;


    //                        //bdm_se_order_item Table fields                           
    //                        else if (dbNodes[c].Name.Equals("ORG_ID_I"))
    //                            ORG_ID_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_ID_I"))
    //                            SE_ID_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WORKORDER_NO_I"))
    //                            WORKORDER_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_SEQ_I"))
    //                            SE_SEQ_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_VER_I"))
    //                            SE_VER_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_MARK_I"))
    //                            SE_MARK_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SHOE_NO_I"))
    //                            SHOE_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PROD_NO_I"))
    //                            PROD_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PACK_TYPE_I"))
    //                            PACK_TYPE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_QTY_I"))
    //                            SE_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("CR_REQDATE_I"))
    //                            CR_REQDATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("NST_I"))
    //                            NST_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("NLT_I"))
    //                            NLT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("STATUS_I"))
    //                            STATUS_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("NOTE_I"))
    //                            NOTE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("STD_DELIVERY_I"))
    //                            STD_DELIVERY_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("COLUMN7_I"))
    //                            COLUMN7_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LAST_DATE_I"))
    //                            LAST_DATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("YG_QTY_I"))
    //                            YG_QTY_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ORDER_LEVEL_I"))
    //                            ORDER_LEVEL_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("COL9_I"))
    //                            COL9_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("COL10_I"))
    //                            COL10_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("INSERT_DATE_I"))
    //                            INSERT_DATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LD_QTY_I"))
    //                            LD_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("HOLD_OUT_I"))
    //                            HOLD_OUT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("RTC_I"))
    //                            RTC_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LPD_I"))
    //                            LPD_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LT_INFO_I"))
    //                            LT_INFO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("UNIT_I"))
    //                            UNIT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SP_QTY_I"))
    //                            SP_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("AS_FACTORY_I"))
    //                            AS_FACTORY_I = dbNodes[c].InnerText;                            


    //                        //bdm_se_order_size Table fields                           
    //                        else if (dbNodes[c].Name.Equals("ORG_ID_S"))
    //                            ORG_ID_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("WORKORDER_NO_S"))
    //                            WORKORDER_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_ID_S"))
    //                            SE_ID_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_SEQ_S"))
    //                            SE_SEQ_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SIZE_NO_S"))
    //                            SIZE_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("CR_SIZE_S"))
    //                            CR_SIZE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SIZE_SEQ_S"))
    //                            SIZE_SEQ_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_QTY_S"))
    //                            SE_QTY_S = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("PRICE_S"))
    //                            PRICE_S = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("INSERT_DATE_S"))
    //                            INSERT_DATE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LAST_DATE_S"))
    //                            LAST_DATE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("UPC_S"))
    //                            UPC_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ITEM_NO_S"))
    //                            ITEM_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PARENT_ITEM_NO_S"))
    //                            PARENT_ITEM_NO_S = dbNodes[c].InnerText;                            
    //                    }


    //                    string sql = "select * from bdm_se_order_master where SE_ID='" + SE_ID_M + "'";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS
    //                        sql = "UPDATE  bdm_se_order_master set ORG_ID='" + ORG_ID_M + "',WORKORDER_NO='" + WORKORDER_NO_M + "',SE_VER='" + SE_VER_M + "',SE_TYPE='" + SE_TYPE_M + "',SE_MARK='" + SE_MARK_M + "',SE_CUSTID='" + SE_CUSTID_M + "',PAY_CUSTID='" + PAY_CUSTID_M + "',ACC_CUSTID='" + ACC_CUSTID_M + "',MER_PO='" + MER_PO_M + "',SE_DAY= to_date( '" + SE_DAY_M + "','yyyy-mm-dd'),PROD_TYPE='" + PROD_TYPE_M + "',PAY_NO='" + PAY_NO_M + "',SEND_MODE='" + SEND_MODE_M + "',SEND_ADDR='" + SEND_ADDR_M + "',NOTE='" + NOTE_M + "',STATUS='" + STATUS_M + "',GRT_DEPT='" + GRT_DEPT_M + "',GRT_USER='" + GRT_USER_M + "',LAST_USER='" + LAST_USER_M + "',LAST_DATE=to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),SE_YEAR='" + SE_YEAR_M + "' where SE_ID='" + SE_ID_M + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS
    //                        sql = "INSERT INTO bdm_se_order_master(ORG_ID,SE_ID,WORKORDER_NO,SE_VER,SE_TYPE ,SE_MARK,SE_CUSTID,PAY_CUSTID,ACC_CUSTID ,MER_PO ,SE_DAY,PROD_TYPE,PAY_NO,SEND_MODE ,SEND_ADDR,NOTE,STATUS,GRT_DEPT,GRT_USER,LAST_USER,LAST_DATE,SE_YEAR) " +
    //                            "values ('" + ORG_ID_M + "','" + SE_ID_M + "','" + WORKORDER_NO_M + "','" + SE_VER_M + "','" + SE_TYPE_M + "','" + SE_MARK_M + "','" + SE_CUSTID_M + "','" + PAY_CUSTID_M + "','" + ACC_CUSTID_M + "','" + MER_PO_M + "',to_date( '" + SE_DAY_M + "','yyyy-mm-dd'),'" + PROD_TYPE_M + "','" + PAY_NO_M + "','" + SEND_MODE_M + "','" + SEND_ADDR_M + "','" + NOTE_M + "','" + STATUS_M + "','" + GRT_DEPT_M + "','" + GRT_USER_M + "','" + LAST_USER_M + "',to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),'" + SE_YEAR_M + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }


    //                    sql = "select * from bdm_se_order_item where SE_ID='" + SE_ID_I + "'";

    //                    cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    da = new OracleDataAdapter(cmd);

    //                    dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS
    //                        sql = "UPDATE  bdm_se_order_item set ORG_ID='" + ORG_ID_I + "',WORKORDER_NO='" + WORKORDER_NO_I + "',SE_SEQ='" + SE_SEQ_I + "',SE_VER='" + SE_VER_I + "',SE_MARK='" + SE_MARK_I + "',SHOE_NO='" + SHOE_NO_I + "',PROD_NO='" + PROD_NO_I + "',PACK_TYPE='" + PACK_TYPE_I + "',SE_QTY='" + SE_QTY_I + "',CR_REQDATE=to_date( '" + CR_REQDATE_I + "','yyyy-mm-dd'),NST=to_date( '" + NST_I + "','yyyy-mm-dd'),NLT=to_date( '" + NLT_I + "','yyyy-mm-dd'),STATUS='" + STATUS_I + "',NOTE='" + NOTE_I + "',STD_DELIVERY=to_date( '" + STD_DELIVERY_I + "','yyyy-mm-dd'),COLUMN7='" + COLUMN7_I + "',LAST_DATE=to_date( '" + LAST_DATE_I + "','yyyy-mm-dd'),YG_QTY='" + YG_QTY_I + "',ORDER_LEVEL='" + ORDER_LEVEL_I + "',COL9='" + COL9_I + "',COL10='" + COL10_I + "',INSERT_DATE=to_date( '" + INSERT_DATE_I + "','yyyy-mm-dd'),LD_QTY='" + LD_QTY_I + "',HOLD_OUT=to_date( '" + HOLD_OUT_I + "','yyyy-mm-dd'),RTC=to_date( '" + RTC_I + "','yyyy-mm-dd'),LPD=to_date( '" + LPD_I + "','yyyy-mm-dd') ,LT_INFO='" + LT_INFO_I + "',UNIT='" + UNIT_I + "',SP_QTY='" + SP_QTY_I + "',AS_FACTORY='" + AS_FACTORY_I + "' where SE_ID='" + SE_ID_I + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS
    //                        sql = "INSERT INTO bdm_se_order_item(ORG_ID,SE_ID,WORKORDER_NO,SE_SEQ,SE_VER,SE_MARK,SHOE_NO,PROD_NO,PACK_TYPE,SE_QTY,CR_REQDATE,NST,NLT,STATUS,NOTE,STD_DELIVERY,COLUMN7,LAST_DATE,YG_QTY,ORDER_LEVEL,COL9,COL10,INSERT_DATE,LD_QTY,HOLD_OUT,RTC,LPD,LT_INFO,UNIT,SP_QTY,AS_FACTORY) values ('" + ORG_ID_I + "','" + SE_ID_I + "','" + WORKORDER_NO_I + "','" + SE_SEQ_I + "','" + SE_VER_I + "','" + SE_MARK_I + "','" + SHOE_NO_I + "','" + PROD_NO_I + "','" + PACK_TYPE_I + "','" + SE_QTY_I + "',to_date( '" + CR_REQDATE_I + "','yyyy-mm-dd'),to_date( '" + NST_I + "','yyyy-mm-dd'),to_date( '" + NLT_I + "','yyyy-mm-dd'),'" + STATUS_I + "','" + NOTE_I + "',to_date( '" + STD_DELIVERY_I + "','yyyy-mm-dd'),'" + COLUMN7_I + "',to_date( '" + LAST_DATE_I + "','yyyy-mm-dd'),'" + YG_QTY_I + "','" + ORDER_LEVEL_I + "','" + COL9_I + "','" + COL10_I + "',to_date( '" + INSERT_DATE_I + "','yyyy-mm-dd'),'" + LD_QTY_I + "',to_date( '" + HOLD_OUT_I + "','yyyy-mm-dd'),to_date( '" + RTC_I + "','yyyy-mm-dd'),to_date( '" + LPD_I + "','yyyy-mm-dd'),'" + LT_INFO_I + "','" + UNIT_I + "','" + SP_QTY_I + "','" + AS_FACTORY_I + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }



    //                    sql = "select * from bdm_se_order_size where ORG_ID='" + ORG_ID_S + "' and SE_ID='" + SE_ID_S + "' and SE_SEQ='" + SE_SEQ_S + "' and SIZE_NO='" + SIZE_NO_S + "'";

    //                    cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    da = new OracleDataAdapter(cmd);

    //                    dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS
    //                        sql = "UPDATE  bdm_se_order_size set WORKORDER_NO='" + WORKORDER_NO_S + "',CR_SIZE='" + CR_SIZE_S + "',SIZE_SEQ='" + SIZE_SEQ_S + "',SE_QTY='" + SE_QTY_S + "',PRICE='" + PRICE_S + "',INSERT_DATE=to_date( '" + INSERT_DATE_S + "','yyyy-mm-dd'),LAST_DATE=to_date( '" + LAST_DATE_S + "','yyyy-mm-dd'),UPC='" + UPC_S + "',ITEM_NO='" + ITEM_NO_S + "',PARENT_ITEM_NO='" + PARENT_ITEM_NO_S + "'  where ORG_ID='" + ORG_ID_S + "' and SE_ID='" + SE_ID_S + "' and SE_SEQ='" + SE_SEQ_S + "' and SIZE_NO='" + SIZE_NO_S + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS
    //                        sql = "INSERT INTO bdm_se_order_size(ORG_ID,WORKORDER_NO,SE_ID,SE_SEQ,SIZE_NO,CR_SIZE,SIZE_SEQ,SE_QTY,PRICE,INSERT_DATE,LAST_DATE,UPC,ITEM_NO,PARENT_ITEM_NO)values ('" + ORG_ID_S + "','" + WORKORDER_NO_S + "','" + SE_ID_S + "','" + SE_SEQ_S + "','" + SIZE_NO_S + "','" + CR_SIZE_S + "','" + SIZE_SEQ_S + "','" + SE_QTY_S + "','" + PRICE_S + "',to_date( '" + INSERT_DATE_S + "','yyyy-mm-dd'),to_date( '" + LAST_DATE_S + "','yyyy-mm-dd'),'" + UPC_S + "','" + ITEM_NO_S + "','" + PARENT_ITEM_NO_S + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }


    //                }

    //            }

    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }
    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //        //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    //[WebMethod]
    //public Cls_Data_Return SyncMES012_Sales_order_information(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        //string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode1 = mesEnvConfig.SelectNodes("body/head/row");
    //        XmlNodeList parentNode2 = mesEnvConfig.SelectNodes("body/item_main/row");
    //        XmlNodeList parentNode3 = mesEnvConfig.SelectNodes("body/item_detail/row");

    //        conMES.Open();
    //        objTrans = conMES.BeginTransaction();

    //        if (parentNode1.Count > 0 && parentNode2.Count > 0 && parentNode3.Count > 0)
    //        {
    //            //IsValidXML = true;

    //            for (int p = 0; p < parentNode2.Count; p++)
    //            {
    //                dbNodes = parentNode2[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //bdm_se_order_item Table fields
    //                    int? ORG_ID_I = null;
    //                    string SE_ID_I = null;
    //                    string WORKORDER_NO_I = null;
    //                    int? SE_SEQ_I = null;
    //                    int? SE_VER_I = null;
    //                    string SE_MARK_I = null;
    //                    string SHOE_NO_I = null;
    //                    string PROD_NO_I = null;
    //                    string PACK_TYPE_I = null;
    //                    Decimal? SE_QTY_I = null;
    //                    string CR_REQDATE_I = null;
    //                    string NST_I = null;
    //                    string NLT_I = null;
    //                    int? STATUS_I = null;
    //                    string NOTE_I = null;
    //                    string STD_DELIVERY_I = null;
    //                    string COLUMN7_I = null;
    //                    string LAST_DATE_I = null;
    //                    int? YG_QTY_I = null;
    //                    string ORDER_LEVEL_I = null;
    //                    string COL9_I = null;
    //                    string COL10_I = null;
    //                    string INSERT_DATE_I = null;
    //                    Decimal? LD_QTY_I = null;
    //                    string HOLD_OUT_I = null;
    //                    string RTC_I = null;
    //                    string LPD_I = null;
    //                    string LT_INFO_I = null;
    //                    string UNIT_I = null;
    //                    Decimal? SP_QTY_I = null;
    //                    string AS_FACTORY_I = null;
    //                    string COLUMN1_I = null;




    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //bdm_se_order_item Table fields                           
    //                        if (dbNodes[c].Name.Equals("VKORG"))
    //                            ORG_ID_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("VBELN"))
    //                            SE_ID_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZZLH"))
    //                            WORKORDER_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POSNR"))
    //                            SE_SEQ_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZSE_VER"))
    //                            SE_VER_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZSE_MARK"))
    //                            SE_MARK_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZMATNR"))
    //                            SHOE_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MATNR"))
    //                            PROD_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPACK_TYPE"))
    //                            PACK_TYPE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KWMENG"))
    //                            SE_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZCRD"))
    //                            CR_REQDATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPSDD"))
    //                            NST_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPODD"))
    //                            NLT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSTATUS"))
    //                            STATUS_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ABGRU"))
    //                            NOTE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSTD_D"))
    //                            STD_DELIVERY_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCLIENTN"))
    //                            COLUMN7_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZUDATE"))
    //                            LAST_DATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZYG_QTY"))
    //                            YG_QTY_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZORDER_LEVEL"))
    //                            ORDER_LEVEL_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCOL9"))
    //                            COL9_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCOL10"))
    //                            COL10_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ERDAT"))
    //                            INSERT_DATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZLD_QTY"))
    //                            LD_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZHOLD_OUT"))
    //                            HOLD_OUT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZRTC"))
    //                            RTC_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZLPD"))
    //                            LPD_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZLT"))
    //                            LT_INFO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VRKME"))
    //                            UNIT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSP_QTY"))
    //                            SP_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZFACTORY"))
    //                            AS_FACTORY_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("COLUMN1"))
    //                            COLUMN1_I = dbNodes[c].InnerText;
    //                    }


    //                    string sql = "select * from bdm_se_order_item where SE_ID='" + SE_ID_I + "'";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS
    //                        sql = "UPDATE  bdm_se_order_item set ORG_ID='" + ORG_ID_I + "',WORKORDER_NO='" + WORKORDER_NO_I + "',SE_SEQ='" + SE_SEQ_I + "',SE_VER='" + SE_VER_I + "',SE_MARK='" + SE_MARK_I + "',SHOE_NO='" + SHOE_NO_I + "',PROD_NO='" + PROD_NO_I + "',PACK_TYPE='" + PACK_TYPE_I + "',SE_QTY='" + SE_QTY_I + "',CR_REQDATE=to_date( '" + CR_REQDATE_I + "','yyyy-mm-dd'),NST=to_date( '" + NST_I + "','yyyy-mm-dd'),NLT=to_date( '" + NLT_I + "','yyyy-mm-dd'),STATUS='" + STATUS_I + "',NOTE='" + NOTE_I + "',STD_DELIVERY=to_date( '" + STD_DELIVERY_I + "','yyyy-mm-dd'),COLUMN7='" + COLUMN7_I + "',LAST_DATE=to_date( '" + LAST_DATE_I + "','yyyy-mm-dd'),YG_QTY='" + YG_QTY_I + "',ORDER_LEVEL='" + ORDER_LEVEL_I + "',COL9='" + COL9_I + "',COL10='" + COL10_I + "',INSERT_DATE=to_date( '" + INSERT_DATE_I + "','yyyy-mm-dd'),LD_QTY='" + LD_QTY_I + "',HOLD_OUT=to_date( '" + HOLD_OUT_I + "','yyyy-mm-dd'),RTC=to_date( '" + RTC_I + "','yyyy-mm-dd'),LPD=to_date( '" + LPD_I + "','yyyy-mm-dd') ,LT_INFO='" + LT_INFO_I + "',UNIT='" + UNIT_I + "',SP_QTY='" + SP_QTY_I + "',AS_FACTORY='" + AS_FACTORY_I + "', COLUMN1='" + COLUMN1_I + "' where SE_ID='" + SE_ID_I + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS
    //                        sql = "INSERT INTO bdm_se_order_item(ORG_ID,SE_ID,WORKORDER_NO,SE_SEQ,SE_VER,SE_MARK,SHOE_NO,PROD_NO,PACK_TYPE,SE_QTY,CR_REQDATE,NST,NLT,STATUS,NOTE,STD_DELIVERY,COLUMN7,LAST_DATE,YG_QTY,ORDER_LEVEL,COL9,COL10,INSERT_DATE,LD_QTY,HOLD_OUT,RTC,LPD,LT_INFO,UNIT,SP_QTY,AS_FACTORY,COLUMN1) values ('" + ORG_ID_I + "','" + SE_ID_I + "','" + WORKORDER_NO_I + "','" + SE_SEQ_I + "','" + SE_VER_I + "','" + SE_MARK_I + "','" + SHOE_NO_I + "','" + PROD_NO_I + "','" + PACK_TYPE_I + "','" + SE_QTY_I + "',to_date( '" + CR_REQDATE_I + "','yyyy-mm-dd'),to_date( '" + NST_I + "','yyyy-mm-dd'),to_date( '" + NLT_I + "','yyyy-mm-dd'),'" + STATUS_I + "','" + NOTE_I + "',to_date( '" + STD_DELIVERY_I + "','yyyy-mm-dd'),'" + COLUMN7_I + "',to_date( '" + LAST_DATE_I + "','yyyy-mm-dd'),'" + YG_QTY_I + "','" + ORDER_LEVEL_I + "','" + COL9_I + "','" + COL10_I + "',to_date( '" + INSERT_DATE_I + "','yyyy-mm-dd'),'" + LD_QTY_I + "',to_date( '" + HOLD_OUT_I + "','yyyy-mm-dd'),to_date( '" + RTC_I + "','yyyy-mm-dd'),to_date( '" + LPD_I + "','yyyy-mm-dd'),'" + LT_INFO_I + "','" + UNIT_I + "','" + SP_QTY_I + "','" + AS_FACTORY_I + "','" + COLUMN1_I + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }

    //                }

    //            }

    //            for (int p = 0; p < parentNode3.Count; p++)
    //            {
    //                dbNodes = parentNode3[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //bdm_se_order_size Table fields
    //                    int? ORG_ID_S = null;
    //                    string WORKORDER_NO_S = null;
    //                    string SE_ID_S = null;
    //                    int? SE_SEQ_S = null;
    //                    string SIZE_NO_S = null;
    //                    string CR_SIZE_S = null;
    //                    int? SIZE_SEQ_S = null;
    //                    Decimal? SE_QTY_S = null;
    //                    Decimal? PRICE_S = null;
    //                    string INSERT_DATE_S = null;
    //                    string LAST_DATE_S = null;
    //                    string UPC_S = null;
    //                    string ITEM_NO_S = null;
    //                    string PARENT_ITEM_NO_S = null;


    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //bdm_se_order_size Table fields                           
    //                        if (dbNodes[c].Name.Equals("VKORG"))
    //                            ORG_ID_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZZLH"))
    //                            WORKORDER_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VBELN"))
    //                            SE_ID_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POSNR"))
    //                            SE_SEQ_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("WRF_CHARSTC2"))
    //                            SIZE_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCR_SIZE"))
    //                            CR_SIZE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SRTPO"))
    //                            SIZE_SEQ_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("KWMENG"))
    //                            SE_QTY_S = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("NETPR"))
    //                            PRICE_S = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ERDAT"))
    //                            INSERT_DATE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZUDATE"))
    //                            LAST_DATE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZUPC"))
    //                            UPC_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MATNR"))
    //                            ITEM_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZMATNR"))
    //                            PARENT_ITEM_NO_S = dbNodes[c].InnerText;

    //                    }


    //                    string sql = "select * from bdm_se_order_size where ORG_ID='" + ORG_ID_S + "' and SE_ID='" + SE_ID_S + "' and SE_SEQ='" + SE_SEQ_S + "' and SIZE_NO='" + SIZE_NO_S + "'";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS
    //                        sql = "UPDATE  bdm_se_order_size set WORKORDER_NO='" + WORKORDER_NO_S + "',CR_SIZE='" + CR_SIZE_S + "',SIZE_SEQ=(select print_seq from Base097m where factory_size='" + SIZE_NO_S + "'),SE_QTY='" + SE_QTY_S + "',PRICE='" + PRICE_S + "',INSERT_DATE=to_date( '" + INSERT_DATE_S + "','yyyy-mm-dd'),LAST_DATE=to_date( '" + LAST_DATE_S + "','yyyy-mm-dd'),UPC='" + UPC_S + "',ITEM_NO='" + ITEM_NO_S + "',PARENT_ITEM_NO='" + PARENT_ITEM_NO_S + "'  where ORG_ID='" + ORG_ID_S + "' and SE_ID='" + SE_ID_S + "' and SE_SEQ='" + SE_SEQ_S + "' and SIZE_NO='" + SIZE_NO_S + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS
    //                        sql = "INSERT INTO bdm_se_order_size(ORG_ID,WORKORDER_NO,SE_ID,SE_SEQ,SIZE_NO,CR_SIZE,SIZE_SEQ,SE_QTY,PRICE,INSERT_DATE,LAST_DATE,UPC,ITEM_NO,PARENT_ITEM_NO)values ('" + ORG_ID_S + "','" + WORKORDER_NO_S + "','" + SE_ID_S + "','" + SE_SEQ_S + "','" + SIZE_NO_S + "','" + CR_SIZE_S + "',(select print_seq from Base097m where factory_size='" + SIZE_NO_S + "'),'" + SE_QTY_S + "','" + PRICE_S + "',to_date( '" + INSERT_DATE_S + "','yyyy-mm-dd'),to_date( '" + LAST_DATE_S + "','yyyy-mm-dd'),'" + UPC_S + "','" + ITEM_NO_S + "','" + PARENT_ITEM_NO_S + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }

    //                }

    //            }

    //            for (int p = 0; p < parentNode1.Count; p++)
    //            {
    //                dbNodes = parentNode1[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //bdm_se_order_master Table fields
    //                    int? ORG_ID_M = null;
    //                    string SE_ID_M = null;
    //                    string WORKORDER_NO_M = null;
    //                    int? SE_VER_M = null;
    //                    string SE_TYPE_M = null;
    //                    string SE_MARK_M = null;
    //                    string SE_CUSTID_M = null;
    //                    string PAY_CUSTID_M = null;
    //                    string ACC_CUSTID_M = null;
    //                    string MER_PO_M = null;
    //                    string SE_DAY_M = null;
    //                    string PROD_TYPE_M = null;
    //                    string PAY_NO_M = null;
    //                    string SEND_MODE_M = null;
    //                    string SEND_ADDR_M = null;
    //                    string NOTE_M = null;
    //                    int? STATUS_M = null;
    //                    string GRT_DEPT_M = null;
    //                    string GRT_USER_M = null;
    //                    string LAST_USER_M = null;
    //                    string LAST_DATE_M = null;
    //                    string SE_YEAR_M = null;




    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //bdm_se_order_master Table fields
    //                        if (dbNodes[c].Name.Equals("VKORG"))
    //                            ORG_ID_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("VBELN"))
    //                            SE_ID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZZLH"))
    //                            WORKORDER_NO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSE_VER"))
    //                            SE_VER_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("AUART"))
    //                            SE_TYPE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSE_MARK"))
    //                            SE_MARK_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KUNNR"))
    //                            SE_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KUNNR2"))
    //                            PAY_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KUNNR3"))
    //                            ACC_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("BSTNK"))
    //                            MER_PO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ERDAT"))
    //                            SE_DAY_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPROD_TYPE"))
    //                            PROD_TYPE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZTERM"))
    //                            PAY_NO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("TRATY"))
    //                            SEND_MODE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("STRAS"))
    //                            SEND_ADDR_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZNOTE"))
    //                            NOTE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("GBSTK"))
    //                            STATUS_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("DEPARTMENT"))
    //                            GRT_DEPT_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ERNAM"))
    //                            GRT_USER_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZLAST_USER"))
    //                            LAST_USER_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZUDATE"))
    //                            LAST_DATE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSE_MON"))
    //                            SE_YEAR_M = dbNodes[c].InnerText;
    //                    }


    //                    string sql = "select * from bdm_se_order_master where SE_ID='" + SE_ID_M + "'";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS
    //                        sql = "UPDATE  bdm_se_order_master set ORG_ID='" + ORG_ID_M + "',WORKORDER_NO='" + WORKORDER_NO_M + "',SE_VER='" + SE_VER_M + "',SE_TYPE='" + SE_TYPE_M + "',SE_MARK='" + SE_MARK_M + "',SE_CUSTID='" + SE_CUSTID_M + "',PAY_CUSTID='" + PAY_CUSTID_M + "',ACC_CUSTID='" + ACC_CUSTID_M + "',MER_PO='" + MER_PO_M + "',SE_DAY= to_date( '" + SE_DAY_M + "','yyyy-mm-dd'),PROD_TYPE='" + PROD_TYPE_M + "',PAY_NO='" + PAY_NO_M + "',SEND_MODE='" + SEND_MODE_M + "',SEND_ADDR='" + SEND_ADDR_M + "',NOTE='" + NOTE_M + "',STATUS='" + STATUS_M + "',GRT_DEPT='" + GRT_DEPT_M + "',GRT_USER='" + GRT_USER_M + "',LAST_USER='" + LAST_USER_M + "',LAST_DATE=to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),SE_YEAR='" + SE_YEAR_M + "' where SE_ID='" + SE_ID_M + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS
    //                        sql = "INSERT INTO bdm_se_order_master(ORG_ID,SE_ID,WORKORDER_NO,SE_VER,SE_TYPE ,SE_MARK,SE_CUSTID,PAY_CUSTID,ACC_CUSTID ,MER_PO ,SE_DAY,PROD_TYPE,PAY_NO,SEND_MODE ,SEND_ADDR,NOTE,STATUS,GRT_DEPT,GRT_USER,LAST_USER,LAST_DATE,SE_YEAR) " +
    //                            "values ('" + ORG_ID_M + "','" + SE_ID_M + "','" + WORKORDER_NO_M + "','" + SE_VER_M + "','" + SE_TYPE_M + "','" + SE_MARK_M + "','" + SE_CUSTID_M + "','" + PAY_CUSTID_M + "','" + ACC_CUSTID_M + "','" + MER_PO_M + "',to_date( '" + SE_DAY_M + "','yyyy-mm-dd'),'" + PROD_TYPE_M + "','" + PAY_NO_M + "','" + SEND_MODE_M + "','" + SEND_ADDR_M + "','" + NOTE_M + "','" + STATUS_M + "','" + GRT_DEPT_M + "','" + GRT_USER_M + "','" + LAST_USER_M + "',to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),'" + SE_YEAR_M + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }


    //                    if (STATUS_M == 9)
    //                    {
    //                        string sqlM = string.Format(@"delete from BDM_SE_ORDER_MASTER where SE_ID='{0}'", SE_ID_M);
    //                        OracleCommand cmdM = new OracleCommand(sqlM, conMES);
    //                        cmdM = new OracleCommand(sqlM, conMES);
    //                        cmdM.CommandType = CommandType.Text;
    //                        cmdM.ExecuteNonQuery();

    //                        string sqlD = string.Format(@"delete from BDM_SE_ORDER_ITEM where SE_ID='{0}'", SE_ID_M);
    //                        OracleCommand cmdD = new OracleCommand(sqlD, conMES);
    //                        cmdD = new OracleCommand(sqlD, conMES);
    //                        cmdD.CommandType = CommandType.Text;
    //                        cmdD.ExecuteNonQuery();

    //                        string sqlS = string.Format(@"delete from BDM_SE_ORDER_SIZE where SE_ID='{0}'", SE_ID_M);
    //                        OracleCommand cmdS = new OracleCommand(sqlS, conMES);
    //                        cmdS = new OracleCommand(sqlS, conMES);
    //                        cmdS.CommandType = CommandType.Text;
    //                        cmdS.ExecuteNonQuery();
    //                    }

    //                }

    //            }

    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }

    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //        //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    #region  old code upto 2024/05/21 SyncMES012_Sales_order_information

    //[WebMethod] // Update 2023/08/21
    //public Cls_Data_Return SyncMES012_Sales_order_information(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        //string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode1 = mesEnvConfig.SelectNodes("body/head/row");
    //        XmlNodeList parentNode2 = mesEnvConfig.SelectNodes("body/item_main/row");
    //        XmlNodeList parentNode3 = mesEnvConfig.SelectNodes("body/item_detail/row");

    //        conMES.Open();
    //        objTrans = conMES.BeginTransaction();

    //        if (parentNode1.Count > 0 && parentNode2.Count > 0 && parentNode3.Count > 0)
    //        {
    //            //IsValidXML = true;
    //            Decimal? SE_QTY_I = null;
    //            for (int p = 0; p < parentNode2.Count; p++)
    //            {
    //                dbNodes = parentNode2[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //bdm_se_order_item Table fields
    //                    int? ORG_ID_I = null;
    //                    string SE_ID_I = null;
    //                    string WORKORDER_NO_I = null;
    //                    int? SE_SEQ_I = null;
    //                    int? SE_VER_I = null;
    //                    string SE_MARK_I = null;
    //                    string SHOE_NO_I = null;
    //                    string PROD_NO_I = null;
    //                    string PACK_TYPE_I = null;
    //                    //Decimal? SE_QTY_I = null;
    //                    string CR_REQDATE_I = null;
    //                    string NST_I = null;
    //                    string NLT_I = null;
    //                    int? STATUS_I = null;
    //                    string NOTE_I = null;
    //                    string STD_DELIVERY_I = null;
    //                    string COLUMN7_I = null;
    //                    string LAST_DATE_I = null;
    //                    int? YG_QTY_I = null;
    //                    string ORDER_LEVEL_I = null;
    //                    string COL9_I = null;
    //                    string COL10_I = null;
    //                    string INSERT_DATE_I = null;
    //                    Decimal? LD_QTY_I = null;
    //                    string HOLD_OUT_I = null;
    //                    string RTC_I = null;
    //                    string LPD_I = null;
    //                    string LT_INFO_I = null;
    //                    string UNIT_I = null;
    //                    Decimal? SP_QTY_I = null;
    //                    string AS_FACTORY_I = null;
    //                    string COLUMN1_I = null;
    //                    string COLUMN2_I = null;



    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //bdm_se_order_item Table fields                           
    //                        if (dbNodes[c].Name.Equals("VKORG"))
    //                            ORG_ID_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("VBELN"))
    //                            SE_ID_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZZLH"))
    //                            WORKORDER_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POSNR"))
    //                            SE_SEQ_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZSE_VER"))
    //                            SE_VER_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZSE_MARK"))
    //                            SE_MARK_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZMATNR"))
    //                            SHOE_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MATNR"))
    //                            PROD_NO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPACK_TYPE"))
    //                            PACK_TYPE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KWMENG"))
    //                            SE_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZCRD"))
    //                            CR_REQDATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPSDD"))
    //                            NST_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPODD"))
    //                            NLT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSTATUS"))
    //                            STATUS_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ABGRU"))
    //                            NOTE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSTD_D"))
    //                            STD_DELIVERY_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCLIENTN"))
    //                            COLUMN7_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZUDATE"))
    //                            LAST_DATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZYG_QTY"))
    //                            YG_QTY_I = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZORDER_LEVEL"))
    //                            ORDER_LEVEL_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCOL9"))
    //                            COL9_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCOL10"))
    //                            COL10_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ERDAT"))
    //                            INSERT_DATE_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZLD_QTY"))
    //                            LD_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZHOLD_OUT"))
    //                            HOLD_OUT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZRTC"))
    //                            RTC_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZLPD"))
    //                            LPD_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZLT"))
    //                            LT_INFO_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VRKME"))
    //                            UNIT_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSP_QTY"))
    //                            SP_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZFACTORY"))
    //                            AS_FACTORY_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("COLUMN1"))
    //                            COLUMN1_I = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KWMENG2"))
    //                            COLUMN2_I = dbNodes[c].InnerText;

    //                    }

    //                    string sql = "select * from bdm_se_order_item where SE_ID='" + SE_ID_I + "'";
    //                    //判断数量改为0的话，状态改成99
    //                    if (SE_QTY_I == 0)
    //                    {
    //                        STATUS_I = 99;
    //                    }

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS
    //                        // sql = "UPDATE  bdm_se_order_item set ORG_ID='" + ORG_ID_I + "',WORKORDER_NO='" + WORKORDER_NO_I + "',SE_SEQ='" + SE_SEQ_I + "',SE_VER='" + SE_VER_I + "',SE_MARK='" + SE_MARK_I + "',SHOE_NO='" + SHOE_NO_I + "',PROD_NO='" + PROD_NO_I + "',PACK_TYPE='" + PACK_TYPE_I + "',SE_QTY='" + SE_QTY_I + "',CR_REQDATE=to_date( '" + CR_REQDATE_I + "','yyyy-mm-dd'),NST=to_date( '" + NST_I + "','yyyy-mm-dd'),NLT=to_date( '" + NLT_I + "','yyyy-mm-dd'),STATUS='" + STATUS_I + "',NOTE='" + NOTE_I + "',STD_DELIVERY=to_date( '" + STD_DELIVERY_I + "','yyyy-mm-dd'),COLUMN7='" + COLUMN7_I + "',LAST_DATE=to_date( '" + LAST_DATE_I + "','yyyy-mm-dd'),YG_QTY='" + YG_QTY_I + "',ORDER_LEVEL='" + ORDER_LEVEL_I + "',COL9='" + COL9_I + "',COL10='" + COL10_I + "',INSERT_DATE=to_date( '" + INSERT_DATE_I + "','yyyy-mm-dd'),LD_QTY='" + LD_QTY_I + "',HOLD_OUT=to_date( '" + HOLD_OUT_I + "','yyyy-mm-dd'),RTC=to_date( '" + RTC_I + "','yyyy-mm-dd'),LPD=to_date( '" + LPD_I + "','yyyy-mm-dd') ,LT_INFO='" + LT_INFO_I + "',UNIT='" + UNIT_I + "',SP_QTY='" + SP_QTY_I + "',AS_FACTORY='" + AS_FACTORY_I + "', COLUMN1='" + COLUMN1_I + "' where SE_ID='" + SE_ID_I + "' ";
    //                        sql = "UPDATE  bdm_se_order_item set ORG_ID=:ORG_ID_I,WORKORDER_NO=:WORKORDER_NO_I,SE_SEQ=:SE_SEQ_I,SE_VER=:SE_VER_I,SE_MARK=:SE_MARK_I,SHOE_NO=:SHOE_NO_I," +
    //                            "PROD_NO=:PROD_NO_I,PACK_TYPE=:PACK_TYPE_I,SE_QTY=:SE_QTY_I,CR_REQDATE=to_date(:CR_REQDATE_I,'yyyy-mm-dd'),NST=to_date(:NST_I,'yyyy-mm-dd')," +
    //                            "NLT=to_date(:NLT_I,'yyyy-mm-dd'),STATUS=:STATUS_I,NOTE=:NOTE_I,STD_DELIVERY=to_date(:STD_DELIVERY_I,'yyyy-mm-dd')," +
    //                            "COLUMN7=:COLUMN7_I,LAST_DATE=to_date(:LAST_DATE_I,'yyyy-mm-dd'),YG_QTY=:YG_QTY_I,ORDER_LEVEL=:ORDER_LEVEL_I,COL9=:COL9_I,COL10=:COL10_I," +
    //                            "INSERT_DATE=to_date(:INSERT_DATE_I,'yyyy-mm-dd'),LD_QTY=:LD_QTY_I,HOLD_OUT=to_date(:HOLD_OUT_I,'yyyy-mm-dd'),RTC=to_date(:RTC_I,'yyyy-mm-dd'),LPD=to_date(:LPD_I,'yyyy-mm-dd')," +
    //                            "LT_INFO=:LT_INFO_I,UNIT=:UNIT_I,SP_QTY=:SP_QTY_I,AS_FACTORY=:AS_FACTORY_I,COLUMN1=:COLUMN1_I,COLUMN2=:COLUMN2_I where SE_ID=:SE_ID_I";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.BindByName = true;
    //                        cmd.Parameters.Clear();
    //                        cmd.Parameters.Add(new OracleParameter("ORG_ID_I", ORG_ID_I));
    //                        cmd.Parameters.Add(new OracleParameter("WORKORDER_NO_I", WORKORDER_NO_I));
    //                        cmd.Parameters.Add(new OracleParameter("SE_SEQ_I", SE_SEQ_I));
    //                        cmd.Parameters.Add(new OracleParameter("SE_VER_I", SE_VER_I));
    //                        cmd.Parameters.Add(new OracleParameter("SE_MARK_I", SE_MARK_I));
    //                        cmd.Parameters.Add(new OracleParameter("SHOE_NO_I", SHOE_NO_I));
    //                        cmd.Parameters.Add(new OracleParameter("PROD_NO_I", PROD_NO_I));
    //                        cmd.Parameters.Add(new OracleParameter("PACK_TYPE_I", PACK_TYPE_I));
    //                        cmd.Parameters.Add(new OracleParameter("SE_QTY_I", SE_QTY_I));
    //                        cmd.Parameters.Add(new OracleParameter("CR_REQDATE_I", CR_REQDATE_I));
    //                        cmd.Parameters.Add(new OracleParameter("NST_I", NST_I));
    //                        cmd.Parameters.Add(new OracleParameter("NLT_I", NLT_I));
    //                        cmd.Parameters.Add(new OracleParameter("STATUS_I", STATUS_I));
    //                        cmd.Parameters.Add(new OracleParameter("NOTE_I", NOTE_I));
    //                        cmd.Parameters.Add(new OracleParameter("STD_DELIVERY_I", STD_DELIVERY_I));
    //                        cmd.Parameters.Add(new OracleParameter("COLUMN7_I", COLUMN7_I));
    //                        cmd.Parameters.Add(new OracleParameter("LAST_DATE_I", LAST_DATE_I));
    //                        cmd.Parameters.Add(new OracleParameter("YG_QTY_I", YG_QTY_I));
    //                        cmd.Parameters.Add(new OracleParameter("ORDER_LEVEL_I", ORDER_LEVEL_I));
    //                        cmd.Parameters.Add(new OracleParameter("COL9_I", COL9_I));
    //                        cmd.Parameters.Add(new OracleParameter("COL10_I", COL10_I));
    //                        cmd.Parameters.Add(new OracleParameter("INSERT_DATE_I", INSERT_DATE_I));
    //                        cmd.Parameters.Add(new OracleParameter("LD_QTY_I", LD_QTY_I));
    //                        cmd.Parameters.Add(new OracleParameter("HOLD_OUT_I", HOLD_OUT_I));
    //                        cmd.Parameters.Add(new OracleParameter("RTC_I", RTC_I));
    //                        cmd.Parameters.Add(new OracleParameter("LPD_I", LPD_I));
    //                        cmd.Parameters.Add(new OracleParameter("LT_INFO_I", LT_INFO_I));
    //                        cmd.Parameters.Add(new OracleParameter("UNIT_I", UNIT_I));
    //                        cmd.Parameters.Add(new OracleParameter("SP_QTY_I", SP_QTY_I));
    //                        cmd.Parameters.Add(new OracleParameter("AS_FACTORY_I", AS_FACTORY_I));
    //                        cmd.Parameters.Add(new OracleParameter("COLUMN1_I", COLUMN1_I));
    //                        cmd.Parameters.Add(new OracleParameter("COLUMN2_I", COLUMN2_I));
    //                        cmd.Parameters.Add(new OracleParameter("SE_ID_I", SE_ID_I));

    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS
    //                        sql = "INSERT INTO bdm_se_order_item(ORG_ID,SE_ID,WORKORDER_NO,SE_SEQ,SE_VER,SE_MARK,SHOE_NO,PROD_NO,PACK_TYPE,SE_QTY,CR_REQDATE,NST,NLT,STATUS,NOTE,STD_DELIVERY,COLUMN7,LAST_DATE,YG_QTY,ORDER_LEVEL,COL9,COL10,INSERT_DATE,LD_QTY,HOLD_OUT,RTC,LPD,LT_INFO,UNIT,SP_QTY,AS_FACTORY,COLUMN1,COLUMN2) values ('" + ORG_ID_I + "','" + SE_ID_I + "','" + WORKORDER_NO_I + "','" + SE_SEQ_I + "','" + SE_VER_I + "','" + SE_MARK_I + "','" + SHOE_NO_I + "','" + PROD_NO_I + "','" + PACK_TYPE_I + "','" + SE_QTY_I + "',to_date( '" + CR_REQDATE_I + "','yyyy-mm-dd'),to_date( '" + NST_I + "','yyyy-mm-dd'),to_date( '" + NLT_I + "','yyyy-mm-dd'),'" + STATUS_I + "','" + NOTE_I + "',to_date( '" + STD_DELIVERY_I + "','yyyy-mm-dd'),'" + COLUMN7_I + "',to_date( '" + LAST_DATE_I + "','yyyy-mm-dd'),'" + YG_QTY_I + "','" + ORDER_LEVEL_I + "','" + COL9_I + "','" + COL10_I + "',to_date( '" + INSERT_DATE_I + "','yyyy-mm-dd'),'" + LD_QTY_I + "',to_date( '" + HOLD_OUT_I + "','yyyy-mm-dd'),to_date( '" + RTC_I + "','yyyy-mm-dd'),to_date( '" + LPD_I + "','yyyy-mm-dd'),'" + LT_INFO_I + "','" + UNIT_I + "','" + SP_QTY_I + "','" + AS_FACTORY_I + "','" + COLUMN1_I + "','" + COLUMN2_I + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }

    //                }

    //            }

    //            for (int p = 0; p < parentNode3.Count; p++)
    //            {
    //                dbNodes = parentNode3[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //bdm_se_order_size Table fields
    //                    int? ORG_ID_S = null;
    //                    string WORKORDER_NO_S = null;
    //                    string SE_ID_S = null;
    //                    int? SE_SEQ_S = null;
    //                    string SIZE_NO_S = null;
    //                    string CR_SIZE_S = null;
    //                    int? SIZE_SEQ_S = null;
    //                    Decimal? SE_QTY_S = null;
    //                    Decimal? PRICE_S = null;
    //                    string INSERT_DATE_S = null;
    //                    string LAST_DATE_S = null;
    //                    string UPC_S = null;
    //                    string ITEM_NO_S = null;
    //                    string PARENT_ITEM_NO_S = null;


    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //bdm_se_order_size Table fields                           
    //                        if (dbNodes[c].Name.Equals("VKORG"))
    //                            ORG_ID_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZZLH"))
    //                            WORKORDER_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VBELN"))
    //                            SE_ID_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POSNR"))
    //                            SE_SEQ_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("WRF_CHARSTC2"))
    //                            SIZE_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCR_SIZE"))
    //                            CR_SIZE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SRTPO"))
    //                            SIZE_SEQ_S = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("KWMENG"))
    //                            SE_QTY_S = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("NETPR"))
    //                            PRICE_S = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ERDAT"))
    //                            INSERT_DATE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZUDATE"))
    //                            LAST_DATE_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZUPC"))
    //                            UPC_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MATNR"))
    //                            ITEM_NO_S = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZMATNR"))
    //                            PARENT_ITEM_NO_S = dbNodes[c].InnerText;

    //                    }

    //                    string sql = "select * from bdm_se_order_size where ORG_ID='" + ORG_ID_S + "' and SE_ID='" + SE_ID_S + "' and SE_SEQ='" + SE_SEQ_S + "' and SIZE_NO='" + SIZE_NO_S + "'";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS
    //                        sql = "UPDATE  bdm_se_order_size set WORKORDER_NO='" + WORKORDER_NO_S + "',CR_SIZE='" + CR_SIZE_S + "',SIZE_SEQ=(select print_seq from Base097m where factory_size='" + SIZE_NO_S + "'),SE_QTY='" + SE_QTY_S + "',PRICE='" + PRICE_S + "',INSERT_DATE=to_date( '" + INSERT_DATE_S + "','yyyy-mm-dd'),LAST_DATE=to_date( '" + LAST_DATE_S + "','yyyy-mm-dd'),UPC='" + UPC_S + "',ITEM_NO='" + ITEM_NO_S + "',PARENT_ITEM_NO='" + PARENT_ITEM_NO_S + "'  where ORG_ID='" + ORG_ID_S + "' and SE_ID='" + SE_ID_S + "' and SE_SEQ='" + SE_SEQ_S + "' and SIZE_NO='" + SIZE_NO_S + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS
    //                        sql = "INSERT INTO bdm_se_order_size(ORG_ID,WORKORDER_NO,SE_ID,SE_SEQ,SIZE_NO,CR_SIZE,SIZE_SEQ,SE_QTY,PRICE,INSERT_DATE,LAST_DATE,UPC,ITEM_NO,PARENT_ITEM_NO)values ('" + ORG_ID_S + "','" + WORKORDER_NO_S + "','" + SE_ID_S + "','" + SE_SEQ_S + "','" + SIZE_NO_S + "','" + CR_SIZE_S + "',(select print_seq from Base097m where factory_size='" + SIZE_NO_S + "'),'" + SE_QTY_S + "','" + PRICE_S + "',to_date( '" + INSERT_DATE_S + "','yyyy-mm-dd'),to_date( '" + LAST_DATE_S + "','yyyy-mm-dd'),'" + UPC_S + "','" + ITEM_NO_S + "','" + PARENT_ITEM_NO_S + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }

    //                }

    //            }

    //            for (int p = 0; p < parentNode1.Count; p++)
    //            {
    //                dbNodes = parentNode1[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //bdm_se_order_master Table fields
    //                    int? ORG_ID_M = null;
    //                    string SE_ID_M = null;
    //                    string WORKORDER_NO_M = null;
    //                    int? SE_VER_M = null;
    //                    string SE_TYPE_M = null;
    //                    string SE_MARK_M = null;
    //                    string SE_CUSTID_M = null;
    //                    string PAY_CUSTID_M = null;
    //                    string ACC_CUSTID_M = null;
    //                    string MER_PO_M = null;
    //                    string SE_DAY_M = null;
    //                    string PROD_TYPE_M = null;
    //                    string PAY_NO_M = null;
    //                    string SEND_MODE_M = null;
    //                    string SEND_ADDR_M = null;
    //                    string NOTE_M = null;
    //                    int? STATUS_M = null;
    //                    string GRT_DEPT_M = null;
    //                    string GRT_USER_M = null;
    //                    string LAST_USER_M = null;
    //                    string LAST_DATE_M = null;
    //                    string SE_YEAR_M = null;
    //                    string CUSTORDER = null; //Customer Number
    //                    string SHIPCOUNTRY_CODE = null;//Shipping country code
    //                    string SHIPCOUNTRY_NAME = null;//Shipping country description
    //                    string FINALCOMFIRM_DATE = null;//final confirmed delivery date
    //                    string ORDER_STATUS = null;//Order Status
    //                    string DESCOUNTRY_CODE = null;//destination country code
    //                    string DESCOUNTRY_NAME = null;//destination country description
    //                    string SHIPCOUNTRY_EN = null;//Shipping country English description



    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //bdm_se_order_master Table fields
    //                        if (dbNodes[c].Name.Equals("VKORG"))
    //                            ORG_ID_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("VBELN"))
    //                            SE_ID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZZLH"))
    //                            WORKORDER_NO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSE_VER"))
    //                            SE_VER_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("AUART"))
    //                            SE_TYPE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSE_MARK"))
    //                            SE_MARK_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KUNNR"))
    //                            SE_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KUNNR2"))
    //                            PAY_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("KUNNR3"))
    //                            ACC_CUSTID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("BSTNK"))
    //                            MER_PO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ERDAT"))
    //                            SE_DAY_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPROD_TYPE"))
    //                            PROD_TYPE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZTERM"))
    //                            PAY_NO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("TRATY"))
    //                            SEND_MODE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("STRAS"))
    //                            SEND_ADDR_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZNOTE"))
    //                            NOTE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("GBSTK"))
    //                        {
    //                            if (dbNodes[c].InnerText == "9")
    //                            {
    //                                STATUS_M = 99;
    //                            }
    //                            else
    //                            {
    //                                STATUS_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                            }
    //                        }

    //                        else if (dbNodes[c].Name.Equals("DEPARTMENT"))
    //                            GRT_DEPT_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ERNAM"))
    //                            GRT_USER_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZLAST_USER"))
    //                            LAST_USER_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZUDATE"))
    //                            LAST_DATE_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZSE_MON"))
    //                            SE_YEAR_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZORDER"))
    //                            CUSTORDER = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("COUNTRY"))
    //                            SHIPCOUNTRY_CODE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LANDX"))
    //                            SHIPCOUNTRY_NAME = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZFND"))
    //                            FINALCOMFIRM_DATE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCSTATE"))
    //                            ORDER_STATUS = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LAND1"))
    //                            DESCOUNTRY_CODE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LANDX2"))
    //                            DESCOUNTRY_NAME = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LANDX2_E"))
    //                            SHIPCOUNTRY_EN = dbNodes[c].InnerText;
    //                    }
    //                    if (SE_QTY_I == 0)
    //                    {
    //                        STATUS_M = 99;
    //                    }

    //                    string sql = "select * from bdm_se_order_master where SE_ID='" + SE_ID_M + "'";


    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);


    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to WMS                           
    //                        sql = "UPDATE  bdm_se_order_master set ORG_ID='" + ORG_ID_M + "',WORKORDER_NO='" + WORKORDER_NO_M + "',SE_VER='" + SE_VER_M + "',SE_TYPE='" + SE_TYPE_M + "',SE_MARK='" + SE_MARK_M + "',SE_CUSTID='" + SE_CUSTID_M + "',PAY_CUSTID='" + PAY_CUSTID_M + "',ACC_CUSTID='" + ACC_CUSTID_M + "',MER_PO='" + MER_PO_M + "',SE_DAY= to_date( '" + SE_DAY_M + "','yyyy-mm-dd'),PROD_TYPE='" + PROD_TYPE_M + "',PAY_NO='" + PAY_NO_M + "',SEND_MODE='" + SEND_MODE_M + "',SEND_ADDR='" + SEND_ADDR_M + "',NOTE='" + NOTE_M + "',STATUS='" + STATUS_M + "',GRT_DEPT='" + GRT_DEPT_M + "',GRT_USER='" + GRT_USER_M + "',LAST_USER='" + LAST_USER_M + "',LAST_DATE=to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),SE_YEAR='" + SE_YEAR_M + "',CUSTORDER='" + CUSTORDER + "',SHIPCOUNTRY_CODE='" + SHIPCOUNTRY_CODE + "',SHIPCOUNTRY_NAME='" + SHIPCOUNTRY_NAME + "',FINALCOMFIRM_DATE='" + FINALCOMFIRM_DATE + "',ORDER_STATUS='" + ORDER_STATUS + "',DESCOUNTRY_CODE='" + DESCOUNTRY_CODE + "',DESCOUNTRY_NAME='" + DESCOUNTRY_NAME + "',SHIPCOUNTRY_EN='" + SHIPCOUNTRY_EN + "' where SE_ID='" + SE_ID_M + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to WMS

    //                        sql = "INSERT INTO bdm_se_order_master(ORG_ID,SE_ID,WORKORDER_NO,SE_VER,SE_TYPE ,SE_MARK,SE_CUSTID,PAY_CUSTID,ACC_CUSTID ,MER_PO ,SE_DAY,PROD_TYPE,PAY_NO,SEND_MODE ,SEND_ADDR,NOTE,STATUS,GRT_DEPT,GRT_USER,LAST_USER,LAST_DATE,SE_YEAR,CUSTORDER,SHIPCOUNTRY_CODE,SHIPCOUNTRY_NAME,FINALCOMFIRM_DATE,ORDER_STATUS,DESCOUNTRY_CODE,DESCOUNTRY_NAME,SHIPCOUNTRY_EN) " +
    //                        "values ('" + ORG_ID_M + "','" + SE_ID_M + "','" + WORKORDER_NO_M + "','" + SE_VER_M + "','" + SE_TYPE_M + "','" + SE_MARK_M + "','" + SE_CUSTID_M + "','" + PAY_CUSTID_M + "','" + ACC_CUSTID_M + "','" + MER_PO_M + "',to_date( '" + SE_DAY_M + "','yyyy-mm-dd'),'" + PROD_TYPE_M + "','" + PAY_NO_M + "','" + SEND_MODE_M + "','" + SEND_ADDR_M + "','" + NOTE_M + "','" + STATUS_M + "','" + GRT_DEPT_M + "','" + GRT_USER_M + "','" + LAST_USER_M + "',to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),'" + SE_YEAR_M + "','" + CUSTORDER + "','" + SHIPCOUNTRY_CODE + "','" + SHIPCOUNTRY_NAME + "','" + FINALCOMFIRM_DATE + "','" + ORDER_STATUS + "','" + DESCOUNTRY_CODE + "','" + DESCOUNTRY_NAME + "','" + SHIPCOUNTRY_EN + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }


    //                    /*if (STATUS_M == 9)
    //                    {
    //                        string sqlM = string.Format(@"delete from BDM_SE_ORDER_MASTER where SE_ID='{0}'", SE_ID_M);
    //                        OracleCommand cmdM = new OracleCommand(sqlM, conMES);
    //                        cmdM = new OracleCommand(sqlM, conMES);
    //                        cmdM.CommandType = CommandType.Text;
    //                        cmdM.ExecuteNonQuery();

    //                        string sqlD = string.Format(@"delete from BDM_SE_ORDER_ITEM where SE_ID='{0}'", SE_ID_M);
    //                        OracleCommand cmdD = new OracleCommand(sqlD, conMES);
    //                        cmdD = new OracleCommand(sqlD, conMES);
    //                        cmdD.CommandType = CommandType.Text;
    //                        cmdD.ExecuteNonQuery();

    //                        string sqlS = string.Format(@"delete from BDM_SE_ORDER_SIZE where SE_ID='{0}'", SE_ID_M);
    //                        OracleCommand cmdS = new OracleCommand(sqlS, conMES);
    //                        cmdS = new OracleCommand(sqlS, conMES);
    //                        cmdS.CommandType = CommandType.Text;
    //                        cmdS.ExecuteNonQuery();
    //                    }*/

    //                }

    //            }

    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }

    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //        //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    #endregion



    [WebMethod]
    public Cls_Data_Return SyncMES012_Sales_order_information(Cls_Data_Return objInp)  // Add by venkat 2023/05/20
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            //---------main3--------start--
            //UserCheck3(objInp);
            //---------main3--------end--

            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode1 = mesEnvConfig.SelectNodes("body/head/row");
            XmlNodeList parentNode2 = mesEnvConfig.SelectNodes("body/item_main/row");
            XmlNodeList parentNode3 = mesEnvConfig.SelectNodes("body/item_detail/row");

            conMES.Open();
            objTrans = conMES.BeginTransaction();

            if (parentNode1.Count > 0 && parentNode2.Count > 0 && parentNode3.Count > 0)
            {
                //IsValidXML = true;
                Decimal? SE_QTY_I = null;

                for (int p = 0; p < parentNode1.Count; p++)
                {
                    dbNodes = parentNode1[p].ChildNodes;
                    if (dbNodes.Count > 0)
                    {
                        //bdm_se_order_master Table fields
                        int? ORG_ID_M = null;
                        string SE_ID_M = null;
                        string WORKORDER_NO_M = null;
                        int? SE_VER_M = null;
                        string SE_TYPE_M = null;
                        string SE_MARK_M = null;
                        string SE_CUSTID_M = null;
                        string PAY_CUSTID_M = null;
                        string ACC_CUSTID_M = null;
                        string MER_PO_M = null;
                        string SE_DAY_M = null;
                        string PROD_TYPE_M = null;
                        string PAY_NO_M = null;
                        string SEND_MODE_M = null;
                        string SEND_ADDR_M = null;
                        string NOTE_M = null;
                        int? STATUS_M = null;
                        string GRT_DEPT_M = null;
                        string GRT_USER_M = null;
                        string LAST_USER_M = null;
                        string LAST_DATE_M = null;
                        string SE_YEAR_M = null;
                        string CUSTORDER = null; //客户编号
                        string SHIPCOUNTRY_CODE = null;//出货国家代码
                        string SHIPCOUNTRY_NAME = null;//出货国家描述
                        string FINALCOMFIRM_DATE = null;//最终确认交货日期
                        string ORDER_STATUS = null;//订单状态
                        string DESCOUNTRY_CODE = null;//目的国家代码
                        string DESCOUNTRY_NAME = null;//目的国家描述
                        string SHIPCOUNTRY_EN = null;//出货国家英文描述
                        string CUSTOMER_PO = null;//客户PO
                        string PO_AGGREGATOR = null;//PO Line Aggregator

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            //bdm_se_order_master Table fields
                            if (dbNodes[c].Name.Equals("VKORG"))
                                ORG_ID_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("VBELN"))
                                SE_ID_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZZLH"))
                                WORKORDER_NO_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZSE_VER"))
                                SE_VER_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("AUART"))
                                SE_TYPE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZSE_MARK"))
                                SE_MARK_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KUNNR"))
                                SE_CUSTID_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KUNNR2"))
                                PAY_CUSTID_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KUNNR3"))
                                ACC_CUSTID_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BSTNK"))
                                MER_PO_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ERDAT"))
                                SE_DAY_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPROD_TYPE"))
                                PROD_TYPE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTERM"))
                                PAY_NO_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("TRATY"))
                                SEND_MODE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STRAS"))
                                SEND_ADDR_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZNOTE"))
                                NOTE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("GBSTK"))
                            {
                                if (dbNodes[c].InnerText == "9")
                                {
                                    STATUS_M = 99;
                                }
                                else
                                {
                                    STATUS_M = Convert.ToInt32(dbNodes[c].InnerText);
                                }
                            }

                            else if (dbNodes[c].Name.Equals("DEPARTMENT"))
                                GRT_DEPT_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ERNAM"))
                                GRT_USER_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZLAST_USER"))
                                LAST_USER_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZUDATE"))
                                LAST_DATE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZSE_MON"))
                                SE_YEAR_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZORDER"))
                                CUSTORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("COUNTRY"))
                                SHIPCOUNTRY_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LANDX"))
                                SHIPCOUNTRY_NAME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZFND"))
                                FINALCOMFIRM_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCSTATE"))
                                ORDER_STATUS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAND1"))
                                DESCOUNTRY_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LANDX2"))
                                DESCOUNTRY_NAME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LANDX2_E"))
                                SHIPCOUNTRY_EN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPONO"))
                                CUSTOMER_PO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPLA"))
                                PO_AGGREGATOR = dbNodes[c].InnerText;
                        }
                        //if (SE_QTY_I == 0)
                        //{
                        //    STATUS_M = 99;
                        //}
                        string sql_checkM = "";
                        if (string.IsNullOrEmpty(MER_PO_M))
                            sql_checkM = $@"SELECT SE_ID, MER_PO FROM BDM_SE_ORDER_MASTER WHERE SE_ID = '{SE_ID_M}'";
                        else
                            sql_checkM = $@"SELECT SE_ID, MER_PO FROM BDM_SE_ORDER_MASTER WHERE SE_ID = '{SE_ID_M}' OR MER_PO = '{MER_PO_M}'";


                        OracleCommand cmd = new OracleCommand(sql_checkM, conMES);
                        cmd.CommandType = CommandType.Text;
                        OracleDataAdapter da = new OracleDataAdapter(cmd);
                        DataTable dtcheck = new DataTable();
                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            for (int k = 0; k < dtcheck.Rows.Count; k++)
                            {
                                string se_id_old = dtcheck.Rows[k]["SE_ID"].ToString();

                                //Delete old data in bdm_se_order_master, bdm_se_order_item, bdm_se_order_size tables
                                string delete_sql_m = $@"delete from bdm_se_order_master where se_id = '{se_id_old}'";
                                cmd = new OracleCommand(delete_sql_m, conMES);
                                cmd.ExecuteNonQuery();

                                string delete_sql_item = $@"delete from bdm_se_order_item where se_id = '{se_id_old}'";
                                cmd = new OracleCommand(delete_sql_item, conMES);
                                cmd.ExecuteNonQuery();

                                string delete_sql_size = $@"delete from bdm_se_order_size where se_id = '{se_id_old}'";
                                cmd = new OracleCommand(delete_sql_size, conMES);
                                cmd.ExecuteNonQuery();
                            }
                        }

                        string insert_sql_m = $@"INSERT INTO BDM_SE_ORDER_MASTER(ORG_ID,SE_ID,WORKORDER_NO,SE_VER,SE_TYPE,SE_MARK,SE_CUSTID,PAY_CUSTID,ACC_CUSTID,MER_PO,SE_DAY,PROD_TYPE,
   PAY_NO,SEND_MODE,SEND_ADDR,NOTE,STATUS,GRT_DEPT,GRT_USER,LAST_USER,LAST_DATE,SE_YEAR,CUSTORDER,SHIPCOUNTRY_CODE,SHIPCOUNTRY_NAME,FINALCOMFIRM_DATE,ORDER_STATUS,DESCOUNTRY_CODE,
   DESCOUNTRY_NAME,SHIPCOUNTRY_EN,CUSTOMER_PO,PO_AGGREGATOR)
VALUES
  ('{ORG_ID_M}','{SE_ID_M}','{WORKORDER_NO_M}','{SE_VER_M}','{SE_TYPE_M}','{SE_MARK_M}','{SE_CUSTID_M}','{PAY_CUSTID_M}','{ACC_CUSTID_M}','{MER_PO_M}',TO_DATE('{SE_DAY_M}', 'yyyy-mm-dd'),
  '{PROD_TYPE_M}','{PAY_NO_M}','{SEND_MODE_M}','{SEND_ADDR_M}','{NOTE_M}','{STATUS_M}','{GRT_DEPT_M}','{GRT_USER_M}','{LAST_USER_M}',TO_DATE('{LAST_DATE_M}', 'yyyy-mm-dd'),'{SE_YEAR_M}',
  '{CUSTORDER}','{SHIPCOUNTRY_CODE}','{SHIPCOUNTRY_NAME}','{FINALCOMFIRM_DATE}','{ORDER_STATUS}','{DESCOUNTRY_CODE}','{DESCOUNTRY_NAME}','{SHIPCOUNTRY_EN}','{CUSTOMER_PO}','{PO_AGGREGATOR}')"; // C#
                        cmd = new OracleCommand(insert_sql_m, conMES);
                        cmd.CommandType = CommandType.Text;
                        cmd.ExecuteNonQuery();
                        insertcount++;
                    }
                }

                for (int p = 0; p < parentNode2.Count; p++)
                {
                    dbNodes = parentNode2[p].ChildNodes;
                    if (dbNodes.Count > 0)
                    {
                        //bdm_se_order_item Table fields
                        int? ORG_ID_I = null;
                        string SE_ID_I = null;
                        string WORKORDER_NO_I = null;
                        int? SE_SEQ_I = null;
                        int? SE_VER_I = null;
                        string SE_MARK_I = null;
                        string SHOE_NO_I = null;
                        string PROD_NO_I = null;
                        string PACK_TYPE_I = null;
                        //Decimal? SE_QTY_I = null;
                        string CR_REQDATE_I = null;
                        string NST_I = null;
                        string NLT_I = null;
                        int? STATUS_I = null;
                        string NOTE_I = null;
                        string STD_DELIVERY_I = null;
                        string COLUMN7_I = null;
                        string LAST_DATE_I = null;
                        int? YG_QTY_I = null;
                        string ORDER_LEVEL_I = null;
                        string COL9_I = null;
                        string COL10_I = null;
                        string INSERT_DATE_I = null;
                        Decimal? LD_QTY_I = null;
                        string HOLD_OUT_I = null;
                        string RTC_I = null;
                        string LPD_I = null;
                        string LT_INFO_I = null;
                        string UNIT_I = null;
                        Decimal? SP_QTY_I = null;
                        string AS_FACTORY_I = null;
                        string COLUMN1_I = null;
                        string COLUMN2_I = null;
                        string COLUMN5_I = null;
                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            //bdm_se_order_item Table fields
                            if (dbNodes[c].Name.Equals("VKORG"))
                                ORG_ID_I = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("VBELN"))
                                SE_ID_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZZLH"))
                                WORKORDER_NO_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("POSNR"))
                                SE_SEQ_I = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZSE_VER"))
                                SE_VER_I = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZSE_MARK"))
                                SE_MARK_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMATNR"))
                                SHOE_NO_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                PROD_NO_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPACK_TYPE"))
                                PACK_TYPE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KWMENG"))
                                SE_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZCRD"))
                                CR_REQDATE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPSDD"))
                                NST_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPODD"))
                                NLT_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZSTATUS"))
                                STATUS_I = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ABGRU"))
                                NOTE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZSTD_D"))
                                STD_DELIVERY_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCLIENTN"))
                                COLUMN7_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZUDATE"))
                                LAST_DATE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZYG_QTY"))
                                YG_QTY_I = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZORDER_LEVEL"))
                                ORDER_LEVEL_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCOL9"))
                                COL9_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCOL10"))
                                COL10_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ERDAT"))
                                INSERT_DATE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZLD_QTY"))
                                LD_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZHOLD_OUT"))
                                HOLD_OUT_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZRTC"))
                                RTC_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZLPD"))
                                LPD_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZLT"))
                                LT_INFO_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VRKME"))
                                UNIT_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZSP_QTY"))
                                SP_QTY_I = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZFACTORY"))
                                AS_FACTORY_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("COLUMN1"))
                                COLUMN1_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KWMENG2"))
                                COLUMN2_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPCART"))
                                COLUMN5_I = dbNodes[c].InnerText;
                        }

                        //If the judgment quantity is changed to 0, the status is changed to 99
                        if (SE_QTY_I == 0)
                        {
                            STATUS_I = 99;

                            //Update M table status
                            string update_sql_m = $@"UPDATE BDM_SE_ORDER_MASTER SET STATUS = '99' WHERE SE_ID = '{SE_ID_I}'";
                            OracleCommand cmd_m = new OracleCommand(update_sql_m, conMES);
                            cmd_m.CommandType = CommandType.Text;
                            cmd_m = new OracleCommand(update_sql_m, conMES);
                            cmd_m.ExecuteNonQuery();
                        }

                        string insert_item_sql = $@"INSERT INTO BDM_SE_ORDER_ITEM
  (ORG_ID,SE_ID,WORKORDER_NO,SE_SEQ,SE_VER,SE_MARK,SHOE_NO,PROD_NO,PACK_TYPE,SE_QTY,CR_REQDATE,NST,NLT,STATUS,NOTE,STD_DELIVERY,COLUMN7,LAST_DATE,YG_QTY,
   ORDER_LEVEL,COL9,COL10,INSERT_DATE,LD_QTY,HOLD_OUT,RTC,LPD,LT_INFO,UNIT,SP_QTY,AS_FACTORY,COLUMN1,COLUMN2,COLUMN5)
VALUES
  ('{ORG_ID_I}','{SE_ID_I}','{WORKORDER_NO_I}','{SE_SEQ_I}','{SE_VER_I}','{SE_MARK_I}','{SHOE_NO_I}','{PROD_NO_I}','{PACK_TYPE_I}','{SE_QTY_I}',TO_DATE('{CR_REQDATE_I}', 'yyyy-mm-dd'),
   TO_DATE('{NST_I}', 'yyyy-mm-dd'),TO_DATE('{NLT_I}', 'yyyy-mm-dd'),'{STATUS_I}','{NOTE_I}',TO_DATE('{STD_DELIVERY_I}', 'yyyy-mm-dd'),'{COLUMN7_I}',TO_DATE('{LAST_DATE_I}', 'yyyy-mm-dd'),
   '{YG_QTY_I}','{ORDER_LEVEL_I}','{COL9_I}','{COL10_I}',TO_DATE('{INSERT_DATE_I}', 'yyyy-mm-dd'),'{LD_QTY_I}',TO_DATE('{HOLD_OUT_I}', 'yyyy-mm-dd'),TO_DATE('{RTC_I}', 'yyyy-mm-dd'),
   TO_DATE('{LPD_I}', 'yyyy-mm-dd'),'{LT_INFO_I}','{UNIT_I}','{SP_QTY_I}','{AS_FACTORY_I}','{COLUMN1_I}','{COLUMN2_I}','{COLUMN5_I}')"; // C#
                        OracleCommand cmd = new OracleCommand(insert_item_sql, conMES);
                        cmd.CommandType = CommandType.Text;
                        cmd.ExecuteNonQuery();
                        insertcount++;
                    }
                }

                for (int p = 0; p < parentNode3.Count; p++)
                {
                    dbNodes = parentNode3[p].ChildNodes;
                    if (dbNodes.Count > 0)
                    {
                        //bdm_se_order_size Table fields
                        int? ORG_ID_S = null;
                        string WORKORDER_NO_S = null;
                        string SE_ID_S = null;
                        int? SE_SEQ_S = null;
                        string SIZE_NO_S = null;
                        string CR_SIZE_S = null;
                        int? SIZE_SEQ_S = null;
                        Decimal? SE_QTY_S = null;
                        Decimal? PRICE_S = null;
                        string INSERT_DATE_S = null;
                        string LAST_DATE_S = null;
                        string UPC_S = null;
                        string ITEM_NO_S = null;
                        string PARENT_ITEM_NO_S = null;
                        string PO_SEQ = null;

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            //bdm_se_order_size Table fields
                            if (dbNodes[c].Name.Equals("VKORG"))
                                ORG_ID_S = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZZLH"))
                                WORKORDER_NO_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VBELN"))
                                SE_ID_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("POSNR"))
                                SE_SEQ_S = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("WRF_CHARSTC2"))
                                SIZE_NO_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCR_SIZE"))
                                CR_SIZE_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SRTPO"))
                                SIZE_SEQ_S = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("KWMENG"))
                                SE_QTY_S = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("NETPR"))
                                PRICE_S = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ERDAT"))
                                INSERT_DATE_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZUDATE"))
                                LAST_DATE_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZUPC"))
                                UPC_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                ITEM_NO_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMATNR"))
                                PARENT_ITEM_NO_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPLI"))
                                PO_SEQ = dbNodes[c].InnerText;
                        }

                        string inser_sql_size = $@"INSERT INTO BDM_SE_ORDER_SIZE (ORG_ID,WORKORDER_NO,SE_ID,SE_SEQ,SIZE_NO,CR_SIZE,SIZE_SEQ,SE_QTY,PRICE,INSERT_DATE,LAST_DATE,UPC,ITEM_NO,PARENT_ITEM_NO,PO_SEQ)
VALUES('{ORG_ID_S}','{WORKORDER_NO_S}','{SE_ID_S}','{SE_SEQ_S}','{SIZE_NO_S}','{CR_SIZE_S}',(SELECT PRINT_SEQ FROM BASE097M WHERE FACTORY_SIZE = '{SIZE_NO_S}'),'{SE_QTY_S}',
   '{PRICE_S}',TO_DATE('{INSERT_DATE_S}', 'yyyy-mm-dd'),TO_DATE('{LAST_DATE_S}', 'yyyy-mm-dd'),'{UPC_S}','{ITEM_NO_S}','{PARENT_ITEM_NO_S}','{PO_SEQ}')"; // C#
                        OracleCommand cmd = new OracleCommand(inser_sql_size, conMES);
                        cmd.CommandType = CommandType.Text;
                        cmd.ExecuteNonQuery();
                        insertcount++;
                    }
                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";
            }

            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true)
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES013_ProductionOrderBasicInformation(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string ORG = null;
                        string PRODUCTION_ORDER = null;
                        string UDF01 = null;
                        string MATERIAL_NO = null;
                        string UDF02 = null;
                        string MATERIAL_SPECIFICATIONS = null;
                        string DATE_START_PLAN = null;
                        string DATE_FINISH_PLAN = null;
                        string ORDER_TYPE = null;
                        string SALES_ORDER = null;
                        string SALES_SEQ = null;
                        string UDF03 = null;
                        string UDF10 = null;
                        string PRINT1 = null;
                        string UDF05 = null;
                        decimal? QTY = null;
                        string UNIT = null;
                        string UDF06 = null;
                        string UDF07 = null;
                        string UDF08 = null;
                        string UDF09 = null;
                        string DOSUREBY = null;
                        string DOSUREDATETIME = null;
                        string UDF04 = null;
                        string STATUS = null;

                        string SUB_PRODUCTION_ORDER = null;
                        string MAIN_PRODUCTION_ORDER = null;
                        string CUTTING_DEPT = null;
                        string STICKING_DEPT = null;

                        //string PRODUCTION_ORDER_S = null;
                        string PLAN_SEQ = null;
                        string ART_NO = null;
                        string SALE_ORDER = null;
                        decimal? QTY_S = null;
                        string MOLD_NO = null;
                        string CR_REQDATE = null;





                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("ORG"))
                                ORG = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PRODUCTION_ORDER"))
                                PRODUCTION_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF01"))
                                UDF01 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_NO"))
                                MATERIAL_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF02"))
                                UDF02 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_SPECIFICATIONS"))
                                MATERIAL_SPECIFICATIONS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DATE_START_PLAN"))
                                DATE_START_PLAN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DATE_FINISH_PLAN"))
                                DATE_FINISH_PLAN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ORDER_TYPE"))
                                ORDER_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SALES_ORDER"))
                                SALES_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SALES_SEQ"))
                                SALES_SEQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF03"))
                                UDF03 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF10"))
                                UDF10 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PRINT1"))
                                PRINT1 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF05"))
                                UDF05 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("QTY"))
                                QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("UNIT"))
                                UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF06"))
                                UDF06 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF07"))
                                UDF07 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF08"))
                                UDF08 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF09"))
                                UDF09 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DOSUREBY"))
                                DOSUREBY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DOSUREDATETIME"))
                                DOSUREDATETIME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF04"))
                                UDF04 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STATUS"))
                                STATUS = dbNodes[c].InnerText;

                            else if (dbNodes[c].Name.Equals("SUB_PRODUCTION_ORDER"))
                                SUB_PRODUCTION_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MAIN_PRODUCTION_ORDER"))
                                MAIN_PRODUCTION_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CUTTING_DEPT"))
                                CUTTING_DEPT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STICKING_DEPT"))
                                STICKING_DEPT = dbNodes[c].InnerText;

                            //else if (dbNodes[c].Name.Equals("PRODUCTION_ORDER_SALE"))
                            //    PRODUCTION_ORDER_S = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PLAN_SEQ"))
                                PLAN_SEQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ART_NO"))
                                ART_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SALE_ORDER"))
                                SALE_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("QTY_S"))
                                QTY_S = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("MOLD_NO"))
                                MOLD_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CR_REQDATE"))
                                CR_REQDATE = dbNodes[c].InnerText;
                        }




                        string sql = "select * from MES010M where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and ORG ='" + ORG + "' and MATERIAL_NO='" + MATERIAL_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to WMS
                            sql = "UPDATE  MES010M set UDF01='" + UDF01 + "',UDF02='" + UDF02 + "',MATERIAL_SPECIFICATIONS ='" + MATERIAL_SPECIFICATIONS + "',DATE_START_PLAN =to_char(to_date('" + DATE_START_PLAN + "','yyyy/mm/dd'),'yyyy/mm/dd'),DATE_FINISH_PLAN =to_char(to_date('" + DATE_FINISH_PLAN + "','yyyy/mm/dd'),'yyyy/mm/dd'),ORDER_TYPE ='" + ORDER_TYPE + "',SALES_ORDER ='" + SALES_ORDER + "',SALES_SEQ ='" + SALES_SEQ + "',UDF03 ='" + UDF03 + "',UDF10 ='" + UDF10 + "',PRINT1 ='" + PRINT1 + "',UDF05 ='" + UDF05 + "',QTY ='" + QTY + "',UNIT ='" + UNIT + "',UDF06 ='" + UDF06 + "',UDF07 ='" + UDF07 + "',UDF08 ='" + UDF08 + "',UDF09 ='" + UDF09 + "',DOSUREBY ='" + DOSUREBY + "',DOSUREDATETIME =to_char(to_date('" + DOSUREDATETIME + "','yyyy/mm/dd'),'yyyy/mm/dd'),UDF04 ='" + UDF04 + "',STATUS ='" + STATUS + "', SAP_SYNC_DATE=sysdate where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and ORG ='" + ORG + "' and MATERIAL_NO='" + MATERIAL_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to WMS
                            sql = "INSERT INTO MES010M(ORG,PRODUCTION_ORDER,UDF01,MATERIAL_NO,UDF02,MATERIAL_SPECIFICATIONS,DATE_START_PLAN,DATE_FINISH_PLAN,ORDER_TYPE,SALES_ORDER,SALES_SEQ,UDF03,UDF10,PRINT1,UDF05,QTY,UNIT,UDF06,UDF07,UDF08,UDF09,DOSUREBY,DOSUREDATETIME,UDF04,STATUS,SAP_SYNC_DATE)" +
                                " VALUES ('" + ORG + "','" + PRODUCTION_ORDER + "','" + UDF01 + "','" + MATERIAL_NO + "','" + UDF02 + "','" + MATERIAL_SPECIFICATIONS + "',to_char(to_date('" + DATE_START_PLAN + "','yyyy/mm/dd'),'yyyy/mm/dd'),to_char(to_date('" + DATE_FINISH_PLAN + "','yyyy/mm/dd'),'yyyy/mm/dd'),'" + ORDER_TYPE + "','" + SALES_ORDER + "','" + SALES_SEQ + "','" + UDF03 + "','" + UDF10 + "','" + PRINT1 + "','" + UDF05 + "','" + QTY + "','" + UNIT + "','" + UDF06 + "','" + UDF07 + "','" + UDF08 + "','" + UDF09 + "','" + DOSUREBY + "',to_char(to_date('" + DOSUREDATETIME + "','yyyy/mm/dd'),'yyyy/mm/dd'),'" + UDF04 + "','" + STATUS + "',sysdate)"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }

                        if ((CUTTING_DEPT != "" && STICKING_DEPT == "") || (CUTTING_DEPT == "" && STICKING_DEPT != ""))
                        {
                            throw new ApplicationException("Cannot insert: CUTTING_DEPT or STICKING_DEPT having null value..");
                        }
                        else if (CUTTING_DEPT == "" && STICKING_DEPT == "")
                        {

                        }
                        else
                        {
                            sql = "select * from SAP_CUTANDSTICK where CUTTING_DEPT='" + CUTTING_DEPT + "' and STICKING_DEPT='" + STICKING_DEPT + "' and SUB_PRODUCTION_ORDER='" + SUB_PRODUCTION_ORDER + "'";

                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;

                            da = new OracleDataAdapter(cmd);

                            dtcheck = new DataTable();

                            da.Fill(dtcheck);


                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to WMS
                                sql = "UPDATE  SAP_CUTANDSTICK set MAIN_PRODUCTION_ORDER ='" + MAIN_PRODUCTION_ORDER + "' where CUTTING_DEPT='" + CUTTING_DEPT + "' and STICKING_DEPT='" + STICKING_DEPT + "' and SUB_PRODUCTION_ORDER='" + SUB_PRODUCTION_ORDER + "' ";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to WMS
                                sql = "INSERT INTO SAP_CUTANDSTICK(ID,SUB_PRODUCTION_ORDER,MAIN_PRODUCTION_ORDER,CUTTING_DEPT,STICKING_DEPT)" +
                                    " VALUES ((select nvl(max(id),0)+1 as ID from SAP_CUTANDSTICK),'" + SUB_PRODUCTION_ORDER + "','" + MAIN_PRODUCTION_ORDER + "','" + CUTTING_DEPT + "','" + STICKING_DEPT + "')"; // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }
                        }



                        if (SALE_ORDER == "")
                        {

                        }
                        else
                        {
                            sql = "select * from mes010m_sale_ord_date where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and SALE_ORDER='" + SALE_ORDER + "' ";

                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;

                            da = new OracleDataAdapter(cmd);

                            dtcheck = new DataTable();

                            da.Fill(dtcheck);


                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to WMS
                                sql = "UPDATE  mes010m_sale_ord_date set  PLAN_SEQ ='" + PLAN_SEQ + "',ART_NO='" + ART_NO + "',QTY='" + QTY_S + "',MOLD_NO='" + MOLD_NO + "',CR_REQDATE=to_date('" + CR_REQDATE + "','yyyy-mm-dd') where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and PLAN_SEQ ='" + PLAN_SEQ + "'";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to WMS
                                sql = "INSERT INTO mes010m_sale_ord_date(PRODUCTION_ORDER,PLAN_SEQ,ART_NO,SALE_ORDER,QTY,MOLD_NO,CR_REQDATE)" +
                                    " VALUES ('" + PRODUCTION_ORDER + "','" + PLAN_SEQ + "','" + ART_NO + "','" + SALE_ORDER + "','" + QTY_S + "','" + MOLD_NO + "',to_date('" + CR_REQDATE + "','yyyy-mm-dd'))"; // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }
                        }
                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";
            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES013_ProductionOrderBOMInformation(Cls_Data_Return objInp)
    {
        bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string PRODUCTION_ORDER = null;
                        string ORDERBOM_CODE = null;
                        string ORDERBOM_LINENO = null;
                        string MATERIAL_NO2 = null;
                        string ORG = null;
                        string UDF01 = null;
                        string UDF02 = null;
                        string UDF03 = null;
                        string QTY = null;
                        string UDF04 = null;
                        string UDF05 = null;
                        string ISDELETE = null;
                        string RESERVED_LINENO = null;



                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("PRODUCTION_ORDER"))
                                PRODUCTION_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ORDERBOM_CODE"))
                                ORDERBOM_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ORDERBOM_LINENO"))
                                ORDERBOM_LINENO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_NO2"))
                                MATERIAL_NO2 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ORG"))
                                ORG = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF01"))
                                UDF01 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF02"))
                                UDF02 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF03"))
                                UDF03 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("QTY"))
                                QTY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF04"))
                                UDF04 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF05"))
                                UDF05 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ISDELETE"))
                                ISDELETE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("RESERVED_LINENO"))
                                RESERVED_LINENO = dbNodes[c].InnerText;
                        }


                        string sql = "select * from MES010A4 where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and ORDERBOM_CODE ='" + ORDERBOM_CODE + "' and ORDERBOM_LINENO='" + ORDERBOM_LINENO + "' and RESERVED_LINENO='" + RESERVED_LINENO + "'";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to WMS
                            sql = "UPDATE  MES010A4 set MATERIAL_NO2='" + MATERIAL_NO2 + "',ORG='" + ORG + "',UDF01 ='" + UDF01 + "',UDF02 ='" + UDF02 + "',UDF03 ='" + UDF03 + "',QTY ='" + QTY + "',UDF04 ='" + UDF04 + "',UDF05 ='" + UDF05 + "',ISDELETE ='" + ISDELETE + "',RESERVED_LINENO ='" + RESERVED_LINENO + "' where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and ORDERBOM_CODE ='" + ORDERBOM_CODE + "' and ORDERBOM_LINENO='" + ORDERBOM_LINENO + "' and RESERVED_LINENO='" + RESERVED_LINENO + "'";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to WMS
                            sql = "INSERT INTO MES010A4(PRODUCTION_ORDER,OrderBOM_Code,OrderBOM_LineNo,material_no2,org,UDF01,UDF02,UDF03,QTY,UDF04,UDF05,ISDELETE,RESERVED_LINENO)" +
                                " VALUES ('" + PRODUCTION_ORDER + "','" + ORDERBOM_CODE + "','" + ORDERBOM_LINENO + "','" + MATERIAL_NO2 + "','" + ORG + "','" + UDF01 + "','" + UDF02 + "','" + UDF03 + "','" + QTY + "','" + UDF04 + "','" + UDF05 + "','" + ISDELETE + "','" + RESERVED_LINENO + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            if (IsValidXML == true)
                objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            if (IsValidXML == true)
                objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES013_ProductionOrderProcessRouteInformation(Cls_Data_Return objInp)
    {
        bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string PRODUCTION_ORDER = null;
                        string SORTING = null;
                        string UDF04 = null;
                        string PROCEDURE_NO = null;
                        string PROCEDURE_NAME = null;
                        string UDF05 = null;
                        string PROCEDURE_DESCRIPTION = null;
                        string WORK_CENTER = null;
                        decimal? UDF01 = null;
                        string UDF02 = null;
                        string ORG = null;
                        string CREATEBY = null;
                        string CREATEDATE = null;
                        string CREATETIME = null;
                        string MODIFYBY = null;
                        string MODIFYDATE = null;
                        string MODIFYTIME = null;
                        string DELETEBY = null;
                        string DELETEDATE = null;
                        string DELETETIME = null;
                        string ISDELETE = null;
                        string UDF03 = null;

                        //string PRODUCTION_ORDER_P = null;
                        string SORTING_P = null;
                        string SUB_PROCEDURE = null;
                        string SEQUENCE = null;
                        string BOM_NO = null;
                        string DELETE_SEQ = null;



                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("PRODUCTION_ORDER"))
                                PRODUCTION_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SORTING"))
                                SORTING = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF04"))
                            {
                                if (dbNodes[c].InnerText == "" || dbNodes[c].InnerText == null)
                                    UDF04 = SORTING;
                                else
                                    UDF04 = dbNodes[c].InnerText;
                            }
                            else if (dbNodes[c].Name.Equals("PROCEDURE_NO"))
                                PROCEDURE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PROCEDURE_NAME"))
                                PROCEDURE_NAME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF05"))
                                UDF05 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PROCEDURE_DESCRIPTION"))
                                PROCEDURE_DESCRIPTION = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WORK_CENTER"))
                                WORK_CENTER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF01"))
                                UDF01 = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("UDF02"))
                                UDF02 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ORG"))
                                ORG = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATEBY"))
                                CREATEBY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATEDATE"))
                                CREATEDATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATETIME"))
                                CREATETIME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MODIFYBY"))
                                MODIFYBY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MODIFYDATE"))
                                MODIFYDATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MODIFYTIME"))
                                MODIFYTIME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DELETEBY"))
                                DELETEBY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DELETEDATE"))
                                DELETEDATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DELETETIME"))
                                DELETETIME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ISDELETE"))
                                ISDELETE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UDF03"))
                                UDF03 = dbNodes[c].InnerText;

                            //else if (dbNodes[c].Name.Equals("PRODUCTION_ORDER_P"))
                            //    PRODUCTION_ORDER_P = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SORTING_P"))
                                SORTING_P = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SUB_PROCEDURE"))
                            {
                                if (dbNodes[c].InnerText == "" || dbNodes[c].InnerText == null)
                                    SUB_PROCEDURE = SORTING_P;
                                else
                                    SUB_PROCEDURE = dbNodes[c].InnerText;
                            }
                            else if (dbNodes[c].Name.Equals("SEQUENCE"))
                                SEQUENCE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BOM_NO"))
                                BOM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DELETE_SEQ"))
                                DELETE_SEQ = dbNodes[c].InnerText;
                        }


                        string sql = "select * from MES010A1 where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and SORTING ='" + SORTING + "' and ORG ='" + ORG + "' and UDF04='" + UDF04 + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to WMS
                            sql = "UPDATE  MES010A1 set PROCEDURE_NO='" + PROCEDURE_NO + "',PROCEDURE_NAME='" + PROCEDURE_NAME + "',UDF05 ='" + UDF05 + "',PROCEDURE_DESCRIPTION ='" + PROCEDURE_DESCRIPTION + "',WORK_CENTER ='" + WORK_CENTER + "',UDF01 ='" + UDF01 + "',UDF02 ='" + UDF02 + "',CREATEBY ='" + CREATEBY + "',CREATEDATE =to_date('" + CREATEDATE + "','yyyy-mm-dd'),CREATETIME ='" + CREATETIME + "',MODIFYBY ='" + MODIFYBY + "',MODIFYDATE =to_date('" + MODIFYDATE + "','yyyy-mm-dd'),MODIFYTIME ='" + MODIFYTIME + "',DELETEBY ='" + DELETEBY + "',DELETEDATE =to_date('" + DELETEDATE + "','yyyy-mm-dd'),DELETETIME ='" + DELETETIME + "',ISDELETE ='" + ISDELETE + "',UDF03 ='" + UDF03 + "' where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and SORTING ='" + SORTING + "' and ORG ='" + ORG + "' and UDF04='" + UDF04 + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to WMS
                            sql = "INSERT INTO MES010A1(PRODUCTION_ORDER,sorting,UDF04,procedure_no,procedure_name,UDF05,procedure_description,work_center,UDF01,UDF02,ORG,CREATEBY,CREATEDATE,CREATETIME,MODIFYBY,MODIFYDATE,MODIFYTIME,DELETEBY,DELETEDATE,DELETETIME,ISDELETE,UDF03)" +
                                " VALUES ('" + PRODUCTION_ORDER + "','" + SORTING + "','" + UDF04 + "','" + PROCEDURE_NO + "','" + PROCEDURE_NAME + "','" + UDF05 + "','" + PROCEDURE_DESCRIPTION + "','" + WORK_CENTER + "','" + UDF01 + "','" + UDF02 + "','" + ORG + "','" + CREATEBY + "',to_date('" + CREATEDATE + "','yyyy-mm-dd'),'" + CREATETIME + "','" + MODIFYBY + "',to_date('" + MODIFYDATE + "','yyyy-mm-dd'),'" + MODIFYTIME + "','" + DELETEBY + "',to_date('" + DELETEDATE + "','yyyy-mm-dd'),'" + DELETETIME + "','" + ISDELETE + "','" + UDF03 + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }

                        if (SORTING_P == null || SORTING_P == "")
                        {

                        }
                        else
                        {
                            sql = "select * from MES010A1_PART where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and SORTING ='" + SORTING_P + "' and SUB_PROCEDURE='" + SUB_PROCEDURE + "' and BOM_NO='" + BOM_NO + "' ";

                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;

                            da = new OracleDataAdapter(cmd);

                            dtcheck = new DataTable();

                            da.Fill(dtcheck);


                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to WMS
                                sql = "UPDATE  MES010A1_PART set SEQUENCE='" + SEQUENCE + "',DELETE_SEQ ='" + DELETE_SEQ + "' where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' and SORTING ='" + SORTING_P + "' and SUB_PROCEDURE='" + SUB_PROCEDURE + "' and BOM_NO='" + BOM_NO + "' ";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to WMS
                                sql = "INSERT INTO MES010A1_PART(PRODUCTION_ORDER,SORTING,Sub_procedure,SEQUENCE,BOM_NO,DELETE_SEQ)" +
                                    " VALUES ('" + PRODUCTION_ORDER + "','" + SORTING_P + "','" + SUB_PROCEDURE + "','" + SEQUENCE + "','" + BOM_NO + "','" + DELETE_SEQ + "')"; // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }
                        }



                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            if (IsValidXML == true)
                objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            if (IsValidXML == true)
                objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES014_ProcessOutsource(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string ORG_ID_M = null;
                        string ORDER_NO = null;
                        string VEND_NO = null;
                        string ORD_DATE = null;
                        string ORDER_TYPE = null;
                        string CUR_NO = null;
                        string STATUS = "7";
                        string REMARK = null;
                        string MRP_CODE = null;
                        string INSERT_DATE_M = null;
                        string LAST_DATE_M = null;
                        string interface_no = null;

                        string itORDER_NO = null;
                        decimal? ORDER_SEQ = null;
                        string ORG_ID_I = null;
                        string STOC_NO = null;
                        string ITEM_NO = null;
                        string Description_ShortText = null;
                        string PR_UNIT = null;
                        decimal? ORD_QTY = null;
                        decimal? ALLOW_QTY = null;
                        decimal? RCPT_QTY = 0;
                        decimal? RETURN_QTY = 0;
                        string ORDER_LEVEL = null;
                        string PART_NO = null;
                        string PR_SIZE = null;
                        string PLAN_DATE = null;
                        string NOTE = null;
                        string GIVE_YN = null;
                        string INSERT_DATE_I = null;
                        string LAST_DATE_I = null;
                        string IS_MTO = null;
                        string SALES_ORDER = null;
                        string WorkOrder_No = null;
                        string Procedure_No = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("WERKS_M"))
                                ORG_ID_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EBELN_M"))
                                ORDER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LIFNR"))
                                VEND_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BEDAT"))
                                ORD_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BSART"))
                                ORDER_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PEINH"))
                                CUR_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("REMARK"))
                                REMARK = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SUBMI"))
                                MRP_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT_M_1"))
                                INSERT_DATE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT_M_2"))
                                LAST_DATE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INTERFACE_NO"))
                                interface_no = dbNodes[c].InnerText;

                            else if (dbNodes[c].Name.Equals("EBELN_I"))
                                itORDER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EBELP"))
                            {
                                if (dbNodes[c].InnerText == null || dbNodes[c].InnerText == "")
                                    ORDER_SEQ = null;
                                else
                                    ORDER_SEQ = Convert.ToDecimal(dbNodes[c].InnerText);
                            }
                            else if (dbNodes[c].Name.Equals("WERKS_I"))
                                ORG_ID_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LGORT"))
                                STOC_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("TXZ01"))
                                Description_ShortText = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LMEIN"))
                                PR_UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MENGE"))
                            {
                                if (dbNodes[c].InnerText == null || dbNodes[c].InnerText == "")
                                    ORD_QTY = null;
                                else
                                    ORD_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            }
                            else if (dbNodes[c].Name.Equals("ZDSHSL"))
                            {
                                if (dbNodes[c].InnerText == null || dbNodes[c].InnerText == "")
                                    ALLOW_QTY = null;
                                else
                                    ALLOW_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            }
                            else if (dbNodes[c].Name.Equals("ZKFJDMS"))
                                ORDER_LEVEL = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZBW"))
                                PART_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ATTPY"))
                                PR_SIZE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EINDT"))
                                PLAN_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZWB"))
                                NOTE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("REPOS"))
                                GIVE_YN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT_I_1"))
                                INSERT_DATE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT_I_2"))
                                LAST_DATE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VBELN"))
                                SALES_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AUFNR"))
                                WorkOrder_No = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VORNR"))
                                Procedure_No = dbNodes[c].InnerText;

                        }


                        string sql = "select * from BDM_PURCHASE_ORDER_M where ORDER_NO='" + ORDER_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  BDM_PURCHASE_ORDER_M set ORG_ID='" + ORG_ID_M + "', ORDER_NO='" + ORDER_NO + "',VEND_NO='" + VEND_NO + "', ORD_DATE=to_date('" + ORD_DATE + "','yyyy-mm-dd'), ORDER_TYPE='" + ORDER_TYPE + "', CUR_NO='" + CUR_NO + "', STATUS='" + STATUS + "', REMARK='" + REMARK + "', MRP_CODE='" + MRP_CODE + "', INSERT_DATE=to_date('" + INSERT_DATE_M + "','yyyy-mm-dd'), LAST_DATE=to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),interface_no = '" + interface_no + "' where ORDER_NO='" + ORDER_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO BDM_PURCHASE_ORDER_M(ORG_ID, ORDER_NO,VEND_NO,ORD_DATE,ORDER_TYPE,CUR_NO,STATUS,REMARK,MRP_CODE,INSERT_DATE,LAST_DATE,interface_no) " +
                            "VALUES ('" + ORG_ID_M + "', '" + ORDER_NO + "', '" + VEND_NO + "', to_date('" + ORD_DATE + "','yyyy-mm-dd'), '" + ORDER_TYPE + "', '" + CUR_NO + "', '" + STATUS + "', '" + REMARK + "', '" + MRP_CODE + "', to_date('" + INSERT_DATE_M + "','yyyy-mm-dd'), to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),'" + interface_no + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }



                        //if (itORDER_NO == null || ORDER_SEQ == null || itORDER_NO == "" || ORDER_SEQ.ToString() == "")
                        //{

                        //}
                        //else
                        //{
                        sql = "select * from BDM_PURCHASE_ORDER_ITEM where ORDER_NO='" + itORDER_NO + "' and ORDER_SEQ='" + ORDER_SEQ + "' ";
                        cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        da = new OracleDataAdapter(cmd);

                        dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  BDM_PURCHASE_ORDER_ITEM set ORDER_NO='" + itORDER_NO + "',ORDER_SEQ='" + ORDER_SEQ + "',ORG_ID='" + ORG_ID_I + "',STOC_NO='" + STOC_NO + "',ITEM_NO='" + ITEM_NO + "',Description_ShortText='" + Description_ShortText + "',PR_UNIT='" + PR_UNIT + "',ORD_QTY='" + ORD_QTY + "',ALLOW_QTY='" + ALLOW_QTY + "',RCPT_QTY='" + RCPT_QTY + "',RETURN_QTY='" + RETURN_QTY + "',ORDER_LEVEL='" + ORDER_LEVEL + "',PART_NO='" + PART_NO + "',PR_SIZE='" + PR_SIZE + "',PLAN_DATE=to_date('" + PLAN_DATE + "','yyyy-mm-dd'),STATUS='" + STATUS + "',NOTE='" + NOTE + "',GIVE_YN='" + GIVE_YN + "',INSERT_DATE=to_date('" + INSERT_DATE_I + "','yyyy-mm-dd'),LAST_DATE=to_date('" + LAST_DATE_I + "','yyyy-mm-dd'),IS_MTO='" + IS_MTO + "',SALES_ORDER='" + SALES_ORDER + "',WorkOrder_No='" + WorkOrder_No + "',Procedure_No='" + Procedure_No + "' where ORDER_NO='" + itORDER_NO + "' and ORDER_SEQ='" + ORDER_SEQ + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO BDM_PURCHASE_ORDER_ITEM(ORDER_NO, ORDER_SEQ,ORG_ID,STOC_NO,ITEM_NO,Description_ShortText,PR_UNIT,ORD_QTY,ALLOW_QTY,RCPT_QTY,RETURN_QTY,ORDER_LEVEL,PART_NO,PR_SIZE,PLAN_DATE,STATUS,NOTE,GIVE_YN,INSERT_DATE,LAST_DATE,IS_MTO,SALES_ORDER,WorkOrder_No,PROCEDURE_NO) " +
                            "VALUES ('" + itORDER_NO + "', '" + ORDER_SEQ + "', '" + ORG_ID_I + "', '" + STOC_NO + "', '" + ITEM_NO + "', '" + Description_ShortText + "', '" + PR_UNIT + "','" + ORD_QTY + "','" + ALLOW_QTY + "','" + RCPT_QTY + "','" + RETURN_QTY + "','" + ORDER_LEVEL + "','" + PART_NO + "','" + PR_SIZE + "',to_date('" + PLAN_DATE + "','yyyy-mm-dd'),'" + STATUS + "','" + NOTE + "','" + GIVE_YN + "',to_date('" + INSERT_DATE_I + "','yyyy-mm-dd'),to_date('" + LAST_DATE_I + "','yyyy-mm-dd'),'" + IS_MTO + "','" + SALES_ORDER + "','" + WorkOrder_No + "', '" + Procedure_No + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }
                        //}

                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES015_016_027_028_PurchaseWH(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string ORG_ID_1 = null;
                        string ORDER_NO = null;
                        string VEND_NO = null;
                        string ORD_DATE = null;
                        string ORDER_TYPE = null;
                        string CUR_NO = null;
                        string SEND_PARTY = null;//售达方
                        string STATUS = "7";
                        string REMARK = null;
                        string MRP_CODE = null;
                        string INSERT_DATE = null;
                        string LAST_DATE = null;
                        string interface_no = null;
                        string COL1_M = null;

                        string itORDER_NO = null;
                        decimal? ORDER_SEQ = null;
                        string ORG_ID_2 = null;
                        string STOC_NO = null;
                        string ITEM_NO = null;
                        string PR_UNIT = null;
                        decimal? ORD_QTY = null;
                        decimal? ALLOW_QTY = null;
                        decimal? RCPT_QTY = 0;
                        decimal? RETURN_QTY = 0;
                        string ORDER_LEVEL = null;
                        string PART_NO = null;
                        string PR_SIZE = null;
                        string PLAN_DATE = null;
                        string NOTE = null;
                        string GIVE_YN = null;
                        string IS_MTO = null;
                        string SALES_ORDER = null;
                        string COL1 = null;

                        string poORDER_NO = null;
                        string poORDER_SEQ = null;
                        string PLAN_SEQ = null;
                        string poITEM_NO = null;
                        string ART_NO = null;
                        string poSALES_ORDER = null;
                        string poORD_QTY = null;

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("EKPO_WERKS_1"))
                                ORG_ID_1 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKKO_EBELN"))
                                ORDER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKKO_LIFNR"))
                                VEND_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKKO_BEDAT"))
                                ORD_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKKO_BSART"))
                                ORDER_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_PEINH"))
                                CUR_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SEND_PARTY"))
                                SEND_PARTY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("REMARK"))
                                REMARK = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKKO_SUBMI"))
                                MRP_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKKO_AEDAT"))
                                INSERT_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_AEDAT"))
                                LAST_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INTERFACE_NO"))
                                interface_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKKO_ZKB"))
                                COL1_M = dbNodes[c].InnerText;

                            else if (dbNodes[c].Name.Equals("EKPO_EBELN"))
                                itORDER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_EBELP"))
                                ORDER_SEQ = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("EKPO_WERKS_2"))
                                ORG_ID_2 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_LGORT"))
                                STOC_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_MATNR"))
                                ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_LMEIN"))
                                PR_UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_MENGE"))
                                ORD_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("EKPO_ZDSHSL"))
                                ALLOW_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("RCPT_QTY"))
                                RCPT_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("RETURN_QTY"))
                                RETURN_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZTMM001_ZKFJDMS"))
                                ORDER_LEVEL = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMARA_ZBW"))
                                PART_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("mara_ATTPY"))
                                PR_SIZE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKET_EINDT"))
                                PLAN_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_ZWB"))
                                NOTE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_REPOS"))
                                GIVE_YN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_IS_MTO"))
                                IS_MTO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKKN_VBELN"))
                                SALES_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EKPO_PSTYP"))
                                COL1 = dbNodes[c].InnerText;


                            else if (dbNodes[c].Name.Equals("ZTEKET_EBELN"))
                                poORDER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTEKET_EBELP"))
                                poORDER_SEQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTEKET_ETENR"))
                                PLAN_SEQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTEKET_MATNR"))
                                poITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTEKET_ZMATNR"))
                                ART_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTEKET_VBELN"))
                                poSALES_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZTEKET_MENGE"))
                                poORD_QTY = dbNodes[c].InnerText;

                        }


                        string sql = "select * from BDM_PURCHASE_ORDER_M where ORDER_NO='" + ORDER_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  BDM_PURCHASE_ORDER_M set ORG_ID='" + ORG_ID_1 + "', ORDER_NO='" + ORDER_NO + "',VEND_NO='" + VEND_NO + "', ORD_DATE=to_date('" + ORD_DATE + "','yyyy-mm-dd'), ORDER_TYPE='" + ORDER_TYPE + "', CUR_NO='" + CUR_NO + "', STATUS='" + STATUS + "', REMARK='" + REMARK + "', MRP_CODE='" + MRP_CODE + "', INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd'), LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd'),interface_no = '" + interface_no + "', SEND_PARTY='" + SEND_PARTY + "',COL1='" + COL1_M + "'  where ORDER_NO='" + ORDER_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO BDM_PURCHASE_ORDER_M(ORG_ID, ORDER_NO,VEND_NO,ORD_DATE,ORDER_TYPE,CUR_NO,STATUS,REMARK,MRP_CODE,INSERT_DATE,LAST_DATE,interface_no,SEND_PARTY,COL1) " +
                            "VALUES ('" + ORG_ID_1 + "', '" + ORDER_NO + "', '" + VEND_NO + "', to_date('" + ORD_DATE + "','yyyy-mm-dd'), '" + ORDER_TYPE + "', '" + CUR_NO + "', '" + STATUS + "', '" + REMARK + "', '" + MRP_CODE + "', to_date('" + INSERT_DATE + "','yyyy-mm-dd'), to_date('" + LAST_DATE + "','yyyy-mm-dd'),'" + interface_no + "', '" + SEND_PARTY + "','" + COL1_M + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                        sql = "select * from BDM_PURCHASE_ORDER_ITEM where ORDER_NO='" + itORDER_NO + "' and ORDER_SEQ='" + ORDER_SEQ + "' ";
                        cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        da = new OracleDataAdapter(cmd);

                        dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  BDM_PURCHASE_ORDER_ITEM set ORDER_NO='" + itORDER_NO + "',ORDER_SEQ='" + ORDER_SEQ + "',ORG_ID='" + ORG_ID_2 + "',STOC_NO='" + STOC_NO + "',ITEM_NO='" + ITEM_NO + "',PR_UNIT='" + PR_UNIT + "',ORD_QTY='" + ORD_QTY + "',ALLOW_QTY='" + ALLOW_QTY + "',ORDER_LEVEL='" + ORDER_LEVEL + "',PART_NO='" + PART_NO + "',PR_SIZE='" + PR_SIZE + "',PLAN_DATE=to_date('" + PLAN_DATE + "','yyyy-mm-dd'),STATUS='" + STATUS + "',NOTE='" + NOTE + "',GIVE_YN='" + GIVE_YN + "',INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd'),LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd'),IS_MTO='" + IS_MTO + "',SALES_ORDER='" + SALES_ORDER + "',COL1='" + COL1 + "' where ORDER_NO='" + itORDER_NO + "' and ORDER_SEQ='" + ORDER_SEQ + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO BDM_PURCHASE_ORDER_ITEM(ORDER_NO, ORDER_SEQ,ORG_ID,STOC_NO,ITEM_NO,PR_UNIT,ORD_QTY,ALLOW_QTY,RCPT_QTY,RETURN_QTY,ORDER_LEVEL,PART_NO,PR_SIZE,PLAN_DATE,STATUS,NOTE,GIVE_YN,INSERT_DATE,LAST_DATE,IS_MTO,SALES_ORDER,COL1) " +
                            "VALUES ('" + itORDER_NO + "', '" + ORDER_SEQ + "', '" + ORG_ID_2 + "', '" + STOC_NO + "', '" + ITEM_NO + "', '" + PR_UNIT + "','" + ORD_QTY + "','" + ALLOW_QTY + "','" + RCPT_QTY + "','" + RETURN_QTY + "','" + ORDER_LEVEL + "','" + PART_NO + "','" + PR_SIZE + "',to_date('" + PLAN_DATE + "','yyyy-mm-dd'),'" + STATUS + "','" + NOTE + "','" + GIVE_YN + "',to_date('" + INSERT_DATE + "','yyyy-mm-dd'),to_date('" + LAST_DATE + "','yyyy-mm-dd'),'" + IS_MTO + "','" + SALES_ORDER + "','" + COL1 + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                        if ((poORDER_NO == "" || poORDER_NO == null) || (poSALES_ORDER == "" || poSALES_ORDER == null))
                        {

                        }
                        else
                        {
                            sql = "select * from BDM_PURCHASE_ORDER_D where ORDER_NO='" + poORDER_NO + "' and ORDER_SEQ='" + poORDER_SEQ + "' and SALES_ORDER='" + poSALES_ORDER + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;

                            da = new OracleDataAdapter(cmd);

                            dtcheck = new DataTable();

                            da.Fill(dtcheck);

                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to MES
                                sql = "UPDATE  BDM_PURCHASE_ORDER_D set ORDER_NO='" + poORDER_NO + "',ORDER_SEQ='" + poORDER_SEQ + "',PLAN_SEQ='" + PLAN_SEQ + "',ITEM_NO='" + poITEM_NO + "',ART_NO='" + ART_NO + "',SALES_ORDER='" + poSALES_ORDER + "',ORD_QTY='" + poORD_QTY + "',INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd'),LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd') where ORDER_NO='" + poORDER_NO + "' and ORDER_SEQ='" + poORDER_SEQ + "' and SALES_ORDER='" + poSALES_ORDER + "' ";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to MES
                                sql = "INSERT INTO BDM_PURCHASE_ORDER_D(ORDER_NO,ORDER_SEQ,PLAN_SEQ,ITEM_NO,ART_NO,SALES_ORDER,ORD_QTY,INSERT_DATE,LAST_DATE) " +
                                "VALUES ('" + poORDER_NO + "', '" + poORDER_SEQ + "', '" + PLAN_SEQ + "', '" + poITEM_NO + "', '" + ART_NO + "', '" + poSALES_ORDER + "', '" + poORD_QTY + "',to_date('" + INSERT_DATE + "','yyyy-mm-dd'),to_date('" + LAST_DATE + "','yyyy-mm-dd'))"; // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }
                        }



                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES019_Warehouse(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string org_id = null;
                        string warehouse_code = null;
                        string warehouse_name = null;
                        string wms_warehouse = null;
                        string default_storage = null;
                        string wip = null;
                        string status = "Y";
                        string createby = null;
                        string createtime = null;
                        string modifyby = null;
                        string modifytime = null;




                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("WERKS"))
                                org_id = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LGORT"))
                                warehouse_code = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LGOBE"))
                                warehouse_name = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WMS_WAREHOUSE"))
                                wms_warehouse = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DEFAULT_STORAGE"))
                                default_storage = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WIP"))
                                wip = dbNodes[c].InnerText;
                            //else if (dbNodes[c].Name.Equals("STATUS"))
                            //    status = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATEBY"))
                                createby = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATETIME"))
                                createtime = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MODIFYBY"))
                                modifyby = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MODIFYTIME"))
                                modifytime = dbNodes[c].InnerText;
                        }


                        string sql = "select * from mms_warehouse_manage where warehouse_code='" + warehouse_code + "' and org_id ='" + org_id + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to WMS
                            //sql = "UPDATE  mms_warehouse_manage set warehouse_name='" + warehouse_name + "',wms_warehouse='" + wms_warehouse + "'," +
                            //    "default_storage='" + default_storage + "',wip ='" + wip + "',status ='" + status + "',createby ='" + createby + "'," +
                            //    "createtime =to_date('" + createtime + "','yyyy-mm-dd HH24:MI:SS'),modifyby ='" + modifyby + "',modifytime =to_date('" + modifytime + "','yyyy-mm-dd HH24:MI:SS') " +
                            //    "where warehouse_code='" + warehouse_code + "' and org_id ='" + org_id + "'";
                            sql = "UPDATE  mms_warehouse_manage set warehouse_name='" + warehouse_name + "' where warehouse_code='" + warehouse_code + "' and org_id ='" + org_id + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to WMS
                            sql = "INSERT INTO mms_warehouse_manage(org_id,warehouse_code,warehouse_name,wms_warehouse,default_storage,wip,status,createby,createtime," +
                                "modifyby,modifytime) VALUES ('" + org_id + "','" + warehouse_code + "','" + warehouse_name + "','" + wms_warehouse + "'," +
                                "'" + default_storage + "','" + wip + "','" + status + "','" + createby + "',to_date('" + createtime + "','yyyy-mm-dd HH24:MI:SS'),'" + modifyby + "'," +
                                "to_date('" + modifytime + "','yyyy-mm-dd HH24:MI:SS'))"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    //[WebMethod]
    //public Cls_Data_Return SyncMES021_PackingInformation(Cls_Data_Return objInp)
    //{
    //    bool IsValidXML = false;
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;
    //    Dictionary<string, string> pkId = new Dictionary<string, string>();

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
    //        if (parentNode.Count > 0)
    //        {
    //            IsValidXML = true;
    //            conMES.Open();
    //            objTrans = conMES.BeginTransaction();

    //            for (int p = 0; p < parentNode.Count; p++)
    //            {
    //                dbNodes = parentNode[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    int? ORG_ID_M = null;
    //                    string SE_ID_M = null;
    //                    string WORKORDER_NO_M = null;
    //                    int? PACK_SEQ_M = null;
    //                    int? SE_SEQ_M = null;
    //                    string SIZERUN_M = null;
    //                    int? CTNS_M = null;
    //                    int? CTN_PAIRS_M = null;
    //                    int? PAIRS_M = null;
    //                    decimal? NW_M = null;
    //                    decimal? GW_M = null;
    //                    int? BEGIN_NO_M = null;
    //                    int? END_NO_M = null;
    //                    string STATUS_M = null;
    //                    string PK_ID_M = null;

    //                    int? ORG_ID_D = null;
    //                    string SE_ID_D = null;
    //                    string WORKORDER_NO_D = null;
    //                    int? SE_SEQ_D = null;
    //                    int? PACK_SEQ_D = null;
    //                    int? ITEM_SEQ_D = null;
    //                    string SIZE_NO_D = null;
    //                    int? SIZE_SEQ_D = null;
    //                    int? PAIRS_D = null;
    //                    string INSERT_DATE_D = null;
    //                    string LAST_DATE_D = null;
    //                    string ITEM_NO_D = null;
    //                    string PARENT_ITEM_D = null;
    //                    string PK_ID_D = null;



    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        if (dbNodes[c].Name.Equals("ORG_ID_M"))
    //                            ORG_ID_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_ID_M"))
    //                            SE_ID_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WORKORDER_NO_M"))
    //                            WORKORDER_NO_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PACK_SEQ_M"))
    //                            PACK_SEQ_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_SEQ_M"))
    //                            SE_SEQ_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SIZERUN_M"))
    //                            SIZERUN_M = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("CTNS_M"))
    //                            CTNS_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("CTN_PAIRS_M"))
    //                            CTN_PAIRS_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("PAIRS_M"))
    //                            PAIRS_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("NW_M"))
    //                            NW_M = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("GW_M"))
    //                            GW_M = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("BEGIN_NO_M"))
    //                            BEGIN_NO_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("END_NO_M"))
    //                            END_NO_M = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("STATUS_M"))
    //                        {
    //                            if (dbNodes[c].InnerText == "0" || dbNodes[c].InnerText == "1")
    //                                STATUS_M = "7";
    //                            else if (dbNodes[c].InnerText == "9")
    //                                STATUS_M = "9";
    //                        }
    //                        else if (dbNodes[c].Name.Equals("PK_ID_M"))
    //                            PK_ID_M = dbNodes[c].InnerText;

    //                        else if (dbNodes[c].Name.Equals("ORG_ID_D"))
    //                            ORG_ID_D = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SE_ID_D"))
    //                            SE_ID_D = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WORKORDER_NO_D"))
    //                            WORKORDER_NO_D = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SE_SEQ_D"))
    //                            SE_SEQ_D = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("PACK_SEQ_D"))
    //                            PACK_SEQ_D = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ITEM_SEQ_D"))
    //                            ITEM_SEQ_D = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("SIZE_NO_D"))
    //                            SIZE_NO_D = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SIZE_SEQ_D"))
    //                            SIZE_SEQ_D = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("PAIRS_D"))
    //                            PAIRS_D = Convert.ToInt32(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("INSERT_DATE_D"))
    //                            INSERT_DATE_D = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LAST_DATE_D"))
    //                            LAST_DATE_D = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ITEM_NO_D"))
    //                            ITEM_NO_D = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PK_ID_D"))
    //                            PK_ID_D = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("PARENT_ITEM_D"))
    //                            PARENT_ITEM_D = dbNodes[c].InnerText;


    //                    }




    //                    string checkSql = string.Format(@"select * from mms_finishedtrackin_list where se_id='{0}' and pk_id='{1}' ", SE_ID_M, PK_ID_M);
    //                    OracleCommand checkCmd = new OracleCommand(checkSql, conMES);
    //                    checkCmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter checkDa = new OracleDataAdapter(checkCmd);
    //                    DataTable dtCheckSql = new DataTable();

    //                    checkDa.Fill(dtCheckSql);

    //                    if (dtCheckSql.Rows.Count > 0)
    //                    {
    //                        retob.Message = "此包装法已入库，不接受变更";
    //                        retob.Status = "Fail";
    //                    }
    //                    else
    //                    {
    //                        //判断字典是否已经存在,如果存在直接insert，不存在则add key，删除以前信息，在insert资料
    //                        if (pkId.ContainsValue(PK_ID_M) == false)
    //                        {
    //                            string sqlM = string.Format(@"delete from SE_PACK_M where pk_id='{0}'", PK_ID_M);
    //                            OracleCommand cmdM = new OracleCommand(sqlM, conMES);
    //                            cmdM = new OracleCommand(sqlM, conMES);
    //                            cmdM.CommandType = CommandType.Text;
    //                            cmdM.ExecuteNonQuery();

    //                            string sqlD = string.Format(@"delete from SE_PACK_D where pk_id='{0}'", PK_ID_M);
    //                            OracleCommand cmdD = new OracleCommand(sqlD, conMES);
    //                            cmdD = new OracleCommand(sqlD, conMES);
    //                            cmdD.CommandType = CommandType.Text;
    //                            cmdD.ExecuteNonQuery();

    //                            pkId.Add(string.Format("PK_ID{0}", p), PK_ID_M);
    //                        }

    //                        string sql = "select * from SE_PACK_M where ORG_ID ='" + ORG_ID_M + "' and SE_ID='" + SE_ID_M + "' and PK_SEQ='" + PACK_SEQ_M + "' and pk_id='" + PK_ID_M + "'";
    //                        OracleCommand cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                        DataTable dtcheck = new DataTable();

    //                        da.Fill(dtcheck);


    //                        if (dtcheck.Rows.Count > 0)
    //                        {
    //                            //Update to WMS
    //                            sql = "UPDATE  SE_PACK_M set WORKORDER_NO='" + WORKORDER_NO_M + "',SE_SEQ_0='" + SE_SEQ_M + "',SIZERUN ='" + SIZERUN_M + "',CTNS ='" + CTNS_M + "',CTN_PAIRS ='" + CTN_PAIRS_M + "',PAIRS ='" + PAIRS_M + "',NW ='" + NW_M + "',GW ='" + GW_M + "',S_NO ='" + BEGIN_NO_M + "',E_NO ='" + END_NO_M + "',STATUS ='" + STATUS_M + "' where ORG_ID ='" + ORG_ID_M + "' and SE_ID='" + SE_ID_M + "' and PK_SEQ='" + PACK_SEQ_M + "' and pk_id='" + PK_ID_M + "'";
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            updatecount++;
    //                        }
    //                        else
    //                        {
    //                            //Insert to WMS
    //                            sql = "INSERT INTO SE_PACK_M(ORG_ID,SE_ID,WORKORDER_NO,PK_SEQ,SE_SEQ_0,SIZERUN,CTNS,CTN_PAIRS,PAIRS,NW,GW,S_NO,E_NO,STATUS,PK_ID)" +
    //                                " VALUES ('" + ORG_ID_M + "','" + SE_ID_M + "','" + WORKORDER_NO_M + "','" + PACK_SEQ_M + "','" + SE_SEQ_M + "','" + SIZERUN_M + "','" + CTNS_M + "','" + CTN_PAIRS_M + "','" + PAIRS_M + "','" + NW_M + "','" + GW_M + "','" + BEGIN_NO_M + "','" + END_NO_M + "','" + STATUS_M + "','" + PK_ID_M + "')"; // C#
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            insertcount++;
    //                        }


    //                        sql = "select * from SE_PACK_D where ORG_ID ='" + ORG_ID_D + "' and SE_ID='" + SE_ID_D + "' and PK_SEQ='" + PACK_SEQ_D + "' and SE_SEQ='" + SE_SEQ_D + "' and SIZE_NO ='" + SIZE_NO_D + "' and ITEM_SEQ ='" + ITEM_SEQ_D + "' and pk_id='" + PK_ID_D + "'";

    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;

    //                        da = new OracleDataAdapter(cmd);

    //                        dtcheck = new DataTable();

    //                        da.Fill(dtcheck);


    //                        if (dtcheck.Rows.Count > 0)
    //                        {
    //                            //Update to WMS
    //                            sql = "UPDATE  SE_PACK_D set WORKORDER_NO='" + WORKORDER_NO_D + "',SIZE_SEQ ='" + SIZE_SEQ_D + "',PAIRS ='" + PAIRS_D + "',INSERT_DATE =to_date('" + INSERT_DATE_D + "','yyyy-mm-dd'),LAST_DATE =to_date('" + LAST_DATE_D + "','yyyy-mm-dd'),ITEM_NO ='" + ITEM_NO_D + "',PARENT_ITEM ='" + PARENT_ITEM_D + "' where ORG_ID ='" + ORG_ID_D + "' and SE_ID='" + SE_ID_D + "' and PK_SEQ='" + PACK_SEQ_D + "' and SE_SEQ='" + SE_SEQ_D + "' and SIZE_NO ='" + SIZE_NO_D + "' and ITEM_SEQ ='" + ITEM_SEQ_D + "' and pk_id='" + PK_ID_D + "'";
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            updatecount++;
    //                        }
    //                        else
    //                        {
    //                            //Insert to WMS
    //                            sql = "INSERT INTO SE_PACK_D(ORG_ID,SE_ID,WORKORDER_NO,SE_SEQ,PK_SEQ,ITEM_SEQ,SIZE_NO,SIZE_SEQ,PAIRS,INSERT_DATE,LAST_DATE,ITEM_NO,PARENT_ITEM,PK_ID)" +
    //                                " VALUES ('" + ORG_ID_D + "','" + SE_ID_D + "','" + WORKORDER_NO_D + "','" + SE_SEQ_D + "','" + PACK_SEQ_D + "','" + ITEM_SEQ_D + "','" + SIZE_NO_D + "','" + SIZE_SEQ_D + "','" + PAIRS_D + "',to_date('" + INSERT_DATE_D + "','yyyy-mm-dd'),to_date('" + LAST_DATE_D + "','yyyy-mm-dd'),'" + ITEM_NO_D + "','" + PARENT_ITEM_D + "','" + PK_ID_D + "')";  // C#
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            insertcount++;
    //                        }
    //                    }
    //                }
    //            }
    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }
    //        else
    //            retob.Message = "No Data Exists";

    //        if (!string.IsNullOrEmpty(retob.Status) && retob.Status.Equals("Fail"))
    //        {
    //            retob.Status = "Fail";
    //        }
    //        else
    //        {
    //            retob.Status = "Success";
    //        }
    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        if (IsValidXML == true)
    //            objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        if (IsValidXML == true)
    //            objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    [WebMethod]
    public Cls_Data_Return SyncMES021_PackingInformation(Cls_Data_Return objInp) //Add by venkat 2024.07.19
    {
        bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        Dictionary<string, string> pkId = new Dictionary<string, string>();

        try
        {
            //---------main3--------start--
            //UserCheck3(objInp);
            //---------main3--------end--

            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        int? ORG_ID_M = null;
                        string SE_ID_M = null;
                        string WORKORDER_NO_M = null;
                        int? PACK_SEQ_M = null;
                        int? SE_SEQ_M = null;
                        string SIZERUN_M = null;
                        int? CTNS_M = null;
                        int? CTN_PAIRS_M = null;
                        int? PAIRS_M = null;
                        decimal? NW_M = null;
                        decimal? GW_M = null;
                        int? BEGIN_NO_M = null;
                        int? END_NO_M = null;
                        string STATUS_M = null;
                        string PK_ID_M = null;

                        int? ORG_ID_D = null;
                        string SE_ID_D = null;
                        string WORKORDER_NO_D = null;
                        int? SE_SEQ_D = null;
                        int? PACK_SEQ_D = null;
                        int? ITEM_SEQ_D = null;
                        string SIZE_NO_D = null;
                        int? SIZE_SEQ_D = null;
                        int? PAIRS_D = null;
                        string INSERT_DATE_D = null;
                        string LAST_DATE_D = null;
                        string ITEM_NO_D = null;
                        string PARENT_ITEM_D = null;
                        string PK_ID_D = null;
                        decimal? LENGTH_M = null;
                        decimal? WIDTH_M = null;
                        decimal? HIGH_M = null;
                        string CUSTOMER_PO = null;
                        string PO_AGGREGATOR = null;
                        string PO_NO = null;

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("ORG_ID_M"))
                                ORG_ID_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("SE_ID_M"))
                                SE_ID_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WORKORDER_NO_M"))
                                WORKORDER_NO_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PACK_SEQ_M"))
                                PACK_SEQ_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("SE_SEQ_M"))
                                SE_SEQ_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("SIZERUN_M"))
                                SIZERUN_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CTNS_M"))
                                CTNS_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("CTN_PAIRS_M"))
                                CTN_PAIRS_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("PAIRS_M"))
                                PAIRS_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("NW_M"))
                                NW_M = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("GW_M"))
                                GW_M = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("BEGIN_NO_M"))
                                BEGIN_NO_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("END_NO_M"))
                                END_NO_M = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("STATUS_M"))
                            {
                                if (dbNodes[c].InnerText == "0" || dbNodes[c].InnerText == "1")
                                    STATUS_M = "7";
                                else if (dbNodes[c].InnerText == "9")
                                    STATUS_M = "9";
                            }
                            else if (dbNodes[c].Name.Equals("PK_ID_M"))
                                PK_ID_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZLENGTH"))//length
                                LENGTH_M = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZWIDTH"))//Width
                                WIDTH_M = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZHIGH"))//high
                                HIGH_M = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZPONO"))//Customer original PO
                                CUSTOMER_PO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPLA"))//PO Line Aggregator
                                PO_AGGREGATOR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BSTNK"))//Customer reference number, PO after splicing line
                                PO_NO = dbNodes[c].InnerText;

                            else if (dbNodes[c].Name.Equals("ORG_ID_D"))
                                ORG_ID_D = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("SE_ID_D"))
                                SE_ID_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WORKORDER_NO_D"))
                                WORKORDER_NO_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SE_SEQ_D"))
                                SE_SEQ_D = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("PACK_SEQ_D"))
                                PACK_SEQ_D = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ITEM_SEQ_D"))
                                ITEM_SEQ_D = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("SIZE_NO_D"))
                                SIZE_NO_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SIZE_SEQ_D"))
                                SIZE_SEQ_D = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("PAIRS_D"))
                                PAIRS_D = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("INSERT_DATE_D"))
                                INSERT_DATE_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_DATE_D"))
                                LAST_DATE_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ITEM_NO_D"))
                                ITEM_NO_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PK_ID_D"))
                                PK_ID_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PARENT_ITEM_D"))
                                PARENT_ITEM_D = dbNodes[c].InnerText;

                        }


                        string checkSql = string.Format(@"select * from mms_finishedtrackin_list where se_id='{0}' and pk_id='{1}' ", SE_ID_M, PK_ID_M);
                        OracleCommand checkCmd = new OracleCommand(checkSql, conMES);
                        checkCmd.CommandType = CommandType.Text;

                        OracleDataAdapter checkDa = new OracleDataAdapter(checkCmd);
                        DataTable dtCheckSql = new DataTable();

                        checkDa.Fill(dtCheckSql);

                        if (dtCheckSql.Rows.Count > 0)
                        {
                            retob.Message = "This packaging method has been stored in the warehouse and no changes will be accepted.";
                            retob.Status = "Fail";
                        }
                        else
                        {
                            //Determine whether the dictionary already exists. If it exists, insert it directly. If it does not exist, add key and delete the previous information. Insert data
                            if (pkId.ContainsValue(PK_ID_M) == false)
                            {
                                string sqlM = string.Format(@"delete from SE_PACK_M where pk_id='{0}'", PK_ID_M);
                                OracleCommand cmdM = new OracleCommand(sqlM, conMES);
                                cmdM = new OracleCommand(sqlM, conMES);
                                cmdM.CommandType = CommandType.Text;
                                cmdM.ExecuteNonQuery();

                                string sqlD = string.Format(@"delete from SE_PACK_D where pk_id='{0}'", PK_ID_M);
                                OracleCommand cmdD = new OracleCommand(sqlD, conMES);
                                cmdD = new OracleCommand(sqlD, conMES);
                                cmdD.CommandType = CommandType.Text;
                                cmdD.ExecuteNonQuery();

                                pkId.Add(string.Format("PK_ID{0}", p), PK_ID_M);
                            }

                            string sql = "select * from SE_PACK_M where ORG_ID ='" + ORG_ID_M + "' and SE_ID='" + SE_ID_M + "' and PK_SEQ='" + PACK_SEQ_M + "' and pk_id='" + PK_ID_M + "'";
                            OracleCommand cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            OracleDataAdapter da = new OracleDataAdapter(cmd);

                            DataTable dtcheck = new DataTable();

                            da.Fill(dtcheck);


                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to WMS
                                sql = $@"UPDATE SE_PACK_M
   SET WORKORDER_NO  = '{WORKORDER_NO_M}',
       SE_SEQ_0      = '{SE_SEQ_M}',
       SIZERUN       = '{SIZERUN_M}',
       CTNS          = '{CTNS_M}',
       CTN_PAIRS     = '{CTN_PAIRS_M}',
       PAIRS         = '{PAIRS_M}',
       NW            = '{NW_M}',
       GW            = '{GW_M}',
       S_NO          = '{BEGIN_NO_M}',
       E_NO          = '{END_NO_M}',
       STATUS        = '{STATUS_M}',
       LENGTH        = '{LENGTH_M}',
       WIDTH         = '{WIDTH_M}',
       HIGH          = '{HIGH_M}',
       CUSTOMER_PO   = '{CUSTOMER_PO}',
       PO_AGGREGATOR = '{PO_AGGREGATOR}',
       PO_NO         = '{PO_NO}',
       LAST_DATE     = SYSDATE
 WHERE ORG_ID = '{ORG_ID_M}'
   AND SE_ID = '{SE_ID_M}'
   AND PK_SEQ = '{PACK_SEQ_M}'
   AND PK_ID = '{PK_ID_M}'";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to WMS
                                sql = $@"INSERT INTO SE_PACK_M 
(ORG_ID,SE_ID,WORKORDER_NO,PK_SEQ,SE_SEQ_0,SIZERUN,CTNS,CTN_PAIRS,PAIRS,NW,GW,S_NO,E_NO,STATUS,PK_ID,LENGTH,WIDTH,HIGH,CUSTOMER_PO,PO_AGGREGATOR,PO_NO)
VALUES('{ORG_ID_M}', '{SE_ID_M}', '{WORKORDER_NO_M}','{PACK_SEQ_M}', '{SE_SEQ_M}','{SIZERUN_M}', '{CTNS_M}', '{CTN_PAIRS_M}', '{PAIRS_M}', '{NW_M}','{GW_M}', 
'{BEGIN_NO_M}', '{END_NO_M}', '{STATUS_M}', '{PK_ID_M}','{LENGTH_M}','{WIDTH_M}','{HIGH_M}','{CUSTOMER_PO}','{PO_AGGREGATOR}','{PO_NO}')"; // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }


                            sql = "select * from SE_PACK_D where ORG_ID ='" + ORG_ID_D + "' and SE_ID='" + SE_ID_D + "' and PK_SEQ='" + PACK_SEQ_D + "' and SE_SEQ='" + SE_SEQ_D + "' and SIZE_NO ='" + SIZE_NO_D + "' and ITEM_SEQ ='" + ITEM_SEQ_D + "' and pk_id='" + PK_ID_D + "'";

                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;

                            da = new OracleDataAdapter(cmd);

                            dtcheck = new DataTable();

                            da.Fill(dtcheck);


                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to WMS
                                sql = "UPDATE  SE_PACK_D set WORKORDER_NO='" + WORKORDER_NO_D + "',SIZE_SEQ ='" + SIZE_SEQ_D + "',PAIRS ='" + PAIRS_D + "',INSERT_DATE =to_date('" + INSERT_DATE_D + "','yyyy-mm-dd'),LAST_DATE =to_date('" + LAST_DATE_D + "','yyyy-mm-dd'),ITEM_NO ='" + ITEM_NO_D + "',PARENT_ITEM ='" + PARENT_ITEM_D + "' where ORG_ID ='" + ORG_ID_D + "' and SE_ID='" + SE_ID_D + "' and PK_SEQ='" + PACK_SEQ_D + "' and SE_SEQ='" + SE_SEQ_D + "' and SIZE_NO ='" + SIZE_NO_D + "' and ITEM_SEQ ='" + ITEM_SEQ_D + "' and pk_id='" + PK_ID_D + "'";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to WMS
                                sql = "INSERT INTO SE_PACK_D(ORG_ID,SE_ID,WORKORDER_NO,SE_SEQ,PK_SEQ,ITEM_SEQ,SIZE_NO,SIZE_SEQ,PAIRS,INSERT_DATE,LAST_DATE,ITEM_NO,PARENT_ITEM,PK_ID)" +
                                    " VALUES ('" + ORG_ID_D + "','" + SE_ID_D + "','" + WORKORDER_NO_D + "','" + SE_SEQ_D + "','" + PACK_SEQ_D + "','" + ITEM_SEQ_D + "','" + SIZE_NO_D + "','" + SIZE_SEQ_D + "','" + PAIRS_D + "',to_date('" + INSERT_DATE_D + "','yyyy-mm-dd'),to_date('" + LAST_DATE_D + "','yyyy-mm-dd'),'" + ITEM_NO_D + "','" + PARENT_ITEM_D + "','" + PK_ID_D + "')";  // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }
                        }
                    }
                }
                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            if (!string.IsNullOrEmpty(retob.Status) && retob.Status.Equals("Fail"))
            {
                retob.Status = "Fail";
            }
            else
            {
                retob.Status = "Success";
            }
            return retob;

        }
        catch (Exception ex)
        {
            if (IsValidXML == true)
                objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            if (IsValidXML == true)
                objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    //[WebMethod]
    //public Cls_Data_Return SyncMES022_025_ShippingNotice(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;
    //    Dictionary<string, string> delyNo = new Dictionary<string, string>();

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        //string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
    //        if (parentNode.Count > 0)
    //        {
    //            //IsValidXML = true;
    //            conMES.Open();
    //            objTrans = conMES.BeginTransaction();

    //            for (int p = 0; p < parentNode.Count; p++)
    //            {
    //                dbNodes = parentNode[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //BDM_SE_SHIPMENT_NOTIFICATION_M Table fields
    //                    string po_no = null;
    //                    string se_id = null;
    //                    string workorder_no = null;
    //                    string delivery_no1 = null;
    //                    string delivery_no_type = null;
    //                    string createdate = null;
    //                    string modifydate = null;
    //                    string plan_date = null;
    //                    string status = null;

    //                    //BDM_SE_SHIPMENT_NOTIFICATION_D Table fields
    //                    string delivery_no2 = null;
    //                    string delivery_seq = null;
    //                    string factory_no = null;
    //                    string warehourse_no = null;
    //                    string item_no = null;
    //                    decimal? delivery_qty = null;
    //                    decimal? se_qty = null;



    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //BDM_SE_SHIPMENT_NOTIFICATION_M Table fields

    //                        if (dbNodes[c].Name.Equals("BSTNK"))
    //                            po_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VBELN_V"))
    //                            se_id = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZZLH"))
    //                            workorder_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VBELN_L"))
    //                            delivery_no1 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LFART"))
    //                            delivery_no_type = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ERDAT"))
    //                            createdate = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("AEDAT"))
    //                            modifydate = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WADAT"))
    //                            plan_date = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("STATUS"))
    //                        {
    //                            if (dbNodes[c].InnerText == "0" || dbNodes[c].InnerText == "1")
    //                            {
    //                                status = "7";
    //                            }
    //                            else if (dbNodes[c].InnerText == "9")
    //                            {
    //                                status = "99";
    //                            }

    //                        }

    //                        //BDM_SE_SHIPMENT_NOTIFICATION_D Table fields

    //                        else if (dbNodes[c].Name.Equals("VBELN_P"))
    //                            delivery_no2 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POSNR"))
    //                            delivery_seq = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WERKS"))
    //                            factory_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LGORT"))
    //                            warehourse_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MATNR"))
    //                            item_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LFIMG"))
    //                            delivery_qty = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("KWMENG"))
    //                            se_qty = Convert.ToDecimal(dbNodes[c].InnerText);
    //                    }


    //                    string checkSql = string.Format(@"select * from bmd_se_shipment_m where delivery_no='{0}'", delivery_no1);
    //                    OracleCommand checkCmd = new OracleCommand(checkSql, conMES);
    //                    checkCmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter checkDa = new OracleDataAdapter(checkCmd);
    //                    DataTable dtCheckSql = new DataTable();

    //                    checkDa.Fill(dtCheckSql);

    //                    if (dtCheckSql.Rows.Count > 0)
    //                    {
    //                        retob.Message = "此出货通知单号已出货，不接受变更";
    //                        retob.Status = "Fail";
    //                    }
    //                    else
    //                    {
    //                        //判断字典是否已经存在,如果存在直接insert，不存在则add key，删除以前信息，在insert资料
    //                        if (delyNo.ContainsValue(delivery_no1) == false)
    //                        {
    //                            string sqlM = string.Format(@"delete from BDM_SE_SHIPMENT_NOTIFICATION_M where DELIVERY_NO='{0}'", delivery_no1);
    //                            OracleCommand cmdM = new OracleCommand(sqlM, conMES);
    //                            cmdM = new OracleCommand(sqlM, conMES);
    //                            cmdM.CommandType = CommandType.Text;
    //                            cmdM.ExecuteNonQuery();

    //                            string sqlD = string.Format(@"delete from BDM_SE_SHIPMENT_NOTIFICATION_D where DELIVERY_NO='{0}'", delivery_no1);
    //                            OracleCommand cmdD = new OracleCommand(sqlD, conMES);
    //                            cmdD = new OracleCommand(sqlD, conMES);
    //                            cmdD.CommandType = CommandType.Text;
    //                            cmdD.ExecuteNonQuery();

    //                            delyNo.Add(string.Format("DelyNo{0}", p), delivery_no1);
    //                        }


    //                        string sql = "select * from BDM_SE_SHIPMENT_NOTIFICATION_M where DELIVERY_NO ='" + delivery_no1 + "'";

    //                        OracleCommand cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;

    //                        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                        DataTable dtcheck = new DataTable();

    //                        da.Fill(dtcheck);

    //                        if (dtcheck.Rows.Count > 0)
    //                        {
    //                            //Update to WMS
    //                            sql = "UPDATE  BDM_SE_SHIPMENT_NOTIFICATION_M set po_no='" + po_no + "', se_id='" + se_id + "' , workorder_no = '" + workorder_no + "', delivery_no_type = '" + delivery_no_type + "', createdate=to_date('" + createdate + "','yyyy-mm-dd'), modifydate = to_date('" + modifydate + "','yyyy-mm-dd'), plan_date=to_date('" + plan_date + "','yyyy-mm-dd'),status='" + status + "' where delivery_no ='" + delivery_no1 + "'";
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            updatecount++;
    //                        }
    //                        else
    //                        {
    //                            //Insert to WMS
    //                            sql = "INSERT INTO BDM_SE_SHIPMENT_NOTIFICATION_M (po_no,se_id,workorder_no,delivery_no,delivery_no_type,createdate,modifydate,plan_date,status) VALUES ('" + po_no + "','" + se_id + "','" + workorder_no + "','" + delivery_no1 + "','" + delivery_no_type + "',to_date('" + createdate + "','yyyy-mm-dd'),to_date('" + modifydate + "','yyyy-mm-dd'),to_date('" + plan_date + "','yyyy-mm-dd'),'" + status + "')"; // C#
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            insertcount++;
    //                        }


    //                        sql = "select * from BDM_SE_SHIPMENT_NOTIFICATION_D where DELIVERY_NO ='" + delivery_no2 + "' and delivery_seq='" + delivery_seq + "' ";

    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;

    //                        da = new OracleDataAdapter(cmd);

    //                        dtcheck = new DataTable();

    //                        da.Fill(dtcheck);


    //                        if (dtcheck.Rows.Count > 0)
    //                        {
    //                            //Update to WMS
    //                            sql = "UPDATE  BDM_SE_SHIPMENT_NOTIFICATION_D set factory_no='" + factory_no + "' , warehourse_no = '" + warehourse_no + "', item_no='" + item_no + "', delivery_qty = '" + delivery_qty + "', se_qty='" + se_qty + "' where delivery_no ='" + delivery_no2 + "' and delivery_seq='" + delivery_seq + "' ";
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            updatecount++;
    //                        }
    //                        else
    //                        {
    //                            //Insert to WMS
    //                            sql = "INSERT INTO BDM_SE_SHIPMENT_NOTIFICATION_D (delivery_no,delivery_seq,factory_no,warehourse_no,item_no,delivery_qty,se_qty) VALUES ('" + delivery_no2 + "','" + delivery_seq + "','" + factory_no + "','" + warehourse_no + "','" + item_no + "','" + delivery_qty + "','" + se_qty + "')"; // C#
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            insertcount++;
    //                        }
    //                    }
    //                }
    //            }
    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }
    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //        //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    #region Old Code upto 2024/05/29

    //[WebMethod]  // Update 2023/09/01
    //public Cls_Data_Return SyncMES022_025_ShippingNotice(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;
    //    Dictionary<string, string> delyNo = new Dictionary<string, string>();

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        //string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
    //        if (parentNode.Count > 0)
    //        {
    //            //IsValidXML = true;
    //            conMES.Open();
    //            objTrans = conMES.BeginTransaction();

    //            for (int p = 0; p < parentNode.Count; p++)
    //            {
    //                dbNodes = parentNode[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    //BDM_SE_SHIPMENT_NOTIFICATION_M Table fields
    //                    string po_no = null;
    //                    string se_id = null;
    //                    string workorder_no = null;
    //                    string delivery_no1 = null;
    //                    string delivery_no_type = null;
    //                    string createdate = null;
    //                    string modifydate = null;
    //                    string plan_date = null;
    //                    string status = null;

    //                    //BDM_SE_SHIPMENT_NOTIFICATION_D Table fields
    //                    string delivery_no2 = null;
    //                    string delivery_seq = null;
    //                    string factory_no = null;
    //                    string warehourse_no = null;
    //                    string item_no = null;
    //                    decimal? delivery_qty = null;
    //                    decimal? se_qty = null;
    //                    string CONTAINER_TRUCK = null;//柜车（实质取值为SAP 041N里的备注）
    //                    string TRAIN_NUMBER = null;//车次
    //                    string BOXS_NUMBERS = null;//箱数


    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        //BDM_SE_SHIPMENT_NOTIFICATION_M Table fields

    //                        if (dbNodes[c].Name.Equals("BSTNK"))
    //                            po_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VBELN_V"))
    //                            se_id = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZZLH"))
    //                            workorder_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VBELN_L"))
    //                            delivery_no1 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LFART"))
    //                            delivery_no_type = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ERDAT"))
    //                            createdate = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("AEDAT"))
    //                            modifydate = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WADAT"))
    //                            plan_date = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("STATUS"))
    //                        {
    //                            if (dbNodes[c].InnerText == "0" || dbNodes[c].InnerText == "1")
    //                            {
    //                                status = "7";
    //                            }
    //                            else if (dbNodes[c].InnerText == "9")
    //                            {
    //                                status = "99";
    //                            }

    //                        }

    //                        //BDM_SE_SHIPMENT_NOTIFICATION_D Table fields

    //                        else if (dbNodes[c].Name.Equals("VBELN_P"))
    //                            delivery_no2 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POSNR"))
    //                            delivery_seq = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WERKS"))
    //                            factory_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LGORT"))
    //                            warehourse_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MATNR"))
    //                            item_no = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("LFIMG"))
    //                            delivery_qty = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("KWMENG"))
    //                            se_qty = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZS_NO"))
    //                            BOXS_NUMBERS = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCSEQ"))
    //                            TRAIN_NUMBER = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZCABINET_CAR"))
    //                            CONTAINER_TRUCK = dbNodes[c].InnerText;
    //                    }


    //                    string checkSql = string.Format(@"select * from bmd_se_shipment_m where delivery_no='{0}'", delivery_no1);
    //                    OracleCommand checkCmd = new OracleCommand(checkSql, conMES);
    //                    checkCmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter checkDa = new OracleDataAdapter(checkCmd);
    //                    DataTable dtCheckSql = new DataTable();

    //                    checkDa.Fill(dtCheckSql);


    //                    //只用来更新新增加的字段（柜车、车次、箱数）
    //                    string sqlMM = string.Format($@"update BDM_SE_SHIPMENT_NOTIFICATION_M set CONTAINER_TRUCK='{CONTAINER_TRUCK}',TRAIN_NUMBER='{TRAIN_NUMBER}',BOXS_NUMBERS='{BOXS_NUMBERS}' where  delivery_no='{delivery_no1}'");
    //                    OracleCommand cmdMM = new OracleCommand(sqlMM, conMES);
    //                    cmdMM = new OracleCommand(sqlMM, conMES);
    //                    cmdMM.CommandType = CommandType.Text;
    //                    cmdMM.ExecuteNonQuery();



    //                    if (dtCheckSql.Rows.Count > 0)
    //                    {
    //                        retob.Message = "此出货通知单号已出货，不接受变更";
    //                        retob.Status = "Fail";
    //                    }
    //                    else
    //                    {
    //                        //判断字典是否已经存在,如果存在直接insert，不存在则add key，删除以前信息，在insert资料
    //                        if (delyNo.ContainsValue(delivery_no1) == false)
    //                        {
    //                            string sqlM = string.Format(@"delete from BDM_SE_SHIPMENT_NOTIFICATION_M where DELIVERY_NO='{0}'", delivery_no1);
    //                            OracleCommand cmdM = new OracleCommand(sqlM, conMES);
    //                            cmdM = new OracleCommand(sqlM, conMES);
    //                            cmdM.CommandType = CommandType.Text;
    //                            cmdM.ExecuteNonQuery();

    //                            string sqlD = string.Format(@"delete from BDM_SE_SHIPMENT_NOTIFICATION_D where DELIVERY_NO='{0}'", delivery_no1);
    //                            OracleCommand cmdD = new OracleCommand(sqlD, conMES);
    //                            cmdD = new OracleCommand(sqlD, conMES);
    //                            cmdD.CommandType = CommandType.Text;
    //                            cmdD.ExecuteNonQuery();

    //                            delyNo.Add(string.Format("DelyNo{0}", p), delivery_no1);
    //                        }


    //                        string sql = "select * from BDM_SE_SHIPMENT_NOTIFICATION_M where DELIVERY_NO ='" + delivery_no1 + "'";

    //                        OracleCommand cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;

    //                        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                        DataTable dtcheck = new DataTable();

    //                        da.Fill(dtcheck);

    //                        if (dtcheck.Rows.Count > 0)
    //                        {
    //                            //Update to WMS
    //                            sql = "UPDATE  BDM_SE_SHIPMENT_NOTIFICATION_M set po_no='" + po_no + "', se_id='" + se_id + "' , workorder_no = '" + workorder_no + "', delivery_no_type = '" + delivery_no_type + "', createdate=to_date('" + createdate + "','yyyy-mm-dd'), modifydate = to_date('" + modifydate + "','yyyy-mm-dd'), plan_date=to_date('" + plan_date + "','yyyy-mm-dd'),status='" + status + "',BOXS_NUMBERS='" + BOXS_NUMBERS + "',TRAIN_NUMBER='" + TRAIN_NUMBER + "',CONTAINER_TRUCK='" + CONTAINER_TRUCK + "' where delivery_no ='" + delivery_no1 + "'";
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            updatecount++;
    //                        }
    //                        else
    //                        {
    //                            //Insert to WMS
    //                            sql = "INSERT INTO BDM_SE_SHIPMENT_NOTIFICATION_M (po_no,se_id,workorder_no,delivery_no,delivery_no_type,createdate,modifydate,plan_date,status,BOXS_NUMBERS,TRAIN_NUMBER,CONTAINER_TRUCK) " +
    //                                "VALUES ('" + po_no + "','" + se_id + "','" + workorder_no + "','" + delivery_no1 + "','" + delivery_no_type + "',to_date('" + createdate + "','yyyy-mm-dd'),to_date('" + modifydate + "','yyyy-mm-dd'),to_date('" + plan_date + "','yyyy-mm-dd'),'" + status + "','" + BOXS_NUMBERS + "','" + TRAIN_NUMBER + "','" + CONTAINER_TRUCK + "')"; // C#
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            insertcount++;
    //                        }


    //                        sql = "select * from BDM_SE_SHIPMENT_NOTIFICATION_D where DELIVERY_NO ='" + delivery_no2 + "' and delivery_seq='" + delivery_seq + "' ";

    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;

    //                        da = new OracleDataAdapter(cmd);

    //                        dtcheck = new DataTable();

    //                        da.Fill(dtcheck);


    //                        if (dtcheck.Rows.Count > 0)
    //                        {
    //                            //Update to WMS
    //                            sql = "UPDATE  BDM_SE_SHIPMENT_NOTIFICATION_D set factory_no='" + factory_no + "' , warehourse_no = '" + warehourse_no + "', item_no='" + item_no + "', delivery_qty = '" + delivery_qty + "', se_qty='" + se_qty + "' where delivery_no ='" + delivery_no2 + "' and delivery_seq='" + delivery_seq + "' ";
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            updatecount++;
    //                        }
    //                        else
    //                        {
    //                            //Insert to WMS
    //                            sql = "INSERT INTO BDM_SE_SHIPMENT_NOTIFICATION_D (delivery_no,delivery_seq,factory_no,warehourse_no,item_no,delivery_qty,se_qty) VALUES ('" + delivery_no2 + "','" + delivery_seq + "','" + factory_no + "','" + warehourse_no + "','" + item_no + "','" + delivery_qty + "','" + se_qty + "')"; // C#
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            insertcount++;
    //                        }
    //                    }
    //                }
    //            }
    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }
    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //        //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    #endregion

    [WebMethod]
    public Cls_Data_Return SyncMES022_025_ShippingNotice(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        Dictionary<string, string> delyNo = new Dictionary<string, string>();

        try
        {
            //---------main3--------start--
            //UserCheck3(objInp);
            //---------main3--------end--

            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            mesEnvConfig.LoadXml(objInp.InputXml);
            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        //BDM_SE_SHIPMENT_NOTIFICATION_M Table fields
                        string po_no = null;
                        string se_id = null;
                        string workorder_no = null;
                        string delivery_no1 = null;
                        string delivery_no_type = null;
                        string createdate = null;
                        string modifydate = null;
                        string plan_date = null;
                        string status = null;
                        string CONTAINER_TRUCK = null;//Container truck (the actual value is the remark in SAP 041N)
                        string TRAIN_NUMBER = null;//train number
                        string BOXS_NUMBERS = null;//Number of boxes
                        string CUSTOMER_PO = null;//Customer PO
                        string PO_AGGREGATOR = null;//PO Line Aggregator

                        //BDM_SE_SHIPMENT_NOTIFICATION_D Table fields
                        string delivery_no2 = null;
                        string delivery_seq = null;
                        string factory_no = null;
                        string warehourse_no = null;
                        string item_no = null;
                        decimal? delivery_qty = null;
                        decimal? se_qty = null;
                        string po_seq = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            //BDM_SE_SHIPMENT_NOTIFICATION_M Table fields
                            if (dbNodes[c].Name.Equals("BSTNK"))
                                po_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VBELN_V"))
                                se_id = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZZLH"))
                                workorder_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VBELN_L"))
                                delivery_no1 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LFART"))
                                delivery_no_type = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ERDAT"))
                                createdate = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT"))
                                modifydate = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WADAT"))
                                plan_date = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STATUS"))
                            {
                                if (dbNodes[c].InnerText == "0" || dbNodes[c].InnerText == "1")
                                {
                                    status = "7";
                                }
                                else if (dbNodes[c].InnerText == "9")
                                {
                                    status = "99";
                                }
                            }
                            else if (dbNodes[c].Name.Equals("ZS_NO"))
                                BOXS_NUMBERS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCSEQ"))
                                TRAIN_NUMBER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCABINET_CAR"))
                                CONTAINER_TRUCK = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPONO"))
                                CUSTOMER_PO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPLA"))
                                PO_AGGREGATOR = dbNodes[c].InnerText;

                            //BDM_SE_SHIPMENT_NOTIFICATION_D Table fields
                            else if (dbNodes[c].Name.Equals("VBELN_P"))
                                delivery_no2 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("POSNR"))
                                delivery_seq = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WERKS"))
                                factory_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LGORT"))
                                warehourse_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                item_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LFIMG"))
                                delivery_qty = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("KWMENG"))
                                se_qty = Convert.ToDecimal(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("ZPLI"))
                                po_seq = dbNodes[c].InnerText;
                        }

                        string checkSql = string.Format(@"select * from bmd_se_shipment_m where delivery_no='{0}'", delivery_no1);
                        OracleCommand checkCmd = new OracleCommand(checkSql, conMES);
                        checkCmd.CommandType = CommandType.Text;

                        OracleDataAdapter checkDa = new OracleDataAdapter(checkCmd);
                        DataTable dtCheckSql = new DataTable();
                        checkDa.Fill(dtCheckSql);

                        //Only used to update newly added fields (container truck, train number, number of boxes)
                        string sqlMM = string.Format($@"update BDM_SE_SHIPMENT_NOTIFICATION_M set CONTAINER_TRUCK='{CONTAINER_TRUCK}',TRAIN_NUMBER='{TRAIN_NUMBER}',BOXS_NUMBERS='{BOXS_NUMBERS}' where  delivery_no='{delivery_no1}'");
                        OracleCommand cmdMM = new OracleCommand(sqlMM, conMES);
                        cmdMM = new OracleCommand(sqlMM, conMES);
                        cmdMM.CommandType = CommandType.Text;
                        cmdMM.ExecuteNonQuery();

                        if (dtCheckSql.Rows.Count > 0)
                        {
                            retob.Message = "This shipping notice number has been shipped and no changes will be accepted.";
                            retob.Status = "Fail";
                        }
                        else
                        {
                            //Determine whether the dictionary already exists. If it exists, insert it directly. If it does not exist, add key and delete the previous information. Insert data
                            if (delyNo.ContainsValue(delivery_no1) == false)
                            {
                                string sqlM = string.Format(@"delete from BDM_SE_SHIPMENT_NOTIFICATION_M where DELIVERY_NO='{0}'", delivery_no1);
                                OracleCommand cmdM = new OracleCommand(sqlM, conMES);
                                cmdM = new OracleCommand(sqlM, conMES);
                                cmdM.CommandType = CommandType.Text;
                                cmdM.ExecuteNonQuery();

                                string sqlD = string.Format(@"delete from BDM_SE_SHIPMENT_NOTIFICATION_D where DELIVERY_NO='{0}'", delivery_no1);
                                OracleCommand cmdD = new OracleCommand(sqlD, conMES);
                                cmdD = new OracleCommand(sqlD, conMES);
                                cmdD.CommandType = CommandType.Text;
                                cmdD.ExecuteNonQuery();

                                delyNo.Add(string.Format("DelyNo{0}", p), delivery_no1);
                            }

                            string sql = "select * from BDM_SE_SHIPMENT_NOTIFICATION_M where DELIVERY_NO ='" + delivery_no1 + "'";
                            OracleCommand cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            OracleDataAdapter da = new OracleDataAdapter(cmd);
                            DataTable dtcheck = new DataTable();
                            da.Fill(dtcheck);
                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to WMS
                                sql = $@"UPDATE BDM_SE_SHIPMENT_NOTIFICATION_M
   SET PO_NO            = '{po_no}',
       SE_ID            = '{se_id}',
       WORKORDER_NO     = '{workorder_no}',
       DELIVERY_NO_TYPE = '{delivery_no_type}',
       CREATEDATE       = TO_DATE('{createdate}', 'yyyy-mm-dd'),
       MODIFYDATE       = TO_DATE('{modifydate}', 'yyyy-mm-dd'),
       PLAN_DATE        = TO_DATE('{plan_date}', 'yyyy-mm-dd'),
       STATUS           = '{status}',
       BOXS_NUMBERS     = '{BOXS_NUMBERS}',
       TRAIN_NUMBER     = '{TRAIN_NUMBER}',
       CONTAINER_TRUCK  = '{CONTAINER_TRUCK}',
       CUSTOMER_PO      = '{CUSTOMER_PO}',
       PO_AGGREGATOR    = '{PO_AGGREGATOR}'
 WHERE DELIVERY_NO = '{delivery_no1}'";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to WMS
                                sql = $@"INSERT INTO BDM_SE_SHIPMENT_NOTIFICATION_M
  (PO_NO,
  SE_ID,
   WORKORDER_NO,
   DELIVERY_NO,
   DELIVERY_NO_TYPE,
   CREATEDATE,
   MODIFYDATE,
   PLAN_DATE,
   STATUS,
   BOXS_NUMBERS,
   TRAIN_NUMBER,
   CONTAINER_TRUCK,
   CUSTOMER_PO,
   PO_AGGREGATOR)
VALUES
  ('{po_no}',
   '{se_id}',
   '{workorder_no}',
   '{delivery_no1}',
   '{delivery_no_type}',
   TO_DATE('{createdate}', 'yyyy-mm-dd'),
   TO_DATE('{modifydate}', 'yyyy-mm-dd'),
   TO_DATE('{plan_date}', 'yyyy-mm-dd'),
   '{status}',
   '{BOXS_NUMBERS}',
   '{TRAIN_NUMBER}',
   '{CONTAINER_TRUCK}',
   '{CUSTOMER_PO}',
   '{PO_AGGREGATOR}')"; // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }

                            sql = "select * from BDM_SE_SHIPMENT_NOTIFICATION_D where DELIVERY_NO ='" + delivery_no2 + "' and delivery_seq='" + delivery_seq + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            da = new OracleDataAdapter(cmd);
                            dtcheck = new DataTable();
                            da.Fill(dtcheck);

                            if (dtcheck.Rows.Count > 0)
                            {
                                //Update to WMS
                                sql = $@"UPDATE BDM_SE_SHIPMENT_NOTIFICATION_D
   SET FACTORY_NO    = '{factory_no}',
       WAREHOURSE_NO = '{warehourse_no}',
       ITEM_NO       = '{item_no}',
       DELIVERY_QTY  = '{delivery_qty}',
       SE_QTY        = '{se_qty}',
       PO_SEQ        = '{po_seq}'
 WHERE DELIVERY_NO = '{delivery_no2}'
   AND DELIVERY_SEQ = '{delivery_seq}'";
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                updatecount++;
                            }
                            else
                            {
                                //Insert to WMS
                                sql = $@"INSERT INTO BDM_SE_SHIPMENT_NOTIFICATION_D
  (DELIVERY_NO,
   DELIVERY_SEQ,
   FACTORY_NO,
   WAREHOURSE_NO,
   ITEM_NO,
   DELIVERY_QTY,
   SE_QTY,
   PO_SEQ)
VALUES
  ('{delivery_no2}',
   '{delivery_seq}',
   '{factory_no}',
   '{warehourse_no}',
   '{item_no}',
   '{delivery_qty}',
   '{se_qty}',
   '{po_seq}')"; // C#
                                cmd = new OracleCommand(sql, conMES);
                                cmd.CommandType = CommandType.Text;
                                cmd.ExecuteNonQuery();
                                insertcount++;
                            }
                        }
                    }
                }
                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true)
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES023_MES024_MES026(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        //wms_pick_m Table fields
                        string PICK_NO_M = null;
                        string ORG_ID = null;
                        string STOC_NO = null;
                        string PICK_TYPE = null;
                        string DEPT_NO = null;
                        string COST_CENTER = null;
                        string TRANS_TYPE = null;
                        string REQ_DATE = null;
                        string REMARK = null;
                        string STATUS = null;
                        string VEND_NO = null;
                        string INSERT_USER = null;
                        string INSERT_DATE_M = null;
                        string LAST_DATE_M = null;
                        string ORDER_NO = null;
                        string interface_no = null;
                        string COL1_M = null;

                        //wms_trans_d Table fields
                        string PICK_NO_D = null;
                        string PICK_SEQ = null;
                        string RESERVED_NO = null;
                        int? RESERVED_SEQ = null;
                        string TRANS_REASON = null;
                        string ITEM_NO = null;
                        string REQ_QTY = null;
                        string ALLOW_QTY = null;
                        string FINISH_QTY = null;
                        string NOTE = null;
                        string COL3 = null;
                        string INSERT_DATE_D = null;
                        string LAST_DATE_D = null;
                        string PRODUCTION_ORDER = null;
                        string IS_DELETE = null;
                        string COL4_D = null;
                        string COL5_D = null;



                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            //wms_pick_m Table fields

                            if (dbNodes[c].Name.Equals("PICK_NO_M"))
                                PICK_NO_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ORG_ID"))
                                ORG_ID = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STOC_NO"))
                                STOC_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PICK_TYPE"))
                                PICK_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("DEPT_NO"))
                                DEPT_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("COST_CENTER"))
                                COST_CENTER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("TRANS_TYPE"))
                                TRANS_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("REQ_DATE"))
                                REQ_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("REMARK"))
                                REMARK = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STATUS"))
                                STATUS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VEND_NO"))
                                VEND_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INSERT_USER"))
                                INSERT_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INSERT_DATE_M"))
                                INSERT_DATE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_DATE_M"))
                                LAST_DATE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ORDER_NO"))
                                ORDER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INTERFACE_NO"))
                                interface_no = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZSLTP"))
                                COL1_M = dbNodes[c].InnerText;


                            //wms_pick_d Table fields

                            else if (dbNodes[c].Name.Equals("PICK_NO_D"))
                                PICK_NO_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PICK_SEQ"))
                                PICK_SEQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("RESERVED_NO"))
                                RESERVED_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("RESERVED_SEQ"))
                                RESERVED_SEQ = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("TRANS_REASON"))
                                TRANS_REASON = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ITEM_NO"))
                                ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("REQ_QTY"))
                                REQ_QTY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ALLOW_QTY"))
                                ALLOW_QTY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("FINISH_QTY"))
                                FINISH_QTY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("NOTE"))
                                NOTE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("COL3"))
                                COL3 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INSERT_DATE_D"))
                                INSERT_DATE_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LAST_DATE_D"))
                                LAST_DATE_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PRODUCTION_ORDER"))
                                PRODUCTION_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("IS_DELETE"))
                                IS_DELETE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZODSZ"))
                                COL4_D = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZART2"))
                                COL5_D = dbNodes[c].InnerText;
                        }


                        string sql = "select * from wms_pick_m where PICK_NO ='" + PICK_NO_M + "'";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to WMS
                            sql = "UPDATE  wms_pick_m set ORG_ID='" + ORG_ID + "',STOC_NO='" + STOC_NO + "',PICK_TYPE='" + PICK_TYPE + "',DEPT_NO='" + DEPT_NO + "',COST_CENTER='" + COST_CENTER + "',TRANS_TYPE='" + TRANS_TYPE + "',REQ_DATE = to_date('" + REQ_DATE + "','yyyy-mm-dd'),REMARK='" + REMARK + "',STATUS='" + STATUS + "',VEND_NO='" + VEND_NO + "',INSERT_USER='" + INSERT_USER + "',INSERT_DATE = to_date('" + INSERT_DATE_M + "','yyyy-mm-dd'),LAST_DATE = to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),ORDER_NO='" + ORDER_NO + "',interface_no='" + interface_no + "',COL1='" + COL1_M + "' where PICK_NO ='" + PICK_NO_M + "'";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to WMS
                            sql = "INSERT INTO wms_pick_m (PICK_NO,ORG_ID,STOC_NO,PICK_TYPE,DEPT_NO,COST_CENTER,TRANS_TYPE,REQ_DATE,REMARK,STATUS,VEND_NO,INSERT_USER,INSERT_DATE,LAST_DATE,ORDER_NO,INTERFACE_NO,COL1) VALUES ('" + PICK_NO_M + "','" + ORG_ID + "','" + STOC_NO + "','" + PICK_TYPE + "','" + DEPT_NO + "','" + COST_CENTER + "','" + TRANS_TYPE + "',to_date('" + REQ_DATE + "','yyyy-mm-dd'),'" + REMARK + "','" + STATUS + "','" + VEND_NO + "','" + INSERT_USER + "',to_date('" + INSERT_DATE_M + "','yyyy-mm-dd'),to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),'" + ORDER_NO + "','" + interface_no + "','" + COL1_M + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                        sql = "select * from wms_pick_d where PICK_NO ='" + PICK_NO_D + "' and PICK_SEQ='" + PICK_SEQ + "'";

                        cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        da = new OracleDataAdapter(cmd);

                        DataTable dtpick = new DataTable();

                        da.Fill(dtpick);


                        if (dtpick.Rows.Count > 0)
                        {
                            //Update to WMS
                            sql = "UPDATE  wms_pick_d set  RESERVED_NO='" + RESERVED_NO + "' , RESERVED_SEQ = '" + RESERVED_SEQ + "', TRANS_REASON='" + TRANS_REASON + "', ITEM_NO='" + ITEM_NO + "', REQ_QTY = '" + REQ_QTY + "', ALLOW_QTY='" + ALLOW_QTY + "',NOTE='" + NOTE + "',COL3='" + COL3 + "',INSERT_DATE=to_date('" + INSERT_DATE_D + "','yyyy-mm-dd'),LAST_DATE = to_date('" + LAST_DATE_D + "','yyyy-mm-dd'), PRODUCTION_ORDER='" + PRODUCTION_ORDER + "', IS_DELETE='" + IS_DELETE + "',COL4='" + COL4_D + "',COL5='" + COL5_D + "', SAP_SYNC_DATE=sysdate where PICK_NO ='" + PICK_NO_D + "' and PICK_SEQ='" + PICK_SEQ + "'";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to WMS
                            sql = "INSERT INTO wms_pick_d (PICK_NO,PICK_SEQ,RESERVED_NO,RESERVED_SEQ,TRANS_REASON,ITEM_NO,REQ_QTY,ALLOW_QTY,FINISH_QTY,NOTE,COL3,INSERT_DATE,LAST_DATE,PRODUCTION_ORDER,IS_DELETE,COL4,COL5,SAP_SYNC_DATE) VALUES ('" + PICK_NO_D + "','" + PICK_SEQ + "','" + RESERVED_NO + "','" + RESERVED_SEQ + "','" + TRANS_REASON + "','" + ITEM_NO + "','" + REQ_QTY + "','" + ALLOW_QTY + "','" + FINISH_QTY + "','" + NOTE + "','" + COL3 + "',to_date('" + INSERT_DATE_D + "','yyyy-mm-dd'),to_date('" + LAST_DATE_D + "','yyyy-mm-dd'), '" + PRODUCTION_ORDER + "','" + IS_DELETE + "','" + COL4_D + "','" + COL5_D + "',sysdate)"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    //[WebMethod]
    //public Cls_Data_Return SyncMES037_Warehouse_transfer_SAP(Cls_Data_Return objInp)
    //{
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        conMES.Open();

    //        OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataSet dscheck = new DataSet("soapenv_body");
    //        DataTable dtcheck = new DataTable("row");

    //        da.Fill(dtcheck);

    //        dscheck.Tables.Add(dtcheck);
    //        if (dtcheck.Rows.Count <= 0)
    //        {
    //            retob.Message = "No Records Found";
    //        }
    //        else
    //        {
    //            retob.Message = dscheck.GetXml();
    //        }

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    //[WebMethod]
    //public Cls_Data_Return SyncMES040_Sales(Cls_Data_Return objInp)
    //{
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        conMES.Open();

    //        OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataSet dscheck = new DataSet("soapenv_body");
    //        DataTable dtcheck = new DataTable("row");

    //        da.Fill(dtcheck);

    //        dscheck.Tables.Add(dtcheck);
    //        if (dtcheck.Rows.Count <= 0)
    //        {
    //            retob.Message = "No Records Found";
    //        }
    //        else
    //        {
    //            retob.Message = dscheck.GetXml();
    //        }
    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    //[WebMethod]
    //public Cls_Data_Return SyncMES044_Production_report_transfer_SAP(Cls_Data_Return objInp)
    //{
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        conMES.Open();

    //        OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataSet dscheck = new DataSet("soapenv_body");
    //        DataTable dtcheck = new DataTable("row");

    //        da.Fill(dtcheck);

    //        dscheck.Tables.Add(dtcheck);
    //        if (dtcheck.Rows.Count <= 0)
    //        {
    //            retob.Message = "No Records Found";
    //        }
    //        else
    //        {
    //            retob.Message = dscheck.GetXml();
    //        }

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    //[WebMethod]
    //public Cls_Data_Return SyncMES045_ProcessOutsource(Cls_Data_Return objInp)
    //{
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        conMES.Open();

    //        OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataSet dscheck = new DataSet("soapenv_body");
    //        DataTable dtcheck = new DataTable("row");

    //        da.Fill(dtcheck);

    //        dscheck.Tables.Add(dtcheck);
    //        if (dtcheck.Rows.Count <= 0)
    //        {
    //            retob.Message = "No Records Found";
    //        }
    //        else
    //        {
    //            retob.Message = dscheck.GetXml();
    //        }

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    [WebMethod]
    public Cls_Data_Return SyncMES046_WarehouseTransferManagement(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        //table one
                        string MOVE_NO = null;
                        string MOVE_DATE = null;
                        string IN_ORG_ID = null;
                        string IN_STOCNO = null;
                        string OUT_ORG_ID = null;
                        string OUT_STOCNO = null;
                        string STATUS = "2";
                        string ORDERTYPE = "B";


                        //Table two
                        //string MOVE_NO = null;
                        int? MOVE_SEQ = null;
                        string ITEM_NO = null;
                        string UNIT = null;
                        string MOVE_BATCH = null;
                        decimal? MOVE_QTY = null;




                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("RSNUM"))
                                MOVE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BDTER"))
                                MOVE_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UMWRK"))
                                IN_ORG_ID = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("UMLGO"))
                                IN_STOCNO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WERKS"))
                                OUT_ORG_ID = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LGORT"))
                                OUT_STOCNO = dbNodes[c].InnerText;
                            //Table two
                            else if (dbNodes[c].Name.Equals("RSNUM"))
                                MOVE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("RSPOS"))
                                MOVE_SEQ = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MEINS"))
                                UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CHARG"))
                                MOVE_BATCH = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BDMNG"))
                                MOVE_QTY = Convert.ToDecimal(dbNodes[c].InnerText);

                        }


                        string sql = "select * from wms_move_m where MOVE_NO='" + MOVE_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  wms_move_m set MOVE_DATE=to_date('" + MOVE_DATE + "', 'yyyy-mm-dd'),IN_ORG_ID='" + IN_ORG_ID + "',IN_STOCNO='" + IN_STOCNO + "'," +
                                "" + "OUT_ORG_ID='" + OUT_ORG_ID + "',OUT_STOCNO='" + OUT_STOCNO + "',STATUS='" + STATUS + "',ORDERTYPE='" + ORDERTYPE + "'where MOVE_NO='" + MOVE_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO wms_move_m(MOVE_NO,MOVE_DATE,IN_ORG_ID,IN_STOCNO,OUT_ORG_ID,OUT_STOCNO,STATUS,ORDERTYPE) " +
                                   "VALUES ('" + MOVE_NO + "', to_date('" + MOVE_DATE + "', 'yyyy-mm-dd') ,'" + IN_ORG_ID + "','" + IN_STOCNO + "','" + OUT_ORG_ID + "'," +
                                   "'" + OUT_STOCNO + "','" + STATUS + "','" + ORDERTYPE + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                        sql = "select * from wms_move_d where MOVE_NO='" + MOVE_NO + "' and MOVE_SEQ='" + MOVE_SEQ + "' ";

                        cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        da = new OracleDataAdapter(cmd);

                        dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  wms_move_d set ITEM_NO='" + ITEM_NO + "',UNIT='" + UNIT + "'," +
                                "" + "MOVE_BATCH='" + MOVE_BATCH + "',MOVE_QTY='" + MOVE_QTY + "' where MOVE_NO='" + MOVE_NO + "' and MOVE_SEQ='" + MOVE_SEQ + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO wms_move_d(MOVE_NO,MOVE_SEQ,ITEM_NO,UNIT,MOVE_BATCH,MOVE_QTY)" +
                                   "VALUES ('" + MOVE_NO + "','" + MOVE_SEQ + "','" + ITEM_NO + "','" + UNIT + "','" + MOVE_BATCH + "'," +
                                   "'" + MOVE_QTY + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }




                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES048_WarehouseMaterialProperties(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        //table one
                        string ORG_ID = null;
                        string WAREHOUSE_CODE = null;
                        string ITEM_NO = null;
                        string ITEM_TYPE = null;
                        string UDF01 = null;
                        string UDF02 = null;
                        int? OVER_RATE = null;
                        string LOCATION_CODE = null;
                        string PACKING_QTY = null;




                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("WERKS"))
                                ORG_ID = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LGORT"))
                                WAREHOUSE_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZKCFL"))
                                ITEM_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZYLL"))
                                UDF01 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZZSFL"))
                                UDF02 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZZDFL"))
                                OVER_RATE = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("LOCATION_CODE"))
                                LOCATION_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PACKING_QTY"))
                                PACKING_QTY = dbNodes[c].InnerText;
                        }


                        string sql = "select * from mms_material_default_storage where  ORG_ID='" + ORG_ID + "' and WAREHOUSE_CODE='" + WAREHOUSE_CODE + "' and ITEM_NO='" + ITEM_NO + "'";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  mms_material_default_storage set ITEM_TYPE='" + ITEM_TYPE + "',UDF01='" + UDF01 + "' ,UDF02='" + UDF02 + "',OVER_RATE='" + OVER_RATE + "',LOCATION_CODE='" + LOCATION_CODE + "',PACKING_QTY='" + PACKING_QTY + "' where ORG_ID='" + ORG_ID + "' and WAREHOUSE_CODE='" + WAREHOUSE_CODE + "' and ITEM_NO='" + ITEM_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO mms_material_default_storage(ORG_ID,WAREHOUSE_CODE,ITEM_NO,ITEM_TYPE,UDF01,UDF02,OVER_RATE,LOCATION_CODE,PACKING_QTY) " +
                                   "VALUES ('" + ORG_ID + "', '" + WAREHOUSE_CODE + "','" + ITEM_NO + "','" + ITEM_TYPE + "'," +
                                             "'" + UDF01 + "','" + UDF02 + "','" + OVER_RATE + "','" + LOCATION_CODE + "','" + PACKING_QTY + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }
                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES049(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            int insertcount = 0;
            int updatecount = 0;

            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        //table one
                        string VOUCHER_NO = null;
                        string TRANS_TYPE = null;
                        string SAP_YEAR = null;
                        string SAP_DELIVERY_NO = null;
                        string SAP_MESSAGE = null;
                        string SAP_STATUS = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("VOUCHER_NO"))
                                VOUCHER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("TRANS_TYPE"))
                                TRANS_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAP_YEAR"))
                                SAP_YEAR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAP_DELIVERY_NO"))
                                SAP_DELIVERY_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAP_MESSAGE"))
                                SAP_MESSAGE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAP_STATUS"))
                                SAP_STATUS = dbNodes[c].InnerText;
                        }

                        string sql;
                        OracleCommand cmd;
                        //string sql = "select * from wms_to_sap_list where  VOUCHER_NO = '" + VOUCHER_NO + "' AND TRANS_TYPE = '" + TRANS_TYPE + "' ";

                        //OracleCommand cmd = new OracleCommand(sql, conMES);
                        //cmd.CommandType = CommandType.Text;

                        //OracleDataAdapter da = new OracleDataAdapter(cmd);

                        //DataTable dtcheck = new DataTable();

                        //da.Fill(dtcheck);

                        //if (dtcheck.Rows.Count > 0)
                        //{
                        if (TRANS_TYPE == "711" || TRANS_TYPE == "712")
                        {
                            sql = "update wms_to_sap_list set SAP_YEAR = '" + SAP_YEAR + "', SAP_DELIVERY_NO = '" + SAP_DELIVERY_NO + "', SAP_MESSAGE = '" + SAP_MESSAGE + "', SAP_STATUS = '" + SAP_STATUS + "' WHERE VOUCHER_NO = '" + VOUCHER_NO + "' AND TRANS_TYPE = '" + TRANS_TYPE + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            sql = "update wms_to_sap_list set SAP_YEAR='" + SAP_YEAR + "',SAP_DELIVERY_NO='" + SAP_DELIVERY_NO + "',SAP_MESSAGE='" + SAP_MESSAGE + "',SAP_STATUS='" + SAP_STATUS + "' WHERE  VOUCHER_NO='" + VOUCHER_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        //}
                        //else
                        //{
                        //    sql = "INSERT INTO wms_to_sap_list(VOUCHER_NO,TRANS_TYPE,SAP_YEAR,SAP_DELIVERY_NO,SAP_MESSAGE,SAP_STATUS) " +
                        //              "VALUES ('" + VOUCHER_NO + "', '" + TRANS_TYPE + "','" + SAP_YEAR + "','" + SAP_DELIVERY_NO + "'," +
                        //                        "'" + SAP_MESSAGE + "','" + SAP_STATUS + "')"; // C#
                        //    cmd = new OracleCommand(sql, conMES);
                        //    cmd.CommandType = CommandType.Text;
                        //    cmd.ExecuteNonQuery();
                        //    insertcount++;
                        //}


                    }

                }

                objTrans.Commit();
                retob.Message = "Data Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES050(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            int insertcount = 0;
            int updatecount = 0;

            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        //table one
                        string VOUCHER_NO = null;
                        string SAP_YEAR = null;
                        string SAP_DELIVERY_NO = null;
                        string SAP_MESSAGE = null;
                        string SAP_STATUS = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("VOUCHER_NO"))
                                VOUCHER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAP_YEAR"))
                                SAP_YEAR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAP_DELIVERY_NO"))
                                SAP_DELIVERY_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAP_MESSAGE"))
                                SAP_MESSAGE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAP_STATUS"))
                                SAP_STATUS = dbNodes[c].InnerText;
                        }

                        //string sql = "select * from WMS_TO_SAP_DELIVERY_M where  VOUCHER_NO = '" + VOUCHER_NO + "'";

                        //OracleCommand cmd = new OracleCommand(sql, conMES);
                        //cmd.CommandType = CommandType.Text;

                        //OracleDataAdapter da = new OracleDataAdapter(cmd);

                        //DataTable dtcheck = new DataTable();

                        //da.Fill(dtcheck);

                        //if (dtcheck.Rows.Count > 0)
                        //{
                        string sql = "update WMS_TO_SAP_DELIVERY_M set SAP_YEAR='" + SAP_YEAR + "',SAP_DELIVERY_NO='" + SAP_DELIVERY_NO + "',SAP_MESSAGE='" + SAP_MESSAGE + "',SAP_STATUS='" + SAP_STATUS + "' WHERE  VOUCHER_NO='" + VOUCHER_NO + "' ";
                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;
                        cmd.ExecuteNonQuery();
                        updatecount++;
                        //}
                        //else
                        //{
                        //    sql = "INSERT INTO WMS_TO_SAP_DELIVERY_M(VOUCHER_NO,SAP_YEAR,SAP_DELIVERY_NO,SAP_MESSAGE,SAP_STATUS) " +
                        //              "VALUES ('" + VOUCHER_NO + "','" + SAP_YEAR + "','" + SAP_DELIVERY_NO + "'," +
                        //                        "'" + SAP_MESSAGE + "','" + SAP_STATUS + "')"; // C#
                        //    cmd = new OracleCommand(sql, conMES);
                        //    cmd.CommandType = CommandType.Text;
                        //    cmd.ExecuteNonQuery();
                        //    insertcount++;
                        //}
                    }

                }

                objTrans.Commit();
                retob.Message = "Data Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES051_ProcessOutsource(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string ORG_ID_M = null;
                        string ORDER_NO = null;
                        string VEND_NO = null;
                        string ORD_DATE = null;
                        string ORDER_TYPE = null;
                        string CUR_NO = null;
                        string STATUS_M = null;
                        string REMARK = null;
                        string MRP_CODE = null;
                        string INSERT_DATE_M = null;
                        string LAST_DATE_M = null;
                        string interface_no = null;

                        string itORDER_NO = null;
                        decimal? ORDER_SEQ = null;
                        string ORG_ID_I = null;
                        string STOC_NO = null;
                        string ITEM_NO = null;
                        string Description_ShortText = null;
                        string PR_UNIT = null;
                        decimal? ORD_QTY = null;
                        decimal? ALLOW_QTY = null;
                        decimal? RCPT_QTY = 0;
                        decimal? RETURN_QTY = 0;
                        string ORDER_LEVEL = null;
                        string PART_NO = null;
                        string PR_SIZE = null;
                        string PLAN_DATE = null;
                        string STATUS_I = null;
                        string NOTE = null;
                        string GIVE_YN = null;
                        string INSERT_DATE_I = null;
                        string LAST_DATE_I = null;
                        string IS_MTO = null;
                        string SALES_ORDER = null;
                        string WorkOrder_No = null;
                        string Procedure_No = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("WERKS_M"))
                                ORG_ID_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EBELN_M"))
                                ORDER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LIFNR"))
                                VEND_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BEDAT"))
                                ORD_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("BSART"))
                                ORDER_TYPE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PEINH"))
                                CUR_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STATUS_M"))
                                STATUS_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("REMARK"))
                                REMARK = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SUBMI"))
                                MRP_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT_M_1"))
                                INSERT_DATE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT_M_2"))
                                LAST_DATE_M = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("INTERFACE_NO"))
                                interface_no = dbNodes[c].InnerText;

                            else if (dbNodes[c].Name.Equals("EBELN_I"))
                                itORDER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EBELP"))
                            {
                                if (dbNodes[c].InnerText == null || dbNodes[c].InnerText == "")
                                    ORDER_SEQ = null;
                                else
                                    ORDER_SEQ = Convert.ToDecimal(dbNodes[c].InnerText);
                            }
                            else if (dbNodes[c].Name.Equals("WERKS_I"))
                                ORG_ID_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LGORT"))
                                STOC_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                ITEM_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("TXZ01"))
                                Description_ShortText = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LMEIN"))
                                PR_UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MENGE"))
                            {
                                if (dbNodes[c].InnerText == null || dbNodes[c].InnerText == "")
                                    ORD_QTY = null;
                                else
                                    ORD_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            }
                            else if (dbNodes[c].Name.Equals("ZDSHSL"))
                            {
                                if (dbNodes[c].InnerText == null || dbNodes[c].InnerText == "")
                                    ALLOW_QTY = null;
                                else
                                    ALLOW_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
                            }
                            else if (dbNodes[c].Name.Equals("ZKFJDMS"))
                                ORDER_LEVEL = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZBW"))
                                PART_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ATTPY"))
                                PR_SIZE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("EINDT"))
                                PLAN_DATE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STATUS_I"))
                                STATUS_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZWB"))
                                NOTE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("REPOS"))
                                GIVE_YN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT_I_1"))
                                INSERT_DATE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AEDAT_I_2"))
                                LAST_DATE_I = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VBELN"))
                                SALES_ORDER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("AUFNR"))
                                WorkOrder_No = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VORNR"))
                                Procedure_No = dbNodes[c].InnerText;

                        }


                        string sql = "select * from BDM_PURCHASE_ORDER_M where ORDER_NO='" + ORDER_NO + "' ";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  BDM_PURCHASE_ORDER_M set ORG_ID='" + ORG_ID_M + "', ORDER_NO='" + ORDER_NO + "',VEND_NO='" + VEND_NO + "', ORD_DATE=to_date('" + ORD_DATE + "','yyyy-mm-dd'), ORDER_TYPE='" + ORDER_TYPE + "', CUR_NO='" + CUR_NO + "', STATUS='" + STATUS_M + "', REMARK='" + REMARK + "', MRP_CODE='" + MRP_CODE + "', INSERT_DATE=to_date('" + INSERT_DATE_M + "','yyyy-mm-dd'), LAST_DATE=to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),interface_no = '" + interface_no + "' where ORDER_NO='" + ORDER_NO + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO BDM_PURCHASE_ORDER_M(ORG_ID, ORDER_NO,VEND_NO,ORD_DATE,ORDER_TYPE,CUR_NO,STATUS,REMARK,MRP_CODE,INSERT_DATE,LAST_DATE,interface_no) " +
                            "VALUES ('" + ORG_ID_M + "', '" + ORDER_NO + "', '" + VEND_NO + "', to_date('" + ORD_DATE + "','yyyy-mm-dd'), '" + ORDER_TYPE + "', '" + CUR_NO + "', '" + STATUS_M + "', '" + REMARK + "', '" + MRP_CODE + "', to_date('" + INSERT_DATE_M + "','yyyy-mm-dd'), to_date('" + LAST_DATE_M + "','yyyy-mm-dd'),'" + interface_no + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }


                        sql = "select * from BDM_PURCHASE_ORDER_ITEM where ORDER_NO='" + itORDER_NO + "' and ORDER_SEQ='" + ORDER_SEQ + "' ";
                        cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        da = new OracleDataAdapter(cmd);

                        dtcheck = new DataTable();

                        da.Fill(dtcheck);

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = "UPDATE  BDM_PURCHASE_ORDER_ITEM set ORDER_NO='" + itORDER_NO + "',ORDER_SEQ='" + ORDER_SEQ + "',ORG_ID='" + ORG_ID_I + "',STOC_NO='" + STOC_NO + "',ITEM_NO='" + ITEM_NO + "',Description_ShortText='" + Description_ShortText + "',PR_UNIT='" + PR_UNIT + "',ORD_QTY='" + ORD_QTY + "',ALLOW_QTY='" + ALLOW_QTY + "',RCPT_QTY='" + RCPT_QTY + "',RETURN_QTY='" + RETURN_QTY + "',ORDER_LEVEL='" + ORDER_LEVEL + "',PART_NO='" + PART_NO + "',PR_SIZE='" + PR_SIZE + "',PLAN_DATE=to_date('" + PLAN_DATE + "','yyyy-mm-dd'),STATUS='" + STATUS_I + "',NOTE='" + NOTE + "',GIVE_YN='" + GIVE_YN + "',INSERT_DATE=to_date('" + INSERT_DATE_I + "','yyyy-mm-dd'),LAST_DATE=to_date('" + LAST_DATE_I + "','yyyy-mm-dd'),IS_MTO='" + IS_MTO + "',SALES_ORDER='" + SALES_ORDER + "',WorkOrder_No='" + WorkOrder_No + "',Procedure_No='" + Procedure_No + "' where ORDER_NO='" + itORDER_NO + "' and ORDER_SEQ='" + ORDER_SEQ + "' ";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = "INSERT INTO BDM_PURCHASE_ORDER_ITEM(ORDER_NO, ORDER_SEQ,ORG_ID,STOC_NO,ITEM_NO,Description_ShortText,PR_UNIT,ORD_QTY,ALLOW_QTY,RCPT_QTY,RETURN_QTY,ORDER_LEVEL,PART_NO,PR_SIZE,PLAN_DATE,STATUS,NOTE,GIVE_YN,INSERT_DATE,LAST_DATE,IS_MTO,SALES_ORDER,WorkOrder_No,PROCEDURE_NO) " +
                            "VALUES ('" + itORDER_NO + "', '" + ORDER_SEQ + "', '" + ORG_ID_I + "', '" + STOC_NO + "', '" + ITEM_NO + "', '" + Description_ShortText + "', '" + PR_UNIT + "','" + ORD_QTY + "','" + ALLOW_QTY + "','" + RCPT_QTY + "','" + RETURN_QTY + "','" + ORDER_LEVEL + "','" + PART_NO + "','" + PR_SIZE + "',to_date('" + PLAN_DATE + "','yyyy-mm-dd'),'" + STATUS_I + "','" + NOTE + "','" + GIVE_YN + "',to_date('" + INSERT_DATE_I + "','yyyy-mm-dd'),to_date('" + LAST_DATE_I + "','yyyy-mm-dd'),'" + IS_MTO + "','" + SALES_ORDER + "','" + WorkOrder_No + "', '" + Procedure_No + "')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }
                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES052_CdCode(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);

            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string RULE_NO = null;
                        string CODE_NO = null;
                        string NAME_T = null;
                        string LANGUAGE = null;
                        string CREATE_BY = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("CODE_NO"))
                                CODE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("NAME_T"))
                                NAME_T = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("LANGUAGE"))
                                LANGUAGE = dbNodes[c].InnerText;
                        }


                        string sql = "select * from BDM_CD_CODE where CODE_NO='" + CODE_NO + "' and LANGUAGE='" + LANGUAGE + "'";

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to WMS
                            sql = "UPDATE  BDM_CD_CODE set CODE_NO='" + CODE_NO + "',NAME_T='" + NAME_T + "',LANGUAGE='" + LANGUAGE + "' where CODE_NO='" + CODE_NO + "' and LANGUAGE='" + LANGUAGE + "'";
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to WMS
                            sql = "INSERT INTO BDM_CD_CODE(RULE_NO, CODE_NO, NAME_T, LANGUAGE, CREATE_BY) " +
                            "VALUES ('CATEGORY_NO','" + CODE_NO + "','" + NAME_T + "','" + LANGUAGE + "','SAP')"; // C#
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }

                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    //[WebMethod]
    //public Cls_Data_Return SyncMES053_SalesOrderInsteadOfControl(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        int insertcount = 0;
    //        int updatecount = 0;
    //        int failcount = 0;
    //        string erromessage = "";
    //        //string myXML = " <soapenv_body><row><AUFNR>1100009172</AUFNR><VBELN>1000008644</VBELN><POSNR>11</POSNR><MATNR>GW06163</MATNR><ZVBELN>1000008638</ZVBELN><ZPOSNR>11</ZPOSNR><ZMENG>30.000 </ZMENG><ZLSDAT>2022-06-02</ZLSDAT><ZLSTIM>160843</ZLSTIM></row></soapenv_body>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);
    //        //mesEnvConfig.LoadXml(myXML);
    //        XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
    //        if (parentNode.Count > 0)
    //        {
    //            //IsValidXML = true;
    //            conMES.Open();
    //            objTrans = conMES.BeginTransaction();

    //            for (int p = 0; p < parentNode.Count; p++)
    //            {
    //                dbNodes = parentNode[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {


    //                    string AUFNR = null;
    //                    string VBELN = null;
    //                    string POSNR = null;
    //                    string MATNR = null;
    //                    string ZVBELN = null;
    //                    string ZPOSNR = null;
    //                    string ZMENG = null;
    //                    string ZLSDAT = DateTime.Now.ToString("yyyy/MM/dd");
    //                    string ZLSTIM = DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
    //                    string ZDWDAT = DateTime.Now.ToString("yyyy/MM/dd");
    //                    string ZDWTIM = DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
    //                    string ZDWFLG = null;

    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        if (dbNodes[c].Name.Equals("AUFNR"))
    //                            AUFNR = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("VBELN"))
    //                            VBELN = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POSNR"))
    //                            POSNR = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MATNR"))
    //                            MATNR = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZVBELN"))
    //                            ZVBELN = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZPOSNR"))
    //                            ZPOSNR = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZMENG"))
    //                            ZMENG = dbNodes[c].InnerText;
    //                        //else if (dbNodes[c].Name.Equals("ZLSDAT"))
    //                        //ZLSDAT = dbNodes[c].InnerText;
    //                        // else if (dbNodes[c].Name.Equals("ZLSTIM"))
    //                        // ZLSTIM = dbNodes[c].InnerText;
    //                        //else if (dbNodes[c].Name.Equals("ZDWDAT"))
    //                        //ZDWDAT = dbNodes[c].InnerText;
    //                        //else if (dbNodes[c].Name.Equals("ZDWTIM"))
    //                        //ZDWTIM = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZDWFLG"))
    //                            ZDWFLG = dbNodes[c].InnerText;
    //                    }


    //                    string sql = "select * from wms_finishedtrackin_orderlist  where workorder='" + AUFNR + "' ";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);

    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        erromessage += "" + AUFNR + ",";
    //                        failcount++;
    //                        continue;
    //                    }
    //                    else
    //                    {
    //                        string sql1 = "select * from wms_sales_order_replace where PRODUCTION_ORDER='" + AUFNR + "' and       SOURCE_SE_ID='" + ZVBELN + "'";

    //                        OracleCommand cmd1 = new OracleCommand(sql1, conMES);
    //                        cmd1.CommandType = CommandType.Text;

    //                        OracleDataAdapter da11 = new OracleDataAdapter(cmd1);

    //                        DataTable dtcheck1 = new DataTable();

    //                        da11.Fill(dtcheck1);

    //                        if (dtcheck1.Rows.Count > 0)
    //                        {
    //                            //Update to MES
    //                            sql = "update wms_sales_order_replace set SE_ID='" + VBELN + "',SE_SEQ='" + POSNR + "',ITEM_NO='" + MATNR + "',SOURCE_SE_SEQ='" + ZPOSNR + "',QTY='" + ZMENG + "', MODIFYTIME= to_date('" + ZDWDAT + "','yyyy/MM/dd') ,MODIFYDATE=to_date('" + ZDWTIM + " ','yyyy/MM/dd HH24:mi:ss')     WHERE PRODUCTION_ORDER='" + AUFNR + "' and SOURCE_SE_ID='" + ZVBELN + "' ";
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            updatecount++;
    //                        }
    //                        else
    //                        {
    //                            //Insert to MES
    //                            sql = "insert into wms_sales_order_replace(PRODUCTION_ORDER,SE_ID,SE_SEQ,ITEM_NO,SOURCE_SE_ID,SOURCE_SE_SEQ,QTY,INSERT_DATE,INSERT_TIME,MODIFYTIME,MODIFYDATE,SYNC_PZ)" +
    //                                " Values('" + AUFNR + "', '" + VBELN + "', '" + POSNR + "', '" + MATNR + "', '" + ZVBELN + "', '" + ZPOSNR + "', '" + ZMENG + "', to_date('" + ZLSDAT + "','yyyy/MM/dd'), to_date('" + ZLSTIM + "','yyyy/MM/dd HH24:mi:ss'), '', '', '" + ZDWFLG + "')";
    //                            cmd = new OracleCommand(sql, conMES);
    //                            cmd.CommandType = CommandType.Text;
    //                            cmd.ExecuteNonQuery();
    //                            insertcount++;
    //                        }
    //                    }


    //                }

    //            }

    //            objTrans.Commit();
    //            retob.Message += "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records.,Failed (" + failcount + ") Records..";
    //            if (failcount != 0)
    //            {
    //                retob.Message += "These work orders have been warehoused:";
    //                retob.Message += erromessage;
    //            }

    //        }
    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //        //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    [WebMethod]
    public Cls_Data_Return SyncMES053_SalesOrderInsteadOfControl(Cls_Data_Return objInp) //Add by venkat 2024.07.19
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            int insertcount = 0;
            int updatecount = 0;
            //int failcount = 0;
            string erromessage = "";
            //string myXML = " <soapenv_body><row><AUFNR>1100009172</AUFNR><VBELN>1000008644</VBELN><POSNR>11</POSNR><MATNR>GW06163</MATNR><ZVBELN>1000008638</ZVBELN><ZPOSNR>11</ZPOSNR><ZMENG>30.000 </ZMENG><ZLSDAT>2022-06-02</ZLSDAT><ZLSTIM>160843</ZLSTIM></row></soapenv_body>";
            mesEnvConfig.LoadXml(objInp.InputXml);
            //mesEnvConfig.LoadXml(myXML);
            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string AUFNR = null;
                        string VBELN = null;
                        string POSNR = null;
                        string MATNR = null;
                        string ZVBELN = null;
                        string ZPOSNR = null;
                        string ZMENG = null;
                        string ZLSDAT = DateTime.Now.ToString("yyyy/MM/dd");
                        string ZLSTIM = DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
                        string ZDWDAT = DateTime.Now.ToString("yyyy/MM/dd");
                        string ZDWTIM = DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss");
                        string ZDWFLG = null;
                        string ZST = null;

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("AUFNR"))
                                AUFNR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VBELN"))
                                VBELN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("POSNR"))
                                POSNR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                MATNR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZVBELN"))
                                ZVBELN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZPOSNR"))
                                ZPOSNR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZMENG"))
                                ZMENG = dbNodes[c].InnerText;
                            //else if (dbNodes[c].Name.Equals("ZLSDAT"))
                            //ZLSDAT = dbNodes[c].InnerText;
                            // else if (dbNodes[c].Name.Equals("ZLSTIM"))
                            // ZLSTIM = dbNodes[c].InnerText;
                            //else if (dbNodes[c].Name.Equals("ZDWDAT"))
                            //ZDWDAT = dbNodes[c].InnerText;
                            //else if (dbNodes[c].Name.Equals("ZDWTIM"))
                            //ZDWTIM = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZDWFLG"))
                                ZDWFLG = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZST"))
                                ZST = dbNodes[c].InnerText;
                        }
                        string IS_DELETE = "2".Equals(ZST) ? "Y" : "N";

                        string check_sql = $@"SELECT * FROM WMS_SALES_ORDER_REPLACE WHERE PRODUCTION_ORDER='{AUFNR}' AND SOURCE_SE_ID='{ZVBELN}'";
                        OracleCommand cmd = new OracleCommand(check_sql, conMES);
                        cmd.CommandType = CommandType.Text;
                        OracleDataAdapter da11 = new OracleDataAdapter(cmd);
                        DataTable check_dt = new DataTable();
                        da11.Fill(check_dt);
                        if (check_dt.Rows.Count > 0)
                        {
                            //Record the old data at the updated time point to the log
                            string log_sql = $@"INSERT INTO T_WMS_SALES_ORDER_REPLACE_LOG(PRODUCTION_ORDER,SE_ID,SE_SEQ,ITEM_NO,SOURCE_SE_ID,SOURCE_SE_SEQ,QTY,INSERT_TIME,MODIFYTIME,SYNC_PZ,REPLACED_QTY,IS_DELETE)
SELECT PRODUCTION_ORDER,SE_ID,SE_SEQ,ITEM_NO,SOURCE_SE_ID,SOURCE_SE_SEQ,QTY,INSERT_TIME,MODIFYTIME,SYNC_PZ,REPLACED_QTY,IS_DELETE FROM WMS_SALES_ORDER_REPLACE 
WHERE PRODUCTION_ORDER = '{AUFNR}' AND SOURCE_SE_ID = '{ZVBELN}'";
                            cmd = new OracleCommand(log_sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();

                            //Update
                            string update_sql = $@"UPDATE WMS_SALES_ORDER_REPLACE
   SET SE_ID         = '{VBELN}',
       SE_SEQ        = '{POSNR}',
       ITEM_NO       = '{MATNR}',
       SOURCE_SE_SEQ = '{ZPOSNR}',
       QTY           = '{ZMENG}',
       MODIFYDATE    = TRUNC(SYSDATE),
       MODIFYTIME    = SYSDATE,
       IS_DELETE     = '{IS_DELETE}'
 WHERE PRODUCTION_ORDER = '{AUFNR}'
   AND SOURCE_SE_ID = '{ZVBELN}'";
                            cmd = new OracleCommand(update_sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            string insert_sql = $@"INSERT INTO WMS_SALES_ORDER_REPLACE
(PRODUCTION_ORDER,SE_ID,SE_SEQ,ITEM_NO,SOURCE_SE_ID,SOURCE_SE_SEQ,QTY,INSERT_DATE,INSERT_TIME,SYNC_PZ,IS_DELETE) 
VALUES('{AUFNR}','{VBELN}','{POSNR}','{MATNR}','{ZVBELN}','{ZPOSNR}','{ZMENG}',TRUNC(SYSDATE),SYSDATE,'{ZDWFLG}','{IS_DELETE}')";
                            cmd = new OracleCommand(insert_sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }
                    }
                }

                objTrans.Commit();
                retob.Message += "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records.";
                retob.Status = "Success";
            }
            else
            {
                retob.Message = "No Data Exists";
                retob.Status = "Success";
            }

            return retob;
        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES101_SampleLogoList(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            //string retstr = null;
            int insertcount = 0;
            int updatecount = 0;


            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            mesEnvConfig.LoadXml(objInp.InputXml);



            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();


                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        //数据库表MES_SAMPLE_LOGO_LIST 实体
                        string PURCHASE_NO = null;
                        int? PURCHASE_SEQ = null;
                        string STATUS = null;
                        string ORG_ID = null;
                        string SAMPLE_NO = null;
                        string SAMPLE_SEQ = null;
                        string ART_NO = null;
                        string PURPOSE = null;
                        string STAGE = null;
                        string SEASON = null;
                        string TYPE_LEADER = null;
                        string SAMPLE_LEADER = null;
                        string VER = null;
                        string PROCEDURE_NO = null;
                        string PROCESS_NO = null;
                        string PROCESS_NAME = null;
                        string PROCESS_UNIT = null;
                        string PROCESS_LONG_DESC = "";
                        string CONTROL_CODE = "";
                        string PART_NO = "";
                        string MATERIAL_NO = null;
                        string SIZE_NO = null;
                        decimal? QUANTITY = null;
                        decimal? QUANTITY_L = null;
                        decimal? QUANTITY_R = null;
                        string WORK_CENTER_CODE = null;
                        string SUPPLIERS_CODE = null;
                        string PURCHASE_RECORD = null;
                        string SORT_STRING = null;
                        decimal? ISSUED_QUANTITY = null;
                        decimal? RECEIVED_QUANTITY = null;
                        string REMARK = null;
                        string ISSUED_ALL_DAY = null;
                        string ISSUED_ALL_TIME = null;
                        string RECEIVED_ALL_DAY = null;
                        string RECEIVED_ALL_TIME = null;
                        string DELIVERY_DAY = null;
                        string DELIVERY_ALL_TIME = null;
                        string IS_FREE = null;
                        string DEVELOPMENT_UNIT = null;


                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("PURCHASE_NO"))//采购单
                                PURCHASE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PURCHASE_SEQ"))//采购单行号
                                PURCHASE_SEQ = Convert.ToInt32(dbNodes[c].InnerText);
                            else if (dbNodes[c].Name.Equals("STATUS"))//状态待定
                                STATUS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ORG_ID"))//工厂
                                ORG_ID = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAMPLE_NO"))//样品单
                                SAMPLE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("SAMPLE_SEQ"))//样品单行号
                                SAMPLE_SEQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ART_NO"))//ARTNO
                                ART_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PURPOSE"))//用途
                                PURPOSE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STAGE"))//
                                STAGE = dbNodes[c].InnerText; //阶段
                            else if (dbNodes[c].Name.Equals("SEASON"))
                                SEASON = dbNodes[c].InnerText; //季节
                            else if (dbNodes[c].Name.Equals("TYPE_LEADER"))
                                TYPE_LEADER = dbNodes[c].InnerText;//型体负责人
                            else if (dbNodes[c].Name.Equals("SAMPLE_LEADER"))
                                SAMPLE_LEADER = dbNodes[c].InnerText; //版师负责人
                            else if (dbNodes[c].Name.Equals("VER"))
                                VER = dbNodes[c].InnerText; //版本
                            else if (dbNodes[c].Name.Equals("PROCEDURE_NO"))
                                PROCEDURE_NO = dbNodes[c].InnerText; //工序（活动编号）
                            else if (dbNodes[c].Name.Equals("PROCESS_NO"))
                                PROCESS_NO = dbNodes[c].InnerText;//工序编号待定
                            else if (dbNodes[c].Name.Equals("PROCESS_NAME"))
                                PROCESS_NAME = dbNodes[c].InnerText; //工序描述
                            else if (dbNodes[c].Name.Equals("PROCESS_UNIT"))
                                PROCESS_UNIT = dbNodes[c].InnerText; //工序单位
                            else if (dbNodes[c].Name.Equals("PROCESS_LONG_DESC"))
                                PROCESS_LONG_DESC = dbNodes[c].InnerText; //工序长描述
                            else if (dbNodes[c].Name.Equals("CONTROL_CODE"))
                                CONTROL_CODE = dbNodes[c].InnerText; //控制码
                            else if (dbNodes[c].Name.Equals("PART_NO"))
                                PART_NO = dbNodes[c].InnerText; //部件代码
                            else if (dbNodes[c].Name.Equals("MATERIAL_NO"))
                                MATERIAL_NO = dbNodes[c].InnerText; //物料号
                            else if (dbNodes[c].Name.Equals("SIZE_NO"))//SIZE_NO
                                SIZE_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("QUANTITY"))
                                QUANTITY = Convert.ToDecimal(dbNodes[c].InnerText); //数量
                            else if (dbNodes[c].Name.Equals("QUANTITY_L"))
                                QUANTITY_L = Convert.ToDecimal(dbNodes[c].InnerText); //左脚数量
                            else if (dbNodes[c].Name.Equals("QUANTITY_R"))
                                QUANTITY_R = Convert.ToDecimal(dbNodes[c].InnerText);//右脚数量
                            else if (dbNodes[c].Name.Equals("WORK_CENTER_CODE"))
                                WORK_CENTER_CODE = dbNodes[c].InnerText;//工作中心代号
                            else if (dbNodes[c].Name.Equals("SUPPLIERS_CODE"))
                                SUPPLIERS_CODE = dbNodes[c].InnerText;//工艺厂商代号
                            else if (dbNodes[c].Name.Equals("PURCHASE_RECORD"))
                                PURCHASE_RECORD = dbNodes[c].InnerText;//采购信息记录
                            else if (dbNodes[c].Name.Equals("SORT_STRING"))
                                SORT_STRING = dbNodes[c].InnerText;//工序代号
                            else if (dbNodes[c].Name.Equals("ISSUED_QUANTITY"))
                                ISSUED_QUANTITY = Convert.ToDecimal(dbNodes[c].InnerText);//已发数量
                            else if (dbNodes[c].Name.Equals("RECEIVED_QUANTITY"))
                                RECEIVED_QUANTITY = Convert.ToDecimal(dbNodes[c].InnerText);//已收数量
                            else if (dbNodes[c].Name.Equals("REMARK"))
                                REMARK = dbNodes[c].InnerText;//备注
                            else if (dbNodes[c].Name.Equals("ISSUED_ALL_DAY"))
                                ISSUED_ALL_DAY = dbNodes[c].InnerText;//发齐日期
                            else if (dbNodes[c].Name.Equals("ISSUED_ALL_TIME"))
                                ISSUED_ALL_TIME = dbNodes[c].InnerText;//发齐时间
                            else if (dbNodes[c].Name.Equals("RECEIVED_ALL_DAY"))
                                RECEIVED_ALL_DAY = dbNodes[c].InnerText;//收齐日期
                            else if (dbNodes[c].Name.Equals("RECEIVED_ALL_TIME"))
                                RECEIVED_ALL_TIME = dbNodes[c].InnerText;//收齐时间
                            else if (dbNodes[c].Name.Equals("DELIVERY_DAY"))
                                DELIVERY_DAY = dbNodes[c].InnerText;//预排日期
                            else if (dbNodes[c].Name.Equals("DELIVERY_ALL_TIME"))
                                DELIVERY_ALL_TIME = dbNodes[c].InnerText;//预排时间
                            else if (dbNodes[c].Name.Equals("IS_FREE"))
                                IS_FREE = dbNodes[c].InnerText; //是否免费
                            else if (dbNodes[c].Name.Equals("DEVELOPMENT_UNIT"))
                                DEVELOPMENT_UNIT = dbNodes[c].InnerText; //开发部门
                        }


                        string sql = string.Format(@"SELECT * FROM MES_SAMPLE_LOGO_LIST WHERE SAMPLE_NO='{0}' AND SAMPLE_SEQ='{1}' AND PROCEDURE_NO='{2}' and process_no='{3}' and part_no = '{4}' AND MATERIAL_NO='{5}' AND SIZE_NO='{6}' ", SAMPLE_NO, SAMPLE_SEQ, PROCEDURE_NO, PROCESS_NO, PART_NO, MATERIAL_NO, SIZE_NO);

                        OracleCommand cmd = new OracleCommand(sql, conMES);
                        cmd.CommandType = CommandType.Text;
                        //  cmd.Parameters.Clear();



                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (dtcheck.Rows.Count > 0)
                        {
                            /*sql = string.Format(@"UPDATE  MES_Sample_logo_list set PURCHASE_NO=:PURCHASE_NO,PURCHASE_SEQ=:PURCHASE_SEQ,STATUS=:STATUS,ORG_ID=:ORG_ID 
                                  ,ART_NO=:ART_NO,PURPOSE=:PURPOSE,STAGE=:STAGE,SEASON=:SEASON,TYPE_LEADER=:TYPE_LEADER,SAMPLE_LEADER=:SAMPLE_LEADER,VER=:VER,PROCESS_NAME=:PROCESS_NAME,
                                   PROCESS_UNIT=:PROCESS_UNIT,PROCESS_LONG_DESC=:PROCESS_LONG_DESC,CONTROL_CODE=:CONTROL_CODE,QUANTITY=:QUANTITY,QUANTITY_L=:QUANTITY_L,QUANTITY_R=:QUANTITY_R,WORK_CENTER_CODE=:WORK_CENTER_CODE,SUPPLIERS_CODE=:SUPPLIERS_CODE
                                  ,PURCHASE_RECORD=:PURCHASE_RECORD,SORT_STRING=:SORT_STRING,DELIVERY_DAY=to_date(:DELIVERY_DAY,'yyyy-mm-dd'),DELIVERY_ALL_TIME=to_date(:DELIVERY_ALL_TIME,'hh24miss'),IS_FREE=:IS_FREE,SAP_SYNC_DATE=sysdate,DEVELOPMENT_UNIT=:DEVELOPMENT_UNIT 
                                   where sample_no=:SAMPLE_NO and SAMPLE_SEQ=:SAMPLE_SEQ and PROCEDURE_NO=:PROCEDURE_NO and process_no=:PROCESS_NO and part_no=:PART_NO and MATERIAL_NO=:MATERIAL_NO and SIZE_NO =:SIZE_NO");
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.Parameters.Clear();
                            cmd.Parameters.Add(new OracleParameter("PURCHASE_NO", PURCHASE_NO));
                            cmd.Parameters.Add(new OracleParameter("PURCHASE_SEQ", PURCHASE_SEQ));
                            cmd.Parameters.Add(new OracleParameter("STATUS", STATUS));
                            cmd.Parameters.Add(new OracleParameter("ORG_ID", ORG_ID));
                            cmd.Parameters.Add(new OracleParameter("SAMPLE_NO", SAMPLE_NO));
                            cmd.Parameters.Add(new OracleParameter("SAMPLE_SEQ", SAMPLE_SEQ));
                            cmd.Parameters.Add(new OracleParameter("ART_NO", ART_NO));
                            cmd.Parameters.Add(new OracleParameter("PURPOSE", PURPOSE));
                            cmd.Parameters.Add(new OracleParameter("STAGE", STAGE));
                            cmd.Parameters.Add(new OracleParameter("SEASON", SEASON));
                            cmd.Parameters.Add(new OracleParameter("TYPE_LEADER", TYPE_LEADER));
                            cmd.Parameters.Add(new OracleParameter("SAMPLE_LEADER", SAMPLE_LEADER));
                            cmd.Parameters.Add(new OracleParameter("VER", VER));
                            cmd.Parameters.Add(new OracleParameter("PROCEDURE_NO", PROCEDURE_NO));
                            cmd.Parameters.Add(new OracleParameter("PROCESS_NO", PROCESS_NO));
                            cmd.Parameters.Add(new OracleParameter("PROCESS_NAME", PROCESS_NAME));
                            cmd.Parameters.Add(new OracleParameter("PROCESS_UNIT", PROCESS_UNIT));
                            cmd.Parameters.Add(new OracleParameter("PROCESS_LONG_DESC", PROCESS_LONG_DESC));
                            cmd.Parameters.Add(new OracleParameter("CONTROL_CODE", CONTROL_CODE));
                            cmd.Parameters.Add(new OracleParameter("PART_NO", PART_NO));
                            cmd.Parameters.Add(new OracleParameter("MATERIAL_NO", MATERIAL_NO));
                            cmd.Parameters.Add(new OracleParameter("SIZE_NO", SIZE_NO));
                            cmd.Parameters.Add(new OracleParameter("QUANTITY", QUANTITY));
                            cmd.Parameters.Add(new OracleParameter("QUANTITY_L", QUANTITY_L));
                            cmd.Parameters.Add(new OracleParameter("QUANTITY_R", QUANTITY_R));
                            cmd.Parameters.Add(new OracleParameter("WORK_CENTER_CODE", WORK_CENTER_CODE));
                            cmd.Parameters.Add(new OracleParameter("SUPPLIERS_CODE", SUPPLIERS_CODE));
                            cmd.Parameters.Add(new OracleParameter("PURCHASE_RECORD", PURCHASE_RECORD));
                            cmd.Parameters.Add(new OracleParameter("SORT_STRING", SORT_STRING));
                            cmd.Parameters.Add(new OracleParameter("REMARK", REMARK));
                            cmd.Parameters.Add(new OracleParameter("DELIVERY_DAY", DELIVERY_DAY));
                            cmd.Parameters.Add(new OracleParameter("DELIVERY_ALL_TIME", DELIVERY_ALL_TIME));
                            cmd.Parameters.Add(new OracleParameter("IS_FREE", IS_FREE));
                            cmd.Parameters.Add(new OracleParameter("DEVELOPMENT_UNIT", DEVELOPMENT_UNIT));
                            cmd.ExecuteNonQuery();
                            updatecount++;*/
                            //Update to WMS
                            sql = "UPDATE  MES_Sample_logo_list set PURCHASE_NO='" + PURCHASE_NO + "',PURCHASE_SEQ='" + PURCHASE_SEQ + "',STATUS='" + STATUS + "',ORG_ID='" + ORG_ID +
                                  "',ART_NO='" + ART_NO + "',PURPOSE='" + PURPOSE + "',STAGE='" + STAGE + "',SEASON='" + SEASON + "',TYPE_LEADER='" + TYPE_LEADER + "'," +
                                  "SAMPLE_LEADER='" + SAMPLE_LEADER + "',VER='" + VER + "',PROCEDURE_NO = '" + PROCEDURE_NO + "',PROCESS_NAME='" + PROCESS_NAME + "',PROCESS_UNIT='" + PROCESS_UNIT +
                                  "',PROCESS_LONG_DESC='" + PROCESS_LONG_DESC + "',CONTROL_CODE='" + CONTROL_CODE + "',MATERIAL_NO='" + MATERIAL_NO +
                                  "',QUANTITY='" + QUANTITY + "',QUANTITY_L='" + QUANTITY_L + "',QUANTITY_R='" + QUANTITY_R + "',WORK_CENTER_CODE='" + WORK_CENTER_CODE + "',SUPPLIERS_CODE='" + SUPPLIERS_CODE +
                                  "',PURCHASE_RECORD='" + PURCHASE_RECORD + "',SORT_STRING='" + SORT_STRING + "',DELIVERY_DAY=to_date('" + DELIVERY_DAY + "','yyyymmdd'),DELIVERY_ALL_TIME=to_date('" + DELIVERY_ALL_TIME + "','hh24miss')" + ",IS_FREE='" + IS_FREE + "',SAP_SYNC_DATE=sysdate,DEVELOPMENT_UNIT='" + DEVELOPMENT_UNIT + "',SAMPLE_SEQ = '" + SAMPLE_SEQ + "'";
                            sql += string.Format(@" where sample_no='{0}' and SAMPLE_SEQ='{1}' and PROCEDURE_NO='{2}' and process_no='{3}' and part_no='{4}' and MATERIAL_NO='{5}' and size_no='{6}'", SAMPLE_NO, SAMPLE_SEQ, PROCEDURE_NO, PROCESS_NO, PART_NO, MATERIAL_NO, SIZE_NO);
                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            sql = "INSERT INTO MES_Sample_logo_list(PURCHASE_NO,PURCHASE_SEQ,STATUS,ORG_ID,SAMPLE_NO,SAMPLE_SEQ,ART_NO,PURPOSE,STAGE,SEASON,TYPE_LEADER,SAMPLE_LEADER," +
                                 "VER,PROCEDURE_NO,PROCESS_NO,PROCESS_NAME,PROCESS_UNIT,PROCESS_LONG_DESC,CONTROL_CODE,PART_NO,MATERIAL_NO,SIZE_NO,QUANTITY,QUANTITY_L," +
                                 "QUANTITY_R,WORK_CENTER_CODE,SUPPLIERS_CODE,PURCHASE_RECORD,SORT_STRING,REMARK,DELIVERY_DAY,DELIVERY_ALL_TIME,IS_FREE,SAP_SYNC_DATE,DEVELOPMENT_UNIT) " +
                           "VALUES (:PURCHASE_NO,:PURCHASE_SEQ,:STATUS,:ORG_ID,:SAMPLE_NO,:SAMPLE_SEQ,:ART_NO,:PURPOSE,:STAGE,:SEASON,:TYPE_LEADER,:SAMPLE_LEADER," +
                                 ":VER,:PROCEDURE_NO,:PROCESS_NO,:PROCESS_NAME,:PROCESS_UNIT,:PROCESS_LONG_DESC,:CONTROL_CODE,:PART_NO,:MATERIAL_NO,:SIZE_NO,:QUANTITY,:QUANTITY_L," +
                                 ":QUANTITY_R,:WORK_CENTER_CODE,:SUPPLIERS_CODE,:PURCHASE_RECORD,:SORT_STRING,:REMARK,to_date(:DELIVERY_DAY,'yyyy-mm-dd'),to_date(:DELIVERY_ALL_TIME,'HH24MISS'),:IS_FREE,sysdate,:DEVELOPMENT_UNIT)"; // C#

                            cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.Parameters.Clear();
                            cmd.Parameters.Add(new OracleParameter("PURCHASE_NO", PURCHASE_NO));
                            cmd.Parameters.Add(new OracleParameter("PURCHASE_SEQ", PURCHASE_SEQ));
                            cmd.Parameters.Add(new OracleParameter("STATUS", STATUS));
                            cmd.Parameters.Add(new OracleParameter("ORG_ID", ORG_ID));
                            cmd.Parameters.Add(new OracleParameter("SAMPLE_NO", SAMPLE_NO));
                            cmd.Parameters.Add(new OracleParameter("SAMPLE_SEQ", SAMPLE_SEQ));
                            cmd.Parameters.Add(new OracleParameter("ART_NO", ART_NO));
                            cmd.Parameters.Add(new OracleParameter("PURPOSE", PURPOSE));
                            cmd.Parameters.Add(new OracleParameter("STAGE", STAGE));
                            cmd.Parameters.Add(new OracleParameter("SEASON", SEASON));
                            cmd.Parameters.Add(new OracleParameter("TYPE_LEADER", TYPE_LEADER));
                            cmd.Parameters.Add(new OracleParameter("SAMPLE_LEADER", SAMPLE_LEADER));
                            cmd.Parameters.Add(new OracleParameter("VER", VER));
                            cmd.Parameters.Add(new OracleParameter("PROCEDURE_NO", PROCEDURE_NO));
                            cmd.Parameters.Add(new OracleParameter("PROCESS_NO", PROCESS_NO));
                            cmd.Parameters.Add(new OracleParameter("PROCESS_NAME", PROCESS_NAME));
                            cmd.Parameters.Add(new OracleParameter("PROCESS_UNIT", PROCESS_UNIT));
                            cmd.Parameters.Add(new OracleParameter("PROCESS_LONG_DESC", PROCESS_LONG_DESC));
                            cmd.Parameters.Add(new OracleParameter("CONTROL_CODE", CONTROL_CODE));
                            cmd.Parameters.Add(new OracleParameter("PART_NO", PART_NO));
                            cmd.Parameters.Add(new OracleParameter("MATERIAL_NO", MATERIAL_NO));
                            cmd.Parameters.Add(new OracleParameter("SIZE_NO", SIZE_NO));
                            cmd.Parameters.Add(new OracleParameter("QUANTITY", QUANTITY));
                            cmd.Parameters.Add(new OracleParameter("QUANTITY_L", QUANTITY_L));
                            cmd.Parameters.Add(new OracleParameter("QUANTITY_R", QUANTITY_R));
                            cmd.Parameters.Add(new OracleParameter("WORK_CENTER_CODE", WORK_CENTER_CODE));
                            cmd.Parameters.Add(new OracleParameter("SUPPLIERS_CODE", SUPPLIERS_CODE));
                            cmd.Parameters.Add(new OracleParameter("PURCHASE_RECORD", PURCHASE_RECORD));
                            cmd.Parameters.Add(new OracleParameter("SORT_STRING", SORT_STRING));
                            cmd.Parameters.Add(new OracleParameter("REMARK", REMARK));
                            cmd.Parameters.Add(new OracleParameter("DELIVERY_DAY", DELIVERY_DAY));
                            cmd.Parameters.Add(new OracleParameter("DELIVERY_ALL_TIME", DELIVERY_ALL_TIME));
                            cmd.Parameters.Add(new OracleParameter("IS_FREE", IS_FREE));
                            cmd.Parameters.Add(new OracleParameter("DEVELOPMENT_UNIT", DEVELOPMENT_UNIT));
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }
                    }

                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true) 
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES102_MDMPutInfoData(Cls_Data_Return objInp)
    {
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            int insertcount = 0;
            int updatecount = 0;
            mesEnvConfig.LoadXml(objInp.InputXml);
            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                //-------------
                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        //string ID = Guid.NewGuid().ToString();
                        string IS_VALID = null;//是否启用
                        string CREATE_USER = null;//创建者
                        string CREATE_TIME = null;//创建时间
                        string MODIFY_USER = null;//修改者
                        string MODIFY_TIME = null;//修改时间
                        string VOUCHER_NO = null;//凭证单号
                        string PLANT_NO = null;//工厂编号
                        string PLANT_NAME = null;//工厂描述
                        string STORE_ADDRESS = null;//存储地点
                        string STORE_CONTENT = null;//存储地点描述
                        string MATERIAL_NO = null;//物料编号
                        string MATERIAL_CONTENT = null;//物料描述
                        string MATERIAL_UNIT = null;//基本计量单位
                        string MATERIAL_STOCK = null;//非限制使用库存
                        string MATERIAL_MONEY = null;//库存金额
                        string MATERIAL_GROUP = null;//物料组
                        string MATERIAL_FIRM = null;//制造厂商
                        string WAREHOUSE_CODE = null;//仓库代码
                        string MATERIAL_STATE = null;//摸具状态
                        string MATERIAL_MAKE_TIEM = null;//制造日期

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("IS_VALID"))
                                IS_VALID = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATE_USER"))
                                CREATE_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("CREATE_TIME"))
                                CREATE_TIME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MODIFY_USER"))
                                MODIFY_USER = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MODIFY_TIME"))
                                MODIFY_TIME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VOUCHER_NO"))
                                VOUCHER_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PLANT_NO"))
                                PLANT_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("PLANT_NAME"))
                                PLANT_NAME = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STORE_ADDRESS"))
                                STORE_ADDRESS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("STORE_CONTENT"))
                                STORE_CONTENT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_NO"))
                                MATERIAL_NO = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_CONTENT"))
                                MATERIAL_CONTENT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_UNIT"))
                                MATERIAL_UNIT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_STOCK"))
                                MATERIAL_STOCK = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_MONEY"))
                                MATERIAL_MONEY = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_GROUP"))
                                MATERIAL_GROUP = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_FIRM"))
                                MATERIAL_FIRM = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("WAREHOUSE_CODE"))
                                WAREHOUSE_CODE = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_MAKE_TIEM"))
                                MATERIAL_MAKE_TIEM = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATERIAL_STATE"))
                                MATERIAL_STATE = dbNodes[c].InnerText;
                        }


                        //根据料号查是否存在，存在更新，不存在则直接添加
                        //string sqlbymaterial = $@"SELECT * FROM MDM_DATA_BASICS WHERE MATERIAL_NO='{MATERIAL_NO}'";
                        string sqlbymaterial = $@"SELECT * FROM MDM_DATA_BASICS WHERE MATERIAL_NO='{MATERIAL_NO}' or MATERIAL_NO like '{MATERIAL_NO + "-"}%'";

                        OracleCommand cmd = new OracleCommand(sqlbymaterial, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);
                        int num = int.Parse(MATERIAL_STOCK);
                        if (dtcheck.Rows.Count > 0)
                        {
                            string sqlinsertback = $@"INSERT INTO MDM_DATA_BASICS_backups 
SELECT a.*,sysdate FROM MDM_DATA_BASICS  a WHERE a.material_no='{MATERIAL_NO}' or MATERIAL_NO like '{MATERIAL_NO + "-"}%'";
                            OracleCommand cmd3 = new OracleCommand(sqlinsertback, conMES);
                            cmd3.CommandType = CommandType.Text;
                            cmd3.ExecuteNonQuery();

                            for (int i = 0; i < dtcheck.Rows.Count; i++)
                            {
                                string sqlupdate = $@"update MDM_DATA_BASICS set is_valid='{IS_VALID}',CREATE_USER='{CREATE_USER}',CREATE_TIME=to_date('{CREATE_TIME}','yyyy/MM/dd'),MODIFY_USER='{MODIFY_USER}',MODIFY_TIME=to_date('{MODIFY_TIME}','yyyy/MM/dd'),VOUCHER_NO='{VOUCHER_NO}',PLANT_NO='{PLANT_NO}',PLANT_NAME='{PLANT_NAME}',STORE_ADDRESS='{STORE_ADDRESS}',STORE_CONTENT='{STORE_CONTENT}',MATERIAL_CONTENT='{MATERIAL_CONTENT}',MATERIAL_UNIT='{MATERIAL_UNIT}',MATERIAL_STOCK='{MATERIAL_STOCK}',MATERIAL_MONEY='{MATERIAL_MONEY}',MATERIAL_GROUP='{MATERIAL_GROUP}',MATERIAL_FIRM='{MATERIAL_FIRM}',WAREHOUSE_CODE='{WAREHOUSE_CODE}',MATERIAL_STATE='{MATERIAL_STATE}',MATERIAL_MAKE_TIME=to_date('{MATERIAL_MAKE_TIEM}','yyyy/MM/dd')
 where MATERIAL_NO='{dtcheck.Rows[i]["MATERIAL_NO"].ToString()}'";
                                OracleCommand cmd2 = new OracleCommand(sqlupdate, conMES);
                                cmd2.CommandType = CommandType.Text;
                                int count = cmd2.ExecuteNonQuery();
                                if (count > 0)
                                {
                                    updatecount++;
                                }
                            }

                        }
                        else
                        {
                            if (num > 1)
                            {

                                for (int i = 0; i < num; i++)
                                {
                                    string itemNo = MATERIAL_NO + "-" + i + 1;

                                    string sqlinsert = $@"INSERT INTO  MDM_DATA_BASICS(ID,IS_VALID,CREATE_USER,CREATE_TIME,MODIFY_USER,MODIFY_TIME,VOUCHER_NO,PLANT_NO,PLANT_NAME,STORE_ADDRESS,STORE_CONTENT,MATERIAL_NO,MATERIAL_CONTENT,MATERIAL_UNIT,MATERIAL_STOCK,MATERIAL_MONEY,MATERIAL_GROUP,MATERIAL_FIRM,WAREHOUSE_CODE,MATERIAL_STATE,MATERIAL_MAKE_TIME) VALUES('{Guid.NewGuid().ToString()}','{IS_VALID}','{CREATE_USER}',to_date('{CREATE_TIME}','yyyy/MM/dd'),'{MODIFY_USER}',to_date('{MODIFY_TIME}','yyyy/MM/dd'),'{VOUCHER_NO}','{PLANT_NO}','{PLANT_NAME}','{STORE_ADDRESS}','{STORE_CONTENT}','{itemNo}','{MATERIAL_CONTENT}','{MATERIAL_UNIT}','{MATERIAL_STOCK}','{MATERIAL_MONEY}','{MATERIAL_GROUP}','{MATERIAL_FIRM}','{WAREHOUSE_CODE}','{MATERIAL_STATE}',to_date('{MATERIAL_MAKE_TIEM}','yyyy/MM/dd'))";

                                    OracleCommand cmd1 = new OracleCommand(sqlinsert, conMES);
                                    cmd1.CommandType = CommandType.Text;
                                    int count = cmd1.ExecuteNonQuery();
                                    if (count > 0)
                                    {
                                        insertcount++;
                                    }
                                }
                            }
                            else
                            {
                                string sqlinsert = $@"INSERT INTO  MDM_DATA_BASICS(ID,IS_VALID,CREATE_USER,CREATE_TIME,MODIFY_USER,MODIFY_TIME,VOUCHER_NO,PLANT_NO,PLANT_NAME,STORE_ADDRESS,STORE_CONTENT,MATERIAL_NO,MATERIAL_CONTENT,MATERIAL_UNIT,MATERIAL_STOCK,MATERIAL_MONEY,MATERIAL_GROUP,MATERIAL_FIRM,WAREHOUSE_CODE,MATERIAL_STATE,MATERIAL_MAKE_TIME) VALUES('{Guid.NewGuid().ToString()}','{IS_VALID}','{CREATE_USER}',to_date('{CREATE_TIME}','yyyy/MM/dd'),'{MODIFY_USER}',to_date('{MODIFY_TIME}','yyyy/MM/dd'),'{VOUCHER_NO}','{PLANT_NO}','{PLANT_NAME}','{STORE_ADDRESS}','{STORE_CONTENT}','{MATERIAL_NO}','{MATERIAL_CONTENT}','{MATERIAL_UNIT}','{MATERIAL_STOCK}','{MATERIAL_MONEY}','{MATERIAL_GROUP}','{MATERIAL_FIRM}','{WAREHOUSE_CODE}','{MATERIAL_STATE}',to_date('{MATERIAL_MAKE_TIEM}','yyyy/MM/dd'))";

                                OracleCommand cmd1 = new OracleCommand(sqlinsert, conMES);
                                cmd1.CommandType = CommandType.Text;
                                int count = cmd1.ExecuteNonQuery();
                                if (count > 0)
                                {
                                    insertcount++;
                                }
                            }

                        }
                    }

                }
                //----------------
                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records，Updated (" + updatecount + ") Records";
                retob.Status = "Success";
                return retob;
            }
            else
            {
                retob.Status = "Fail";
                retob.Message = "No Data Exists";
                return retob;
            }
        }
        catch (Exception ex)
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            conMES.Close();
            conMES.Dispose();
        }
    }


    [WebMethod]
    public Cls_Data_Return SyncMES110_DepartmentStructure(Cls_Data_Return objInp)
    {
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {

            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            int insertcount = 0;
            int updatecount = 0;
            mesEnvConfig.LoadXml(objInp.InputXml);
            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                //-------------
                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string WERKS = null;//工厂
                        string NAME1 = null;//工厂描述
                        string ZGCFZR = null;//工厂负责人
                        string ZCQ = null;//厂区
                        string ZCQMS = null;//厂区描述
                        string ZCQFZR = null;//厂区负责人
                        string ZBM = null;//部门名称
                        string ZBMMS = null;//部门代号
                        string ZBMFZR = null;//上级部门负责人
                        string ARBPL = null;//工作中心
                        string KTEXT = null;//工作中心名称
                        string ZBZFZR = null;//工作中心负责人
                        string ZGSLC = null;//楼层
                        string ZSCBJ = null;//删除标记

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("WERKS"))
                                WERKS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("NAME1"))
                                NAME1 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZGCFZR"))
                                ZGCFZR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCQ"))
                                ZCQ = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCQMS"))
                                ZCQMS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZCQFZR"))
                                ZCQFZR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZBM"))
                                ZBM = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZBMMS"))
                                ZBMMS = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZBMFZR"))
                                ZBMFZR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ARBPL"))
                                ARBPL = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KTEXT"))
                                KTEXT = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZBZFZR"))
                                ZBZFZR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZGSLC"))
                                ZGSLC = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZSCBJ"))
                                ZSCBJ = dbNodes[c].InnerText;
                        }


                        //查询主键是否存在
                        string sqlbymaterial = $@"select*from T_MES_DEPARTMENT_STRUCTURE where ORG_ID='{WERKS}' and GROUP_NO='{ARBPL}'";

                        OracleCommand cmd = new OracleCommand(sqlbymaterial, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);
                        if (dtcheck.Rows.Count > 0)
                        {
                            string sqlupdateback = $@"update T_MES_DEPARTMENT_STRUCTURE set  ORG_NAME='{NAME1}',ORG_OWNER='{ZGCFZR}',PLANT_ID='{ZCQ}',PLANT_NAME='{ZCQMS}',PLANT_OWNER='{ZCQFZR}',DEPT_NO='{ZBM}',DEPT_NAME='{ZBMMS}',DEPT_OWNER='{ZBMFZR}',GROUP_NAME='{KTEXT}',GROUP_OWNER='{ZBZFZR}',FLOOR='{ZGSLC}',IS_DELETE='{ZSCBJ}',SAP_SYS_TIME=sysdate where ORG_ID='{WERKS}' and GROUP_NO='{ARBPL}'";
                            OracleCommand cmd3 = new OracleCommand(sqlupdateback, conMES);
                            cmd3.CommandType = CommandType.Text;
                            if (cmd3.ExecuteNonQuery() > 0)
                            {
                                updatecount++;
                            }
                        }
                        else
                        {
                            string sqlinsertback = $@"insert into T_MES_DEPARTMENT_STRUCTURE(org_id,Org_Name,Org_Owner,Plant_Id,Plant_Name,Plant_Owner,Dept_No,dept_name,Dept_Owner,Group_No,Group_Name,group_owner,floor,is_delete,Sap_Sys_Time,Department_Code)
                           Values('{WERKS}','{NAME1}','{ZGCFZR}','{ZCQ}','{ZCQMS}','{ZCQFZR}','{ZBM}','{ZBMMS}','{ZBMFZR}','{ARBPL}','{KTEXT}','{ZBZFZR}','{ZGSLC}','{ZSCBJ}',sysdate,'{WERKS}{ARBPL}')";
                            OracleCommand cmd3 = new OracleCommand(sqlinsertback, conMES);
                            cmd3.CommandType = CommandType.Text;
                            if (cmd3.ExecuteNonQuery() > 0)
                            {
                                insertcount++;
                            }
                        }
                    }

                }
                //----------------
                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records，Updated (" + updatecount + ") Records";
                retob.Status = "Success";
                return retob;
            }
            else
            {
                retob.Status = "Fail";
                retob.Message = "No Data Exists";
                return retob;
            }
        }
        catch (Exception ex)
        {
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES111_T_MES_LINE_COMBINED(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        bool log_mode = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;
        try
        {
            //---------main3--------start--
            //UserCheck3(objInp);
            //---------main3--------end--
            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            string retstr = null;
            int insertcount = 0;
            int updatecount = 0;

            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
            //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?> <header> <row> <WERKS>_ffff_</WERKS> <ARBPL>_ffff_</ARBPL> <ZHXZH>_ffff_</ZHXZH> <ZHXZHMS>_ffff_</ZHXZHMS> <ZCQ>_ffff_</ZCQ> <ZJXRQ>_ffff_</ZJXRQ> <ZSCJHJSRQ>_ffff_</ZSCJHJSRQ> <ZJXRQZT>_ffff_</ZJXRQZT> <ZCJLJ>_ffff_</ZCJLJ> <ZDYCJZ>_ffff_</ZDYCJZ> <LAEDA>_ffff_</LAEDA> </row> </header>";
            //mesEnvConfig.LoadXml(myXML);
            mesEnvConfig.LoadXml(objInp.InputXml);
            string ori_text_once = objInp.InputXml;


            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {
                        string ORG_CODE = "";
                        string WORK_CENTER = "";
                        string LINE_CB = "";
                        string LINE_CB_DESC = "";
                        string FATY_ZONE = "";
                        string CONNECT_TIME = "";
                        string LAST_PLAN_DATE = "";
                        string CONNECT_STATUS = "";
                        string BY_NEEDLE_MACHINE = "";
                        string CUTTING_GROUP = "";
                        string LAST_CHANGE_DATE = "";
                        string CREATOR = "";
                        string CREATE_DATE = "";
                        string CREATE_TIME = "";
                        string DEPARTMENT_CODE = "";
                        string YYYY_MM = "";
                        string ORIGIN_XML = "";

                        for (int c = 0; c < dbNodes.Count; c++)
                        {

                            string dname = dbNodes[c].Name;
                            XmlNode dnode = dbNodes[c];
                            if (dname.Equals("WERKS"))
                                ORG_CODE = dnode.InnerText;
                            else if (dname.Equals("ARBPL"))
                                WORK_CENTER = dnode.InnerText;
                            else if (dname.Equals("ZHXZH"))
                                LINE_CB = dnode.InnerText;
                            else if (dname.Equals("ZHXZHMS"))
                                LINE_CB_DESC = dnode.InnerText;
                            else if (dname.Equals("ZCQ"))
                                FATY_ZONE = dnode.InnerText;
                            else if (dname.Equals("ZJXRQ"))
                                CONNECT_TIME = dnode.InnerText;
                            else if (dname.Equals("ZSCJHJSRQ"))
                                LAST_PLAN_DATE = dnode.InnerText;
                            else if (dname.Equals("ZJXRQZT"))
                                CONNECT_STATUS = dnode.InnerText;
                            else if (dname.Equals("ZCJLJ"))
                                BY_NEEDLE_MACHINE = dnode.InnerText;
                            else if (dname.Equals("ZDYCJZ"))
                                CUTTING_GROUP = dnode.InnerText;
                            else if (dname.Equals("LAEDA"))
                                LAST_CHANGE_DATE = dnode.InnerText;

                        }
                        YYYY_MM = DateTime.Now.ToString("yyyy") + DateTime.Now.ToString("MM");
                        DEPARTMENT_CODE = $"{ORG_CODE}{WORK_CENTER}";
                        CREATE_DATE = DateTime.Now.ToString("yyyy/MM/dd");
                        CREATE_TIME = DateTime.Now.ToString("HH:mm:ss");

                        string asdfas = $@"select * from T_MES_LINE_COMBINED where ORG_CODE = '{ORG_CODE}' and WORK_CENTER = '{WORK_CENTER}' and YYYY_MM = '{YYYY_MM}'";

                        OracleCommand cmd = new OracleCommand(asdfas, conMES);
                        cmd.CommandType = CommandType.Text;

                        OracleDataAdapter da = new OracleDataAdapter(cmd);

                        DataTable dtcheck = new DataTable();

                        da.Fill(dtcheck);


                        if (!string.IsNullOrEmpty(ori_text_once) && log_mode)
                        {
                            string insert_sql = $@"INSERT INTO T_MES_LINE_COMBINED_LOG
                                    (ORG_CODE, WORK_CENTER, YYYY_MM, ORIGIN_XML) 
                                    Values ('{ORG_CODE}','{WORK_CENTER}','{YYYY_MM}','{ori_text_once}')";
                            cmd = new OracleCommand(insert_sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                        }

                        if (dtcheck.Rows.Count > 0)
                        {
                            //Update to MES
                            string updatesql = $@"UPDATE  T_MES_LINE_COMBINED 
                                        set LINE_CB = '{LINE_CB}', 
                                        LINE_CB_DESC = '{LINE_CB_DESC}', 
                                        FATY_ZONE = '{FATY_ZONE}', 
                                        CONNECT_TIME = '{CONNECT_TIME}', 
                                        LAST_PLAN_DATE = '{LAST_PLAN_DATE}', 
                                        CONNECT_STATUS = '{CONNECT_STATUS}', 
                                        BY_NEEDLE_MACHINE = '{BY_NEEDLE_MACHINE}', 
                                        CUTTING_GROUP = '{CUTTING_GROUP}', 
                                        LAST_CHANGE_DATE = '{LAST_CHANGE_DATE}',  
                                        CREATE_DATE = '{CREATE_DATE}', 
                                        CREATE_TIME = '{CREATE_TIME}', 
                                        DEPARTMENT_CODE = '{DEPARTMENT_CODE}' where 
                                        ORG_CODE = '{ORG_CODE}' and WORK_CENTER = '{WORK_CENTER}' and YYYY_MM = '{YYYY_MM}'
                                        ";//"UPDATE  T_MES_LINE_COMBINED set PART_NO='" + PART_NO + "', NAME_T='" + NAME_T + "', NAME_E='" + NAME_E + "', ROUT_NO='" + ROUT_NO + "', GRT_USER='" + GRT_USER + "', LAST_USER='" + LAST_USER + "', LAST_DATE=to_date( '" + LAST_DATE + "','yyyy-mm-dd'), INSERT_DATE=to_date( '" + INSERT_DATE + "','yyyy-mm-dd') where ORG_ID='" + ORG_ID + "' and PART_NO='" + PART_NO + "' ";
                            cmd = new OracleCommand(updatesql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            string insert_sql = $@"INSERT INTO T_MES_LINE_COMBINED 
                                    (ORG_CODE, WORK_CENTER, LINE_CB, LINE_CB_DESC, FATY_ZONE, CONNECT_TIME, LAST_PLAN_DATE, CONNECT_STATUS, BY_NEEDLE_MACHINE, CUTTING_GROUP, LAST_CHANGE_DATE, 
                                    CREATE_DATE, CREATE_TIME, DEPARTMENT_CODE, 
                                    YYYY_MM) 
                                    VALUES ('{ORG_CODE}','{WORK_CENTER}','{LINE_CB}','{LINE_CB_DESC}','{FATY_ZONE}','{CONNECT_TIME}','{LAST_PLAN_DATE}','{CONNECT_STATUS}','{BY_NEEDLE_MACHINE}','{CUTTING_GROUP}','{LAST_CHANGE_DATE}',
                                    '{CREATE_DATE}','{CREATE_TIME}','{DEPARTMENT_CODE}',
                                    '{YYYY_MM}')";
                            cmd = new OracleCommand(insert_sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;

                        }
                        ori_text_once = "";




                    }

                }
                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";
            }
            else
                retob.Message = "No Data Exists";
            retob.Status = "Success";
            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true)
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            conMES.Close();
            conMES.Dispose();
        }
    }

    [WebMethod]
    public Cls_Data_Return SyncMES120_SalesOrderReplace(Cls_Data_Return objInp)
    {
        //bool IsValidXML = false;
        string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
        OracleConnection conMES = new OracleConnection(constrerp);
        OracleTransaction objTrans = null;

        try
        {
            //---------main3--------start--
            //UserCheck3(objInp);
            //---------main3--------end--

            Cls_Data_Return retob = new Cls_Data_Return();
            XmlDocument mesEnvConfig = new XmlDocument();
            XmlNodeList dbNodes;
            int insertcount = 0;
            int updatecount = 0;
            int failcount = 0;
            string erromessage = "";
            //string myXML = " <soapenv_body><row><AUFNR>1100009172</AUFNR><VBELN>1000008644</VBELN><POSNR>11</POSNR><MATNR>GW06163</MATNR><ZVBELN>1000008638</ZVBELN><ZPOSNR>11</ZPOSNR><ZMENG>30.000 </ZMENG><ZLSDAT>2022-06-02</ZLSDAT><ZLSTIM>160843</ZLSTIM></row></soapenv_body>";
            mesEnvConfig.LoadXml(objInp.InputXml);
            //mesEnvConfig.LoadXml(myXML);
            XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
            if (parentNode.Count > 0)
            {
                //IsValidXML = true;
                conMES.Open();
                objTrans = conMES.BeginTransaction();

                for (int p = 0; p < parentNode.Count; p++)
                {
                    dbNodes = parentNode[p].ChildNodes;

                    if (dbNodes.Count > 0)
                    {



                        string VBELN = null;//Old order number
                        string POSNR = null; //Old order line item number
                        string MATNR = null;//Item number
                        string VBELN1 = null;//New order number
                        string POSNR1 = null;//New order line item number
                        string KWMENG = null;//Replacement quantity
                        string ZST = null;//delete mark

                        for (int c = 0; c < dbNodes.Count; c++)
                        {
                            if (dbNodes[c].Name.Equals("VBELN"))
                                VBELN = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("POSNR"))
                                POSNR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("MATNR"))
                                MATNR = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("VBELN1"))
                                VBELN1 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("POSNR1"))
                                POSNR1 = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("KWMENG"))
                                KWMENG = dbNodes[c].InnerText;
                            else if (dbNodes[c].Name.Equals("ZST"))
                                ZST = dbNodes[c].InnerText;
                        }



                        string sql1 = $@"SELECT * FROM T_BDM_SALES_REPLACE
                                     where SE_ID = '{VBELN1}' and SE_SEQ = '{POSNR1}' and SOURCE_SE_ID = '{VBELN}' and SOURCE_SE_SEQ = '{POSNR}'  and ITEM_NO = '{MATNR}'";

                        OracleCommand cmd1 = new OracleCommand(sql1, conMES);
                        cmd1.CommandType = CommandType.Text;

                        OracleDataAdapter da11 = new OracleDataAdapter(cmd1);

                        DataTable dtcheck1 = new DataTable();

                        da11.Fill(dtcheck1);
                        string sql = "";
                        if (dtcheck1.Rows.Count > 0)
                        {
                            //Update to MES
                            sql = $@"UPDATE T_BDM_SALES_REPLACE SET QTY={KWMENG},IS_DELETE='{ZST}',LAST_DATE=SYSDATE WHERE
                                SE_ID = '{VBELN1}' and SE_SEQ = '{POSNR1}' and SOURCE_SE_ID = '{VBELN}' and SOURCE_SE_SEQ = '{POSNR}'  and ITEM_NO = '{MATNR}'";
                            OracleCommand cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            updatecount++;
                        }
                        else
                        {
                            //Insert to MES
                            sql = $@"insert into T_BDM_SALES_REPLACE(SE_ID,SE_SEQ,SOURCE_SE_ID,SOURCE_SE_SEQ,ITEM_NO,QTY,IS_DELETE,INSERT_DATE) 
                                  values('{VBELN1}','{POSNR1}','{VBELN}','{POSNR}','{MATNR}',{KWMENG},'{ZST}',sysdate)";
                            OracleCommand cmd = new OracleCommand(sql, conMES);
                            cmd.CommandType = CommandType.Text;
                            cmd.ExecuteNonQuery();
                            insertcount++;
                        }
                        //Write to log table
                        string SQL_LOG = $@"insert into T_BDM_SALES_REPLACE_LOG(SE_ID,SE_SEQ,SOURCE_SE_ID,SOURCE_SE_SEQ,ITEM_NO,QTY,IS_DELETE,INSERT_DATE) 
                                  values('{VBELN1}','{POSNR1}','{VBELN}','{POSNR}','{MATNR}',{KWMENG},'{ZST}',sysdate)";
                        OracleCommand cmd_log = new OracleCommand(SQL_LOG, conMES);
                        cmd_log.CommandType = CommandType.Text;
                        cmd_log.ExecuteNonQuery();
                    }
                }

                objTrans.Commit();
                retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records.,Failed (" + failcount + ") Records..";
            }
            else
                retob.Message = "No Data Exists";

            retob.Status = "Success";

            return retob;

        }
        catch (Exception ex)
        {
            //if (IsValidXML == true)
            //    objTrans.Rollback();
            Cls_Data_Return retob = new Cls_Data_Return();
            retob.Status = "Fail";
            retob.Message = ex.Message;
            return retob;
        }
        finally
        {
            //if (IsValidXML == true)
            //objTrans.Dispose();

            conMES.Close();
            conMES.Dispose();
        }
    }





    /*-------------------------------------------------------------OA to MES----------------------------------------------------------------------------------*/


    //[WebMethod]
    //public Cls_Data_Return SAP_OA_AdvanceCharge(Cls_Data_Return objInp)
    //{
    //    string constrerp = "Data Source=(DESCRIPTION=" + "(ADDRESS_LIST=(ADDRESS=(PROTOCOL=TCP)(HOST=10.2.1.232)(PORT=1521)))" + "(CONNECT_DATA=(SERVICE_NAME = TOPPROD)));" + "User Id=efgptest2;Password=efgptest2;";
    //    //string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        conMES.Open();

    //        OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataSet dscheck = new DataSet("soapenv_body");
    //        DataTable dtcheck = new DataTable("row");

    //        da.Fill(dtcheck);

    //        dscheck.Tables.Add(dtcheck);
    //        if (dtcheck.Rows.Count <= 0)
    //        {
    //            retob.Message = "No Records Found";
    //        }
    //        else
    //        {
    //            retob.Message = dscheck.GetXml();
    //        }

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    //[WebMethod]
    //public Cls_Data_Return SAP_OA_AccountsPayable(Cls_Data_Return objInp)
    //{
    //    string constrerp = "Data Source=(DESCRIPTION=" + "(ADDRESS_LIST=(ADDRESS=(PROTOCOL=TCP)(HOST=10.2.1.232)(PORT=1521)))" + "(CONNECT_DATA=(SERVICE_NAME = TOPPROD)));" + "User Id=efgptest2;Password=efgptest2;";
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        conMES.Open();

    //        OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataSet dscheck = new DataSet("soapenv_body");
    //        DataTable dtcheck = new DataTable("row");

    //        da.Fill(dtcheck);

    //        dscheck.Tables.Add(dtcheck);
    //        if (dtcheck.Rows.Count <= 0)
    //        {
    //            retob.Message = "No Records Found";
    //        }
    //        else
    //        {
    //            retob.Message = dscheck.GetXml();
    //        }

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    //[WebMethod]
    //public Cls_Data_Return SAP_OA_TravelExpenses(Cls_Data_Return objInp)
    //{
    //    string constrerp = "Data Source=(DESCRIPTION=" + "(ADDRESS_LIST=(ADDRESS=(PROTOCOL=TCP)(HOST=10.2.1.232)(PORT=1521)))" + "(CONNECT_DATA=(SERVICE_NAME = TOPPROD)));" + "User Id=efgptest2;Password=efgptest2;";
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        conMES.Open();

    //        OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataSet dscheck = new DataSet("soapenv_body");
    //        DataTable dtcheck = new DataTable("row");

    //        da.Fill(dtcheck);

    //        dscheck.Tables.Add(dtcheck);
    //        if (dtcheck.Rows.Count <= 0)
    //        {
    //            retob.Message = "No Records Found";
    //        }
    //        else
    //        {
    //            retob.Message = dscheck.GetXml();
    //        }

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}


    //[WebMethod]
    //public Cls_Data_Return OA_SAP_AccountsPayable()
    //{
    //    string constrerp = "Data Source=(DESCRIPTION=" + "(ADDRESS_LIST=(ADDRESS=(PROTOCOL=TCP)(HOST=10.2.1.232)(PORT=1521)))" + "(CONNECT_DATA=(SERVICE_NAME = TOPPROD)));" + "User Id=efgptest2;Password=efgptest2;";
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        //conMES.Open();

    //        //OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        //cmd.CommandType = CommandType.Text;

    //        //OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        //DataSet dscheck = new DataSet("soapenv_body");
    //        //DataTable dtcheck = new DataTable("row");

    //        //da.Fill(dtcheck);

    //        //dscheck.Tables.Add(dtcheck);
    //        //if (dtcheck.Rows.Count <= 0)
    //        //{
    //        //    retob.Message = "No Records Found";
    //        //}
    //        //else
    //        //{
    //        //    retob.Message = dscheck.GetXml();
    //        //}

    //        string sql = "select a.BUKRS,a.BUTXT,a.LIFNR,a.WAERS,a.TEXT3,a.USNAM,a.CPUDT,a.WRBTR5,a.FISCYEARPER,a.PAYNO,a.Zstauts,a.BRNCH,a.BANKN,a.ZNETDT,a.extendby1,b.ITEM,b.EBELN,b.BRTWR,b.BELNR,b.BUZEI,b.WRBTR3,b.WRBTR7,b.SGTXT,b.TEXT1,b.extend1 from APEFD003 a,APEFD003_Grid34 b where rownum =1";

    //        OracleCommand cmd = new OracleCommand(sql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataTable dtcheck = new DataTable();

    //        da.Fill(dtcheck);


    //        string BUKRS = dtcheck.Rows[0]["BUKRS"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["BUKRS"].ToString().Trim();
    //        string BUTXT  = dtcheck.Rows[0]["BUTXT"].ToString().Trim() == "" ? "?" : dtcheck.Rows[0]["BUTXT"].ToString().Trim();
    //        string LIFNR  = dtcheck.Rows[0]["LIFNR"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["LIFNR"].ToString().Trim();
    //        string WAERS  = dtcheck.Rows[0]["WAERS"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["WAERS"].ToString().Trim();
    //        string TEXT3  = dtcheck.Rows[0]["TEXT3"].ToString().Trim() == "" ? "?" : dtcheck.Rows[0]["TEXT3"].ToString().Trim();
    //        string USNAM  = dtcheck.Rows[0]["USNAM"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["USNAM"].ToString().Trim();
    //        string CPUDT = dtcheck.Rows[0]["CPUDT"].ToString().Trim() == "" ? "?" : dtcheck.Rows[0]["CPUDT"].ToString().Trim();
    //        string WRBTR5 = dtcheck.Rows[0]["WRBTR5"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["WRBTR5"].ToString().Trim();
    //        string FISCYEARPER = dtcheck.Rows[0]["FISCYEARPER"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["FISCYEARPER"].ToString().Trim();
    //        string PAYNO = dtcheck.Rows[0]["PAYNO"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["PAYNO"].ToString().Trim();
    //        string ZSTAUTS = dtcheck.Rows[0]["ZSTAUTS"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["ZSTAUTS"].ToString().Trim();
    //        string BRNCH = dtcheck.Rows[0]["BRNCH"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["BRNCH"].ToString().Trim();
    //        string BANKN = dtcheck.Rows[0]["BANKN"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["BANKN"].ToString().Trim();
    //        string ZNETDT = dtcheck.Rows[0]["ZNETDT"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["ZNETDT"].ToString().Trim();
    //        string EXTENDBY1 = dtcheck.Rows[0]["EXTENDBY1"].ToString().Trim() == "" ? "?" : dtcheck.Rows[0]["EXTENDBY1"].ToString().Trim();

    //        string ITEM = dtcheck.Rows[0]["ITEM"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["ITEM"].ToString().Trim();
    //        string EBELN = dtcheck.Rows[0]["EBELN"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["EBELN"].ToString().Trim();
    //        string BRTWR = dtcheck.Rows[0]["BRTWR"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["BRTWR"].ToString().Trim();
    //        string BUZEI = dtcheck.Rows[0]["BUZEI"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["BUZEI"].ToString().Trim();
    //        string WRBTR3 = dtcheck.Rows[0]["WRBTR3"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["WRBTR3"].ToString().Trim();
    //        string WRBTR7 = dtcheck.Rows[0]["WRBTR7"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["WRBTR7"].ToString().Trim();
    //        string SGTXT = dtcheck.Rows[0]["SGTXT"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["SGTXT"].ToString().Trim();
    //        string TEXT1 = dtcheck.Rows[0]["TEXT1"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["TEXT1"].ToString().Trim();
    //        string EXTEND1 = dtcheck.Rows[0]["EXTEND1"].ToString().Trim() == ""  ? "?" : dtcheck.Rows[0]["EXTEND1"].ToString().Trim();

    //        XmlDocument doc = new XmlDocument();

    //        //(1) the xml declaration is recommended, but not mandatory
    //        XmlDeclaration xmlDeclaration = doc.CreateXmlDeclaration("1.0", "UTF-8", null);
    //        XmlElement root = doc.DocumentElement;
    //        doc.InsertBefore(xmlDeclaration, root);

    //        //(2) string.Empty makes cleaner code
    //        XmlElement I_REQUEST = doc.CreateElement(string.Empty, "I_REQUEST", string.Empty);
    //        doc.AppendChild(I_REQUEST);

    //        XmlElement Header = doc.CreateElement(string.Empty, "Header", string.Empty);
    //        I_REQUEST.AppendChild(Header);

    //        XmlElement h_BUKRS = doc.CreateElement(string.Empty, "BUKRS", string.Empty);
    //        XmlText v_BUKRS = doc.CreateTextNode(BUKRS);
    //        h_BUKRS.AppendChild(v_BUKRS);
    //        Header.AppendChild(h_BUKRS);

    //        XmlElement h_BUTXT = doc.CreateElement(string.Empty, "BUTXT", string.Empty);
    //        XmlText v_BUTXT = doc.CreateTextNode(BUTXT);
    //        h_BUTXT.AppendChild(v_BUTXT);
    //        Header.AppendChild(h_BUTXT);

    //        XmlElement h_LIFNR = doc.CreateElement(string.Empty, "LIFNR", string.Empty);
    //        XmlText v_LIFNR = doc.CreateTextNode(LIFNR);
    //        h_LIFNR.AppendChild(v_LIFNR);
    //        Header.AppendChild(h_LIFNR);

    //        XmlElement h_WAERS = doc.CreateElement(string.Empty, "WAERS", string.Empty);
    //        XmlText v_WAERS = doc.CreateTextNode(WAERS);
    //        h_WAERS.AppendChild(v_WAERS);
    //        Header.AppendChild(h_WAERS);

    //        XmlElement h_TEXT3 = doc.CreateElement(string.Empty, "TEXT3", string.Empty);
    //        XmlText v_TEXT3 = doc.CreateTextNode(TEXT3);
    //        h_TEXT3.AppendChild(v_TEXT3);
    //        Header.AppendChild(h_TEXT3);

    //        XmlElement h_USNAM = doc.CreateElement(string.Empty, "USNAM", string.Empty);
    //        XmlText v_USNAM = doc.CreateTextNode(USNAM);
    //        h_USNAM.AppendChild(v_USNAM);
    //        Header.AppendChild(h_USNAM);

    //        XmlElement h_CPUDT = doc.CreateElement(string.Empty, "CPUDT", string.Empty);
    //        XmlText v_CPUDT = doc.CreateTextNode(CPUDT);
    //        h_CPUDT.AppendChild(v_CPUDT);
    //        Header.AppendChild(h_CPUDT);

    //        XmlElement h_WRBTR5 = doc.CreateElement(string.Empty, "WRBTR5", string.Empty);
    //        XmlText v_WRBTR5 = doc.CreateTextNode(WRBTR5);
    //        h_WRBTR5.AppendChild(v_WRBTR5);
    //        Header.AppendChild(h_WRBTR5);

    //        XmlElement h_FISCYEARPER = doc.CreateElement(string.Empty, "FISCYEARPER", string.Empty);
    //        XmlText v_FISCYEARPER = doc.CreateTextNode(FISCYEARPER);
    //        h_FISCYEARPER.AppendChild(v_FISCYEARPER);
    //        Header.AppendChild(h_FISCYEARPER);

    //        XmlElement h_PAYNO = doc.CreateElement(string.Empty, "PAYNO", string.Empty);
    //        XmlText v_PAYNO = doc.CreateTextNode(PAYNO);
    //        h_PAYNO.AppendChild(v_PAYNO);
    //        Header.AppendChild(h_PAYNO);

    //        XmlElement h_ZSTAUTS = doc.CreateElement(string.Empty, "ZSTAUTS", string.Empty);
    //        XmlText v_ZSTAUTS = doc.CreateTextNode(ZSTAUTS);
    //        h_ZSTAUTS.AppendChild(v_ZSTAUTS);
    //        Header.AppendChild(h_ZSTAUTS);

    //        XmlElement h_BRNCH = doc.CreateElement(string.Empty, "BRNCH", string.Empty);
    //        XmlText v_BRNCH = doc.CreateTextNode(BRNCH);
    //        h_BRNCH.AppendChild(v_BRNCH);
    //        Header.AppendChild(h_BRNCH);

    //        XmlElement h_BANKN = doc.CreateElement(string.Empty, "BANKN", string.Empty);
    //        XmlText v_BANKN = doc.CreateTextNode(BANKN);
    //        h_BANKN.AppendChild(v_BANKN);
    //        Header.AppendChild(h_BANKN);            

    //        XmlElement h_ZNETDT = doc.CreateElement(string.Empty, "ZNETDT", string.Empty);
    //        XmlText v_ZNETDT = doc.CreateTextNode(ZNETDT);
    //        h_ZNETDT.AppendChild(v_ZNETDT);
    //        Header.AppendChild(h_ZNETDT);

    //        XmlElement h_EXTENDBY1 = doc.CreateElement(string.Empty, "EXTENDBY1", string.Empty);
    //        XmlText v_EXTENDBY1 = doc.CreateTextNode(EXTENDBY1);
    //        h_EXTENDBY1.AppendChild(v_EXTENDBY1);
    //        Header.AppendChild(h_EXTENDBY1);


    //        XmlElement Body = doc.CreateElement(string.Empty, "Body", string.Empty);
    //        I_REQUEST.AppendChild(Body);

    //        XmlElement ITEMS = doc.CreateElement(string.Empty, "ITEMS", string.Empty);
    //        Body.AppendChild(ITEMS);

    //        XmlElement b_ITEM = doc.CreateElement(string.Empty, "ITEM", string.Empty);
    //        XmlText v_ITEM = doc.CreateTextNode(ITEM);
    //        b_ITEM.AppendChild(v_ITEM);
    //        ITEMS.AppendChild(b_ITEM);

    //        XmlElement b_EBELN = doc.CreateElement(string.Empty, "EBELN", string.Empty);
    //        XmlText v_EBELN = doc.CreateTextNode(EBELN);
    //        b_EBELN.AppendChild(v_EBELN);
    //        ITEMS.AppendChild(b_EBELN);

    //        XmlElement b_BRTWR = doc.CreateElement(string.Empty, "BRTWR", string.Empty);
    //        XmlText v_BRTWR = doc.CreateTextNode(BRTWR);
    //        b_BRTWR.AppendChild(v_BRTWR);
    //        ITEMS.AppendChild(b_BRTWR);

    //        XmlElement b_BUZEI = doc.CreateElement(string.Empty, "BUZEI", string.Empty);
    //        XmlText v_BUZEI = doc.CreateTextNode(BUZEI);
    //        b_BUZEI.AppendChild(v_BUZEI);
    //        ITEMS.AppendChild(b_BUZEI);

    //        XmlElement b_WRBTR7 = doc.CreateElement(string.Empty, "WRBTR7", string.Empty);
    //        XmlText v_WRBTR7 = doc.CreateTextNode(WRBTR7);
    //        b_WRBTR7.AppendChild(v_WRBTR7);
    //        ITEMS.AppendChild(b_WRBTR7);

    //        XmlElement b_SGTXT = doc.CreateElement(string.Empty, "SGTXT", string.Empty);
    //        XmlText v_SGTXT = doc.CreateTextNode(SGTXT);
    //        b_SGTXT.AppendChild(v_SGTXT);
    //        ITEMS.AppendChild(b_SGTXT);

    //        XmlElement b_TEXT1 = doc.CreateElement(string.Empty, "TEXT1", string.Empty);
    //        XmlText v_TEXT1 = doc.CreateTextNode(TEXT1);
    //        b_TEXT1.AppendChild(v_TEXT1);
    //        ITEMS.AppendChild(b_TEXT1);

    //        XmlElement b_EXTEND1 = doc.CreateElement(string.Empty, "EXTEND1", string.Empty);
    //        XmlText v_EXTEND1 = doc.CreateTextNode(EXTEND1);
    //        b_EXTEND1.AppendChild(v_EXTEND1);
    //        ITEMS.AppendChild(b_EXTEND1);


    //        //doc.Save("D:\\testdocument.xml");

    //        retob.Status = "S";
    //        retob.Message = AsString(doc);

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "E";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //conMES.Close();
    //        //conMES.Dispose();
    //    }
    //}

    #endregion

    #region  Supporting Methods
    public string AsString(XmlDocument xmlDoc)
    {
        using (StringWriter sw = new StringWriter())
        {
            using (XmlTextWriter tx = new XmlTextWriter(sw))
            {
                xmlDoc.WriteTo(tx);
                string strXmlText = sw.ToString();
                return strXmlText;
            }
        }
    }
    #endregion

    //[WebMethod]
    //public Cls_Data_Return SyncMES045_ProcessOutsource(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = System.Configuration.ConfigurationManager.ConnectionStrings["OracleDBConnection"].ConnectionString;
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;
    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
    //        if (parentNode.Count > 0)
    //        {
    //            //IsValidXML = true;
    //            conMES.Open();
    //            objTrans = conMES.BeginTransaction();

    //            for (int p = 0; p < parentNode.Count; p++)
    //            {
    //                dbNodes = parentNode[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {
    //                    string ORG_ID = null;
    //                    string ORDER_NO = null;
    //                    string VEND_NO = null;
    //                    string ORD_DATE = null;
    //                    string ORDER_TYPE = null;
    //                    string CUR_NO = null;
    //                    string STATUS = "7";
    //                    string REMARK = null;
    //                    string MRP_CODE = null;
    //                    string INSERT_DATE = null;
    //                    string LAST_DATE = null;

    //                    string itORDER_NO = null;
    //                    decimal? ORDER_SEQ = null;
    //                    string STOC_NO = null;
    //                    string ITEM_NO = null;
    //                    string Description_ShortText = null;
    //                    string PR_UNIT = null;
    //                    decimal? ORD_QTY = null;
    //                    decimal? ALLOW_QTY = null;
    //                    decimal? RCPT_QTY = null;
    //                    decimal? RETURN_QTY = null;
    //                    string ORDER_LEVEL = null;
    //                    string PART_NO = null;
    //                    string PR_SIZE = null;
    //                    string PLAN_DATE = null;
    //                    string NOTE = null;
    //                    string GIVE_YN = null;
    //                    string IS_MTO = null;
    //                    string SALES_ORDER = null;
    //                    string WorkOrder_No = null;
    //                    string Procedure_No = null;

    //                    string poORDER_NO = null;
    //                    string poORDER_SEQ = null;
    //                    string PLAN_SEQ = null;
    //                    string poITEM_NO = null;
    //                    string ART_NO = null;
    //                    string poSALES_ORDER = null;
    //                    string poORD_QTY = null;


    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        if (dbNodes[c].Name.Equals("EKPO_WERKS"))
    //                            ORG_ID = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKKO_EBELN"))
    //                            ORDER_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKKO_LIFNR"))
    //                            VEND_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKKO_BEDAT"))
    //                            ORD_DATE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKKO_BSART"))
    //                            ORDER_TYPE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_PEINH"))
    //                            CUR_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKKO_SUBMI"))
    //                            MRP_CODE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKKO_AEDAT"))
    //                            INSERT_DATE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_AEDAT"))
    //                            LAST_DATE = dbNodes[c].InnerText;

    //                        else if (dbNodes[c].Name.Equals("EKPO_EBELN"))
    //                            itORDER_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_EBELP"))
    //                            ORDER_SEQ = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("EKPO_LGORT"))
    //                            STOC_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_MATNR"))
    //                            ITEM_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_TXZ01"))
    //                            Description_ShortText = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_LMEIN"))
    //                            PR_UNIT = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_MENGE"))
    //                            ORD_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("EKPO_ZDSHSL"))
    //                            ALLOW_QTY = Convert.ToDecimal(dbNodes[c].InnerText);
    //                        else if (dbNodes[c].Name.Equals("ZMARA_ZBW"))
    //                            PART_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("mara_ATTPY"))
    //                            PR_SIZE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKET_EINDT"))
    //                            PLAN_DATE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_ZWB"))
    //                            NOTE = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKPO_REPOS"))
    //                            GIVE_YN = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("EKKN_VBELN"))
    //                            SALES_ORDER = dbNodes[c].InnerText;

    //                        else if (dbNodes[c].Name.Equals("ZTEKET_EBELN"))
    //                            poORDER_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZTEKET_EBELP"))
    //                            poORDER_SEQ = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZTEKET_ETENR"))
    //                            PLAN_SEQ = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZTEKET_MATNR"))
    //                            poITEM_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZTEKET_ZMATNR"))
    //                            ART_NO = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZTEKET_VBELN"))
    //                            poSALES_ORDER = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("ZTEKET_MENGE"))
    //                            poORD_QTY = dbNodes[c].InnerText;

    //                    }


    //                    string sql = "select * from BDM_PURCHASE_ORDER_M where ORDER_NO='" + ORDER_NO + "' ";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);

    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to MES
    //                        sql = "UPDATE  BDM_PURCHASE_ORDER_M set ORG_ID='" + ORG_ID + "', ORDER_NO='" + ORDER_NO + "', ORD_DATE=to_date('" + ORD_DATE + "','yyyy-mm-dd'), ORDER_TYPE='" + ORDER_TYPE + "', CUR_NO='" + CUR_NO + "', STATUS='" + STATUS + "', REMARK='" + REMARK + "', MRP_CODE='" + MRP_CODE + "', INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd'), LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd') where ORDER_NO='" + ORDER_NO + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to MES
    //                        sql = "INSERT INTO BDM_PURCHASE_ORDER_M(ORG_ID, ORDER_NO,VEND_NO,ORD_DATE,ORDER_TYPE,CUR_NO,STATUS,REMARK,MRP_CODE,INSERT_DATE,LAST_DATE) " +
    //                        "VALUES ('" + ORG_ID + "', '" + ORDER_NO + "', '" + VEND_NO + "', to_date('" + ORD_DATE + "','yyyy-mm-dd'), '" + ORDER_TYPE + "', '" + CUR_NO + "', '" + STATUS + "', '" + REMARK + "', '" + MRP_CODE + "', to_date('" + INSERT_DATE + "','yyyy-mm-dd'), to_date('" + LAST_DATE + "','yyyy-mm-dd'))"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }


    //                    sql = "select * from BDM_PURCHASE_ORDER_ITEM where ORDER_NO='" + itORDER_NO + "' and ORDER_SEQ='" + ORDER_SEQ + "' ";
    //                    cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    da = new OracleDataAdapter(cmd);

    //                    dtcheck = new DataTable();

    //                    da.Fill(dtcheck);

    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to MES
    //                        sql = "UPDATE  BDM_PURCHASE_ORDER_ITEM set ORDER_NO='" + itORDER_NO + "',ORDER_SEQ='" + ORDER_SEQ + "',ORG_ID='" + ORG_ID + "',STOC_NO='" + STOC_NO + "',ITEM_NO='" + ITEM_NO + "',Description_ShortText='" + Description_ShortText + "',PR_UNIT='" + PR_UNIT + "',ORD_QTY='" + ORD_QTY + "',ALLOW_QTY='" + ALLOW_QTY + "',RCPT_QTY='" + RCPT_QTY + "',RETURN_QTY='" + RETURN_QTY + "',ORDER_LEVEL='" + ORDER_LEVEL + "',PART_NO='" + PART_NO + "',PR_SIZE='" + PR_SIZE + "',PLAN_DATE=to_date('" + PLAN_DATE + "','yyyy-mm-dd'),STATUS='" + STATUS + "',NOTE='" + NOTE + "',GIVE_YN='" + GIVE_YN + "',INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd'),LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd'),IS_MTO='" + IS_MTO + "',SALES_ORDER='" + SALES_ORDER + "',WorkOrder_No='" + WorkOrder_No + "',Procedure_No='" + Procedure_No + "' where ORDER_NO='" + itORDER_NO + "' and ORDER_SEQ='" + ORDER_SEQ + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to MES
    //                        sql = "INSERT INTO BDM_PURCHASE_ORDER_ITEM(ORDER_NO, ORDER_SEQ,ORG_ID,STOC_NO,ITEM_NO,Description_ShortText,PR_UNIT,ORD_QTY,ALLOW_QTY,RCPT_QTY,RETURN_QTY,ORDER_LEVEL,PART_NO,PR_SIZE,PLAN_DATE,STATUS,NOTE,GIVE_YN,INSERT_DATE,LAST_DATE,IS_MTO,SALES_ORDER,WorkOrder_No,PROCEDURE_NO) " +
    //                        "VALUES ('" + itORDER_NO + "', '" + ORDER_SEQ + "', '" + ORG_ID + "', '" + STOC_NO + "', '" + ITEM_NO + "', '" + Description_ShortText + "', '" + PR_UNIT + "','" + ORD_QTY + "','" + ALLOW_QTY + "','" + RCPT_QTY + "','" + RETURN_QTY + "','" + ORDER_LEVEL + "','" + PART_NO + "','" + PR_SIZE + "',to_date('" + PLAN_DATE + "','yyyy-mm-dd'),'" + STATUS + "','" + NOTE + "','" + GIVE_YN + "',to_date('" + INSERT_DATE + "','yyyy-mm-dd'),to_date('" + LAST_DATE + "','yyyy-mm-dd'),'" + IS_MTO + "','" + SALES_ORDER + "','" + WorkOrder_No + "', '" + Procedure_No + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }

    //                    sql = "select * from BDM_PURCHASE_ORDER_D where ORDER_NO='" + poORDER_NO + "' and ORDER_SEQ='" + poORDER_SEQ + "' and PLAN_SEQ='" + PLAN_SEQ + "' ";
    //                    cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    da = new OracleDataAdapter(cmd);

    //                    dtcheck = new DataTable();

    //                    da.Fill(dtcheck);

    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to MES
    //                        sql = "UPDATE  BDM_PURCHASE_ORDER_D set ORDER_NO='" + poORDER_NO + "',ORDER_SEQ='" + poORDER_SEQ + "',PLAN_SEQ='" + PLAN_SEQ + "',ITEM_NO='" + poITEM_NO + "',ART_NO='" + ART_NO + "',SALES_ORDER='" + poSALES_ORDER + "',ORD_QTY='" + poORD_QTY + "',INSERT_DATE=to_date('" + INSERT_DATE + "','yyyy-mm-dd'),LAST_DATE=to_date('" + LAST_DATE + "','yyyy-mm-dd') where ORDER_NO='" + poORDER_NO + "' and ORDER_SEQ='" + poORDER_SEQ + "' and PLAN_SEQ='" + PLAN_SEQ + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to MES
    //                        sql = "INSERT INTO BDM_PURCHASE_ORDER_D(ORDER_NO, ORDER_SEQ,PLAN_SEQ,ITEM_NO,ART_NO,SALES_ORDER,ORD_QTY,INSERT_DATE,LAST_DATE) " +
    //                        "VALUES ('" + poORDER_NO + "', '" + poORDER_SEQ + "', '" + PLAN_SEQ + "', '" + poITEM_NO + "', '" + ART_NO + "', '" + poSALES_ORDER + "', '" + poORD_QTY + "',to_date('" + INSERT_DATE + "','yyyy-mm-dd'),to_date('" + LAST_DATE + "','yyyy-mm-dd'))"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }


    //                }

    //            }

    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }
    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //        //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}









    //[WebMethod]
    //public Cls_Data_Return DataTransfer_BASE003M(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = "Data Source=(DESCRIPTION=" + "(ADDRESS_LIST=(ADDRESS=(PROTOCOL=TCP)(HOST=" + objInp.Host + ")(PORT=1521)))" + "(CONNECT_DATA=(SERVICE_NAME = " + objInp.SID + ")));" + "User Id=" + objInp.Uname + ";Password=" + objInp.Pwd + ";";
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
    //        if (parentNode.Count > 0)
    //        {
    //            //IsValidXML = true;
    //            conMES.Open();
    //            objTrans = conMES.BeginTransaction();

    //            for (int p = 0; p < parentNode.Count; p++)
    //            {
    //                dbNodes = parentNode[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {


    //                    int? ID = Convert.ToInt32(DateTime.Now.ToString("HHmmssffff"));
    //                    string gid = Guid.NewGuid().ToString();
    //                    string suppliers_code = null;
    //                    string suppliers_name = null;
    //                    string phone = null;
    //                    string zip_code = null;
    //                    string address = null;

    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        if (dbNodes[c].Name.Equals("suppliers_code"))
    //                            suppliers_code = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("suppliers_name"))
    //                            suppliers_name = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("phone"))
    //                            phone = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("zip_code"))
    //                            zip_code = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("address"))
    //                            address = dbNodes[c].InnerText;
    //                    }


    //                    string sql = "select * from BASE003M where suppliers_code='" + suppliers_code + "' ";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);

    //                    DataSet dscheck = new DataSet();
    //                    dscheck.Tables.Add(dtcheck);
    //                    string dsXml = dscheck.GetXml();

    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to MES
    //                        sql = "UPDATE  BASE003M set suppliers_name='" + suppliers_name + "',phone='" + phone + "',zip_code='" + zip_code + "',address='" + address + "' where suppliers_code='" + suppliers_code + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to MES
    //                        sql = "INSERT INTO BASE003M(ID,GUID,suppliers_code,suppliers_name,phone,zip_code,address) " +
    //                        "VALUES ('" + ID + "','" + gid + "','" + suppliers_code + "','" + suppliers_name + "','" + phone + "','" + zip_code + "','" + address + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }


    //                }

    //            }

    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }
    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //            //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}

    //[WebMethod]
    //public Cls_Data_Return GetDataXml_BASE003M(Cls_Data_Return objInp)
    //{
    //    string constrerp = "Data Source=(DESCRIPTION=" + "(ADDRESS_LIST=(ADDRESS=(PROTOCOL=TCP)(HOST=" + objInp.Host + ")(PORT=1521)))" + "(CONNECT_DATA=(SERVICE_NAME = " + objInp.SID + ")));" + "User Id=" + objInp.Uname + ";Password=" + objInp.Pwd + ";";
    //    OracleConnection conMES = new OracleConnection(constrerp);

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        conMES.Open();

    //        OracleCommand cmd = new OracleCommand(objInp.InputSql, conMES);
    //        cmd.CommandType = CommandType.Text;

    //        OracleDataAdapter da = new OracleDataAdapter(cmd);

    //        DataSet dscheck = new DataSet("soapenv_body");
    //        DataTable dtcheck = new DataTable("row");

    //        da.Fill(dtcheck);

    //        dscheck.Tables.Add(dtcheck);
    //        retob.Message = dscheck.GetXml();

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {

    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}


    //[WebMethod]
    //public Cls_Data_Return DataTransfer_BOM_MASTER_DATA(Cls_Data_Return objInp)
    //{
    //    //bool IsValidXML = false;
    //    string constrerp = "Data Source=(DESCRIPTION=" + "(ADDRESS_LIST=(ADDRESS=(PROTOCOL=TCP)(HOST=" + objInp.Host + ")(PORT=1521)))" + "(CONNECT_DATA=(SERVICE_NAME = " + objInp.SID + ")));" + "User Id=" + objInp.Uname + ";Password=" + objInp.Pwd + ";";
    //    OracleConnection conMES = new OracleConnection(constrerp);
    //    OracleTransaction objTrans = null;

    //    try
    //    {
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        XmlDocument mesEnvConfig = new XmlDocument();
    //        XmlNodeList dbNodes;
    //        string retstr = null;
    //        int insertcount = 0;
    //        int updatecount = 0;

    //        //string myXML = "<?xml version=\"1.0\" encoding=\"UTF - 8\"?><header>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>111</ITEM_NO>		<NAME_T>12</NAME_T>	</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>22</ITEM_NO>		<NAME_T>AAAAA</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>33</ITEM_NO>		<NAME_T>BBBB</NAME_T>		</row>	<row>		<ORG_ID>200</ORG_ID>		<ITEM_NO>44</ITEM_NO>		<NAME_T>CCCC</NAME_T>		</row></header>";
    //        mesEnvConfig.LoadXml(objInp.InputXml);

    //        XmlNodeList parentNode = mesEnvConfig.SelectNodes("soapenv_body/row");
    //        if (parentNode.Count > 0)
    //        {
    //            //IsValidXML = true;
    //            conMES.Open();
    //            objTrans = conMES.BeginTransaction();

    //            for (int p = 0; p < parentNode.Count; p++)
    //            {
    //                dbNodes = parentNode[p].ChildNodes;

    //                if (dbNodes.Count > 0)
    //                {                        
    //                    string PRODUCTION_ORDER = null;
    //                    string OrderBOM_Code = null;
    //                    string OrderBOM_LineNo = null;
    //                    string material_no2 = null;
    //                    string org = null;
    //                    string UDF01 = null;
    //                    string UDF02 = null;
    //                    string UDF03 = null;
    //                    string QTY = null;
    //                    string UDF04 = null;
    //                    string UDF05 = null;                       

    //                    for (int c = 0; c < dbNodes.Count; c++)
    //                    {
    //                        if (dbNodes[c].Name.Equals("AUFNR"))
    //                            PRODUCTION_ORDER = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("RSNUM"))
    //                            OrderBOM_Code = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("RSPOS"))
    //                            OrderBOM_LineNo = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MATNR"))
    //                            material_no2 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("WERKS"))
    //                            org = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POTX1"))
    //                            UDF01 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POTX2"))
    //                            UDF02 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("SORTF"))
    //                            UDF03 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("BDMNG"))
    //                            QTY = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("MEINS"))
    //                            UDF04 = dbNodes[c].InnerText;
    //                        else if (dbNodes[c].Name.Equals("POSNR"))
    //                            UDF05 = dbNodes[c].InnerText;                            
    //                    }


    //                    string sql = "select * from MES010A4 where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' ";

    //                    OracleCommand cmd = new OracleCommand(sql, conMES);
    //                    cmd.CommandType = CommandType.Text;

    //                    OracleDataAdapter da = new OracleDataAdapter(cmd);

    //                    DataTable dtcheck = new DataTable();

    //                    da.Fill(dtcheck);

    //                    DataSet dscheck = new DataSet();
    //                    dscheck.Tables.Add(dtcheck);
    //                    string dsXml = dscheck.GetXml();

    //                    if (dtcheck.Rows.Count > 0)
    //                    {
    //                        //Update to MES
    //                        sql = "UPDATE  MES010A4 set OrderBOM_Code='" + OrderBOM_Code + "',OrderBOM_LineNo='" + OrderBOM_LineNo + "',material_no2='" + material_no2 + "'," +
    //                            "" + "org='" + org + "',UDF01='" + UDF01 + "',UDF02='" + UDF02 + "',UDF03='" + UDF03 + "',QTY='" + QTY + "'," +"UDF04='" + UDF04 + "'," +
    //                            "UDF05='" + UDF05 + "' where PRODUCTION_ORDER='" + PRODUCTION_ORDER + "' ";
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        updatecount++;
    //                    }
    //                    else
    //                    {
    //                        //Insert to MES
    //                        sql = "INSERT INTO MES010A4(PRODUCTION_ORDER,OrderBOM_Code,OrderBOM_LineNo,material_no2,org,UDF01,UDF02,UDF03,QTY,UDF04,UDF05) " +
    //                               "VALUES ('" + PRODUCTION_ORDER + "','" + OrderBOM_Code + "','" + OrderBOM_LineNo + "','" + material_no2 + "','" + org + "'," +
    //                               "'" + UDF01 + "','" + UDF02 + "','" + UDF03 + "','" + QTY + "','" + UDF04 + "','" + UDF05 + "')"; // C#
    //                        cmd = new OracleCommand(sql, conMES);
    //                        cmd.CommandType = CommandType.Text;
    //                        cmd.ExecuteNonQuery();
    //                        insertcount++;
    //                    }


    //                }

    //            }

    //            objTrans.Commit();
    //            retob.Message = "Data Inserted (" + insertcount + ") Records, Updated (" + updatecount + ") Records..";

    //        }
    //        else
    //            retob.Message = "No Data Exists";

    //        retob.Status = "Success";

    //        return retob;

    //    }
    //    catch (Exception ex)
    //    {
    //        //if (IsValidXML == true) 
    //        //    objTrans.Rollback();
    //        Cls_Data_Return retob = new Cls_Data_Return();
    //        retob.Status = "Fail";
    //        retob.Message = ex.Message;
    //        return retob;
    //    }
    //    finally
    //    {
    //        //if (IsValidXML == true)
    //        //objTrans.Dispose();

    //        conMES.Close();
    //        conMES.Dispose();
    //    }
    //}




}
