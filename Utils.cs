using System;
using System.Collections.Generic;
using System.Reflection;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.IO;
using System.Xml.Serialization;
using System.Data.SqlClient;

namespace PrestaShopConnect
{
  public class Parametri
  {
    private string _url;
    private string _connessione;
    private string _connessioneT;
    private string _apiKey;
    private string _imgFolder;
    private string _listino;
    private string _shop;
    private string _ditta;
    private string _statoincorso;
    private string _statochiuso;
    private string _importaordini;
    private string _importaclienti;
    private string _inviaclienti;
    private string _inviaarticoli;
    private string _inviaprezzi;
    private string _inviask;
    private string _sinccategorie;
    private string _serie;
    private string _tipobf;
    private string _mag;
    private string _data;
    private string _dataa;
    private string _iva;
    private string _rappeso;
    private string _artsconto;
    private string _usaapecodcli;
    private string _codtipart;
    private string _pagato;
    private string _scorporo;
    private string _speseincorpo;

    public string Url
    {
      get
      {
        return _url;
      }
      set
      {
        _url = value;
      }
    }

    public string Connessione
    {
      get
      {
        return _connessione;
      }
      set
      {
        _connessione = value;
      }
    }

    public string ConnessioneT
    {
      get
      {
        return _connessioneT;
      }
      set
      {
        _connessioneT = value;
      }
    }

    public string ApiKey
    {
      get
      {
        return _apiKey;
      }
      set
      {
        _apiKey = value;
      }
    }

    public string ImgFolder
    {
      get
      {
        return _imgFolder;
      }
      set
      {
        _imgFolder = value;
      }
    }

    public string Listino
    {
      get
      {
        return _listino;
      }
      set
      {
        _listino = value;
      }
    }

    public string Ditta
    {
      get
      {
        return _ditta;
      }
      set
      {
        _ditta = value;
      }
    }

    public string Shop
    {
      get
      {
        return _shop;
      }
      set
      {
        _shop = value;
      }
    }

    public string StatoInCorso
    {
      get
      {
        return _statoincorso;
      }
      set
      {
        _statoincorso = value;
      }
    }

    public string StatoChiuso
    {
      get
      {
        return _statochiuso;
      }
      set
      {
        _statochiuso = value;
      }
    }

    public string ImportaOrdini
    {
      get
      {
        return _importaordini;
      }
      set
      {
        _importaordini = value;
      }
    }
    public string ImportaClienti
    {
      get
      {
        return _importaclienti;
      }
      set
      {
        _importaclienti = value;
      }
    }
    public string InviaClienti
    {
      get
      {
        return _inviaclienti;
      }
      set
      {
        _inviaclienti = value;
      }
    }
    public string InviaArticoli
    {
      get
      {
        return _inviaarticoli;
      }
      set
      {
        _inviaarticoli = value;
      }
    }
    public string InviaPrezzi
    {
      get
      {
        return _inviaprezzi;
      }
      set
      {
        _inviaprezzi = value;
      }
    }
    public string InviaSK
    {
      get
      {
        return _inviask;
      }
      set
      {
        _inviask = value;
      }
    }

    public string SincCategorie
    {
      get
      {
        return _sinccategorie;
      }
      set
      {
        _sinccategorie = value;
      }
    }
    public string Usaapecodcli
    {
      get
      {
        return _usaapecodcli;
      }
      set
      {
        _usaapecodcli = value;
      }
    }
    public string Pagato
    {
      get
      {
        return _pagato;
      }
      set
      {
        _pagato = value;
      }
    }
    public string TipoBF
    {
      get
      {
        return _tipobf;
      }
      set
      {
        _tipobf = value;
      }
    }
    public string Mag
    {
      get
      {
        return _mag;
      }
      set
      {
        _mag = value;
      }
    }
    public string Data
    {
      get
      {
        return _data;
      }
      set
      {
        _data = value;
      }
    }
    public string DataA
    {
      get
      {
        return _dataa;
      }
      set
      {
        _dataa = value;
      }
    }

    public string IVA
    {
      get
      {
        return _iva;
      }
      set
      {
        _iva = value;
      }
    }
    public string RAPPESO
    {
      get
      {
        return _rappeso;
      }
      set
      {
        _rappeso = value;
      }
    }

    public string ARTSCONTO
    {
      get
      {
        return _artsconto;
      }
      set
      {
        _artsconto = value;
      }
    }

    public string CODTIPART
    {
      get
      {
        return _codtipart;
      }
      set
      {
        _codtipart = value;
      }
    }
    //_codtipart

    public string Scorporo
    {
      get
      {
        return _scorporo;
      }
      set
      {
        _scorporo = value;
      }
    }

    public string Speseincorpo
    {
      get
      {
        return _speseincorpo;
      }
      set
      {
        _speseincorpo = value;
      }
    }

  }

  public static class Utils
  {

    public static void ExecuteNonQuery(string strSql, string ConnectionString)
    {
      using (SqlConnection con = new SqlConnection(ConnectionString))
      {
        SqlCommand command = new SqlCommand(strSql, con);
        command.Connection.Open();
        command.ExecuteNonQuery();
      }
    }

    public static DataTable ExecuteQuery(string strSql, string connectionString)
    {
      // old compatibility version → calls the new one without parameters
      return ExecuteQuery(strSql, connectionString, null);
    }

    public static DataTable ExecuteQuery(string strSql, string connectionString, params SqlParameter[] parameters)
    {
      DataTable dt = new DataTable();

      using (SqlConnection con = new SqlConnection(connectionString))
      using (SqlCommand cmd = new SqlCommand(strSql, con))
      {
        if (parameters != null && parameters.Length > 0)
        {
          cmd.Parameters.AddRange(parameters);
        }

        con.Open();
        using (SqlDataAdapter da = new SqlDataAdapter(cmd))
        {
          da.Fill(dt);
        }
      }

      return dt;
    }


    public static void WriteToXmlFile<T>(string filePath, T objectToWrite, bool append = false) where T : new()
    {
      TextWriter writer = null;
      try
      {
        var serializer = new XmlSerializer(typeof(T));
        writer = new StreamWriter(filePath, append);
        serializer.Serialize(writer, objectToWrite);
      }
      finally
      {
        if (writer != null)
          writer.Close();
      }
    }

    public static T ReadFromXmlFile<T>(string filePath) where T : new()
    {
      TextReader reader = null;
      try
      {
        var serializer = new XmlSerializer(typeof(T));
        reader = new StreamReader(filePath);
        return (T)serializer.Deserialize(reader);
      }
      finally
      {
        if (reader != null)
          reader.Close();
      }
    }

    public static DataTable CreateDataTable<T>(IEnumerable<T> list)
    {
      Type type = typeof(T);
      var properties = type.GetProperties();

      DataTable dataTable = new DataTable();
      foreach (PropertyInfo info in properties)
      {
        dataTable.Columns.Add(new DataColumn(info.Name, Nullable.GetUnderlyingType(info.PropertyType) ?? info.PropertyType));
      }

      foreach (T entity in list)
      {
        object[] values = new object[properties.Length];
        for (int i = 0; i < properties.Length; i++)
        {
          values[i] = properties[i].GetValue(entity);
        }

        dataTable.Rows.Add(values);
      }

      return dataTable;
    }

    public static DataTable CompareCliDataTables(DataTable dt1, DataTable dt2, string sKeys, string sShopId)
    {
      try
      {
        if (dt2 == null || dt1 == null)
          return null;

        DataTable dtOut = new DataTable();
        dtOut.Columns.Add("Operazione", typeof(String)); // U = Update, N = New
        dtOut.Columns.Add(sKeys.Split(',')[0], typeof(String)); //id da ps
        dtOut.Columns.Add(sKeys.Split(',')[1], typeof(String)); //an_contoweb
        dtOut.Columns.Add(sKeys.Split(',')[2], typeof(String)); //an_conto
        dtOut.AcceptChanges();

        //parto da cube, perché è solo in modifica
        DataRow[] xRow;
        foreach (DataRow dr in dt2.Rows)
        {
          DataRow row;

          if (dt1 != null)
          {
            
            string sCodCliC = dr[sKeys.Split(',')[1]].ToString();

            xRow = dt1.Select(sKeys.Split(',')[0] + " = '" + sCodCliC + "' and id_shop = " + sShopId);
            if (xRow.Count() == 0)
            {
              row = dtOut.NewRow();
              //New                        
              row["operazione"] = "X"; //manca non dovrebbe essere possibile: i clienti web vengono inseriti prima su ps
              row[sKeys.Split(',')[0]] = dr[sKeys.Split(',')[0]].ToString();
              row[sKeys.Split(',')[1]] = dr[sKeys.Split(',')[1]].ToString();
              row[sKeys.Split(',')[2]] = dr[sKeys.Split(',')[2]].ToString();
              dtOut.Rows.Add(row);
              dtOut.AcceptChanges();

            }
            else
            {
              //cliente.id_shop = int.Parse(edShop.Text);
              //cliente.lastname = xRow[0]["an_cognome"].ToString();
              //cliente.firstname = xRow[0]["an_nome"].ToString();
              //cliente.company = xRow[0]["an_descr1"].ToString();
              string sCod = "";
              if (dr["an_pariva"].ToString().Trim() != "")
              {
                sCod = dr["an_pariva"].ToString().Trim();
              }
              else
              {
                sCod = dr["an_codfis"].ToString().Trim();
              }
              //if (sCod != "")
              //  cliente.siret = xRow[0]["an_pariva"].ToString().Trim();

              //cliente.website = xRow[0]["an_codpag"].ToString();
              //dt1 ps, dt2 Cube, xrow è riga di dt1, dr è riga di dt2
              if (
                xRow[0]["lastname"].ToString().ToLower() != dr["an_cognome"].ToString().ToLower() ||
                xRow[0]["firstname"].ToString().ToLower() != dr["an_nome"].ToString().ToLower() ||
                xRow[0]["company"].ToString().ToLower() != dr["an_descr1"].ToString().ToLower() ||
                xRow[0]["website"].ToString().ToLower() != dr["an_codpag"].ToString().ToLower() ||
                (xRow[0]["siret"].ToString().ToLower() != sCod.ToLower() && sCod != "")

               )
              {
                row = dtOut.NewRow();
                dtOut.Rows.Add(row);
                dtOut.AcceptChanges();

                row["operazione"] = "U";
                row[sKeys.Split(',')[0]] = xRow[0][sKeys.Split(',')[0]].ToString(); //dr[sKeys.Split(',')[0]].ToString();
                row[sKeys.Split(',')[1]] = dr[sKeys.Split(',')[1]].ToString();
                row[sKeys.Split(',')[2]] = dr[sKeys.Split(',')[2]].ToString();
              }
            }
          }


        }
        return dtOut;
      }
      catch (Exception ex)
      {
        return null;
      }

    }

    public static DataTable CompareArtDataTables(DataTable dt1, DataTable dt2, string sKeys, string sShopID)
    {
      try
      {
        if (dt2 == null || dt1 == null)
          return null;

        //if (dt2.Rows.Count == 0 && dt1.Rows.Count == 0)
        //  return null;

        DataTable dtOut = new DataTable();
        dtOut.Columns.Add("Operazione", typeof(String)); // U = Update, N = New
        dtOut.Columns.Add(sKeys.Split(',')[0], typeof(String)); //reference
        dtOut.Columns.Add(sKeys.Split(',')[1], typeof(String)); //ar_codart
        dtOut.Columns.Add(sKeys.Split(',')[2], typeof(String)); //id
        dtOut.AcceptChanges();

        DataRow[] xRow;
        foreach (DataRow dr in dt2.Rows)
        {
          DataRow row;
          row = dtOut.NewRow();
          if (dt1 != null)
          {
            xRow = dt1.Select(sKeys.Split(',')[0] + " = '" + dr[sKeys.Split(',')[1]].ToString() + "' and id_shop_default = " + sShopID);
            if (xRow.Count() == 0)
            {
              //New                        
              row["operazione"] = "N";
              row[sKeys.Split(',')[0]] = "";
              row[sKeys.Split(',')[1]] = dr[sKeys.Split(',')[1]].ToString();
              row[sKeys.Split(',')[2]] = "";
            }
            else
            {
              row["operazione"] = "U";
              row[sKeys.Split(',')[0]] = xRow[0][sKeys.Split(',')[0]].ToString(); //dr[sKeys.Split(',')[0]].ToString();
              row[sKeys.Split(',')[1]] = "";
              row[sKeys.Split(',')[2]] = xRow[0][sKeys.Split(',')[2]].ToString();
            }
          }
          else
          {
            //New                        
            row["operazione"] = "N";
            row[sKeys.Split(',')[0]] = "";
            row[sKeys.Split(',')[1]] = dr[sKeys.Split(',')[1]].ToString();
            row[sKeys.Split(',')[2]] = "";
          }
          dtOut.Rows.Add(row);
          dtOut.AcceptChanges();

        }


        return dtOut;
      }
      catch (Exception ex)
      {
        return null;
      }

    }

    public static void WriteLog(string sLog, string appPath, string strDitta, string strConnLog)
    {
      string docPath = appPath + @"\log.txt";

      using (var outputFile = new StreamWriter(docPath, true))
      {
        outputFile.WriteLine(sLog);
        outputFile.Close();
      }

      if (strConnLog != "")
      {
        string strSql = "";
        strSql = "INSERT INTO tabhhpslog ( codditt, lg_data, lg_messaggio) values (";
        strSql += "'" + strDitta + "', ";
        strSql += "'" + DateTime.Now.ToString("yyyyMMdd hh:mm:ss") + "', ";
        strSql += "'" + sLog.Replace("'", "''") + "' ";
        strSql += ")";

        try
        {
          ExecuteNonQuery(strSql, strConnLog);
        }
        catch (Exception ex)
        {
          //niente, c'è il file...!
        }


      }
    }

    public static bool CheckIsKitAnalitico(string productReference, string strConnLog)
    {
      const string sql = @"
        SELECT ar_tipokit
        FROM artico
        WHERE codditt = 'GENIUM'
          AND ar_tipokit <> ''
          AND ar_codart = @ProductReference ";

      try
      {
        using (var dt = ExecuteQuery(sql, strConnLog, new SqlParameter("@ProductReference", productReference)))
        {
          if (dt.Rows.Count == 0)
            return false;

          var tipoKit = dt.Rows[0]["ar_tipokit"].ToString();
          return tipoKit == "A";
        }
      }
      catch
      {
        // let caller handle it, or log here if required
        throw;
      }
    }
  }
}
