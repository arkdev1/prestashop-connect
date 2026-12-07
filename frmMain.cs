using Bukimedia.PrestaSharp.Entities;
using Bukimedia.PrestaSharp.Factories;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Bukimedia.PrestaSharp;
using System.Net.Http;

//QUESTA è la versione GENIUM!!!!!
//Con la prossima versione ottimizzare in funzioni tutte le query di ricerca e verifica dei dati su anagrax e destdivx
namespace PrestaShopConnect
{
  public partial class frmMain : Form
  {
    private bool bDebug = false;
    //stato ordine 1 = pagamento confermato
    //stato ordine 2 = pagamento NON confermato
    //codpaga = 56 è l'unica forma di pagamento anticipata --->>>> serie diversa
    private const string CURRENTSTATEPENDING = "[1,2]"; //in corso
    private const string CURRENTSTATEELAB = "5"; //consegnato

    private DataTable dtArtico;
    private DataTable dtAnagra;
    private DataTable dtAnagraCube;
    private DataTable dtListini;

    private DataTable dtPrestaShopCountries;
    private DataTable dtPrestaShopStates;

    private DataTable dtPrestaShopOrdStates;
    private DataTable dtPrestaShopOrd;
    private DataTable dtPrestaShopArt;
    private DataTable dtPrestaShopFeatures;
    private DataTable dtPrestaShopFeaturesVals;
    private DataTable dtPrestaShopCli;
    private DataTable dtPrestaShopCliDest;
    private DataTable dtPrestaShopPrezzi;
    private string[] strXmlFiles;
    private string strParamFile = "";
    private bool bCommand = false;
    private bool bCoda = false;
    private readonly Random _random = new Random();
    string sCoda = "";
    private static Mutex mutex;
    private string strIDOrdine = "";
    private string strIDCompArt = "";
    private string strConnLog = "";

    public frmMain()
    {
      InitializeComponent();
      strParamFile = AppDomain.CurrentDomain.BaseDirectory + @"\params.dat";
      strXmlFiles = Directory.GetFiles(AppDomain.CurrentDomain.BaseDirectory, "tab*.dat");
    }

    private void RunBeforeExit()
    {
      string strSql = "";

      SaveParams();
      //lo faccio sempre non si sa mai....
      if (ckCoda.Checked)
      {
        strSql = "Update tabhhpscoda set ";
        strSql += "ps_coda = null , ";
        strSql += "ps_stato = 'D' ";
        strSql += "WHERE ps_coda = '" + sCoda + "' and ";
        strSql += "ps_stato ='I' and ";
        strSql += "codditt ='" + edDitta.Text + "' ";
        Utils.ExecuteNonQuery(strSql, edConn.Text);
      }

    }

    private void cmdEsci_Click(object sender, EventArgs e)
    {
      RunBeforeExit();
      Application.Exit();
    }

    private void SaveParams()
    {
      //AppDomain.CurrentDomain.BaseDirectory
      // Write the contents of the variable someClass to a file.
      Parametri object1 = new Parametri();

      object1.Url = edUrl.Text;
      object1.Connessione = edConn.Text;
      object1.ConnessioneT = edConnTrans.Text;
      object1.ApiKey = edApiKey.Text;
      object1.ImgFolder = edImg.Text;
      object1.Listino = edListino.Text;
      object1.Shop = edShop.Text;
      object1.Ditta = edDitta.Text;
      object1.StatoChiuso = edStatoChiuso.Text;
      object1.StatoInCorso = edStatoInCorso.Text;
      object1.Data = edDataDa.Text;
      object1.DataA = edDataA.Text;
      object1.IVA = edIVA.Text;
      if (edRappeso.Text.Trim() == "0" || edRappeso.Text.Trim() == "")
        edRappeso.Text = "1";
      object1.RAPPESO = edRappeso.Text;
      object1.ARTSCONTO = edArtSconto.Text.Trim();
      object1.CODTIPART = edCodtipart.Text.Trim();
      object1.Usaapecodcli = "N";
      if (ckAPE.Checked)
        object1.Usaapecodcli = "S";

      object1.Pagato = "N";
      if (ckPagato.Checked)
        object1.Pagato = "S";

      object1.Scorporo = "N";
      if (ckScorporo.Checked)
        object1.Scorporo = "S";

      object1.Speseincorpo = edSpeseCorpo.Text.Trim();

      //object1.TipoBF = edTipoBF.Text;
      //object1.Mag = edMag.Text;

      object1.ImportaOrdini = "N";
      if (ckImpOrd.Checked)
        object1.ImportaOrdini = "S";

      object1.ImportaClienti = "N";
      if (ckImpAnagra.Checked)
        object1.ImportaClienti = "S";

      object1.InviaClienti = "N";
      if (ckSincAnagra.Checked)
        object1.InviaClienti = "S";

      object1.InviaArticoli = "N";
      if (ckInviaArticoli.Checked)
        object1.InviaArticoli = "S";

      object1.InviaPrezzi = "N";
      if (ckSincPrezzi.Checked)
        object1.InviaPrezzi = "S";

      object1.InviaSK = "N";
      if (ckSincSK.Checked)
        object1.InviaSK = "S";

      object1.SincCategorie = "N";
      if (ckSincCateg.Checked)
        object1.SincCategorie = "S";

      Utils.WriteToXmlFile<Parametri>(strParamFile, object1);

      SaveFileTabelle();
      // Read the file contents back into a variable.
      //SomeClass object1 = ReadFromBinaryFile<SomeClass>("C:\someClass.txt");
    }

    public string GetIDCoda(int size, bool lowerCase = false)
    {
      var builder = new StringBuilder(size);

      // Unicode/ASCII Letters are divided into two blocks
      // (Letters 65–90 / 97–122):
      // The first group containing the uppercase letters and
      // the second group containing the lowercase.  

      // char is a single Unicode character  
      char offset = lowerCase ? 'a' : 'A';
      const int lettersOffset = 26; // A...Z or a..z: length=26  

      for (var i = 0; i < size; i++)
      {
        var @char = (char)_random.Next(offset, offset + lettersOffset);
        builder.Append(@char);
      }

      return lowerCase ? builder.ToString().ToLower() : builder.ToString();
    }

    private bool ControllaText()

    {
      if (edRappeso.Text.Trim() == "0" || edRappeso.Text.Trim() == "")
        edRappeso.Text = "1";

      if (edListino.Text == "" || edImg.Text == "" || edApiKey.Text == "" || edConnTrans.Text == "" || edConn.Text == "" || edUrl.Text == "" || edDitta.Text == "" || edShop.Text == ""
          || edStatoInCorso.Text == "" || edStatoChiuso.Text == "" || edIVA.Text == "" || edRappeso.Text == "" || edArtSconto.Text == "" || edCodtipart.Text == "")
      //|| edTipoBF.Text == "" || edMag.Text == "")
      {
        if (!bCommand)
          MessageBox.Show("Impossibile proseguire. Inserire i parametri mancanti.", Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Information);
        else
        {
          string sErr = "";

          sErr = "cmdLeggi_click 1 " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
          sErr += "Errore: parametri mancanti \r\n";
          sErr += "---------------------------------------------\r\n";

          Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
          return false;
        }


        if (edUrl.Text == "")
        {
          edUrl.Focus();
          return false;
        }
        if (edConn.Text == "")
        {
          edConn.Focus();
          return false;
        }
        if (edConnTrans.Text == "")
        {
          edConnTrans.Focus();
          return false;
        }

        if (edApiKey.Text == "")
        {
          edApiKey.Focus();
          return false;
        }
        if (edImg.Text == "")
        {
          edImg.Focus();
          return false;
        }
        if (edListino.Text == "")
        {
          edListino.Focus();
          return false;
        }
        if (edShop.Text == "")
        {
          edShop.Focus();
          return false;
        }
        if (edDitta.Text == "")
        {
          edDitta.Focus();
          return false;
        }
        if (edStatoChiuso.Text == "")
        {
          edStatoChiuso.Focus();
          return false;
        }
        if (edStatoInCorso.Text == "")
        {
          edStatoInCorso.Focus();
          return false;
        }
        //if (edTipoBF.Text == "")
        //{
        //  edTipoBF.Focus();
        //  return false;
        //}
        //if (edMag.Text == "")
        //{
        //  edMag.Focus();
        //  return false;
        //}

      }
      return true;
    }

    private void LeggiOrdiniPS()
    {
      //System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
      //OrderStateFactory orderstateFactory = new OrderStateFactory(edUrl.Text, edApiKey.Text, "");
      //toolProgress.Value = 20;
      //List<order_state> order_states = orderstateFactory.GetAll();
      //if (order_states != null)
      //{
      //  toolStatus.Text = "Caricamento stati ordini Prestashop...";
      //  toolProgress.Value = 40;
      //  dtPrestaShopOrdStates = Utils.CreateDataTable(order_states);
      //  toolProgress.Value = 60;
      //  dgPSOState.DataSource = dtPrestaShopOrdStates;
      //  toolStatus.Text = "Caricamento stati ordini Prestashop...FINE";
      //}


      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
      OrderFactory orderFactory = new OrderFactory(edUrl.Text, edApiKey.Text, "");
      toolProgress.Value = 20;

      Dictionary<string, string> spFilterO = new Dictionary<string, string>();
      spFilterO.Clear();
      //spFilterO.Add("current_state", CURRENTSTATEPENDING);
      spFilterO.Add("current_state", edStatoInCorso.Text);

      //spFilterO.Add("valid", "1");
      spFilterO.Add("id_shop", edShop.Text);

      int nAnno = 0;
      int nMese = 0;
      int nGiorno = 0;
      DateTime StartDate;
      DateTime EndDate;

      if (edDataDa.Text.Trim() != "")
      {
        nAnno = int.Parse(edDataDa.Text.Split('/')[2]);
        nMese = int.Parse(edDataDa.Text.Split('/')[1]);
        nGiorno = int.Parse(edDataDa.Text.Split('/')[0]);

        StartDate = new DateTime(nAnno, nMese, nGiorno);

      }
      else
      {
        StartDate = new DateTime(2000, 1, 1);
      }

      if (edDataA.Text.Trim() != "")
      {
        nAnno = int.Parse(edDataA.Text.Split('/')[2]);
        nMese = int.Parse(edDataA.Text.Split('/')[1]);
        nGiorno = int.Parse(edDataA.Text.Split('/')[0]);

        EndDate = new DateTime(nAnno, nMese, nGiorno);

      }
      else
      {
        EndDate = new DateTime(2099, 12, 31);
      }

      string dFrom = string.Format("{0:yyyy-MM-dd HH:mm:ss}", StartDate);
      string dTo = string.Format("{0:yyyy-MM-dd HH:mm:ss}", EndDate);
      spFilterO.Add("date_add", "[" + dFrom + "," + dTo + "]");

      List<order> orders = orderFactory.GetByFilter(spFilterO, "", "1000"); // All();
                                                                            //shopid
                                                                            //current_state valid id_shop
                                                                            //List<order> orders = orderFactory.GetAll();     
      if (orders != null)
      {
        toolStatus.Text = "Caricamento elenco ordini Prestashop...";
        toolProgress.Value = 40;
        dtPrestaShopOrd = Utils.CreateDataTable(orders);
        toolProgress.Value = 60;
        dgPSO.DataSource = dtPrestaShopOrd;
        toolStatus.Text = "Caricamento elenco ordini Prestashop...FINE";
      }
    }


    private void LeggiArticoliPS()
    {
      if (!ckInviaArticoli.Checked)
        return;

      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
      //leggi features e valori

      Dictionary<string, string> spFilterO = new Dictionary<string, string>();
      spFilterO.Clear();
      //spFilterO.Add("valid", "1");
      spFilterO.Add("id_shop_default", edShop.Text);


      ProductFeatureFactory productFeatFactory = new ProductFeatureFactory(edUrl.Text, edApiKey.Text, "");
      List<product_feature> productfeats = productFeatFactory.GetAll();
      if (productfeats != null)
      {
        toolProgress.Value = 10;
        dtPrestaShopFeatures = Utils.CreateDataTable(productfeats);
        //+		[0]	{Bukimedia.PrestaSharp.Entities.AuxEntities.language}	Bukimedia.PrestaSharp.Entities.AuxEntities.language

        //aggiusto un po' il datatable
        //DataRow dr = ((System.Data.DataTable)((System.Windows.Forms.DataGridView)sender).DataSource).Rows[e.RowIndex];
        //new DataColumn(info.Name, Nullable.GetUnderlyingType(info.PropertyType) ?? info.PropertyType)
        dtPrestaShopFeatures.Columns.Add("Name1", typeof(String));
        dtPrestaShopFeatures.Columns.Add("Name2", typeof(String));

        foreach (DataRow dr in dtPrestaShopFeatures.Rows)
        {
          //var xval = (new <Bukimedia.PrestaSharp.Entities.AuxEntities.language>(dr[2]).Items[0]).Value
          //((System.Collections.Generic.List<Bukimedia.PrestaSharp.Entities.AuxEntities.language>)dr["name"])._items[1].Value
          var xval = ((System.Collections.Generic.List<Bukimedia.PrestaSharp.Entities.AuxEntities.language>)dr["name"])[0].Value;
          dr["Name1"] = xval.ToString();
          xval = ((System.Collections.Generic.List<Bukimedia.PrestaSharp.Entities.AuxEntities.language>)dr["name"])[1].Value;
          dr["Name2"] = xval.ToString();

        }
        dtPrestaShopFeatures.AcceptChanges();

        dgArtFeatPS.DataSource = dtPrestaShopFeatures;
        toolStatus.Text = "Caricamento elenco funzioni articoli Prestashop...FINE";

      }
      using (var stringwriter = new System.IO.StringWriter())
      {
        var serializer = new System.Xml.Serialization.XmlSerializer(productfeats.GetType());
        serializer.Serialize(stringwriter, productfeats);
        string x = stringwriter.ToString();
      }


      ProductFeatureValueFactory productFeatValFactory = new ProductFeatureValueFactory(edUrl.Text, edApiKey.Text, "");
      List<product_feature_value> productfeatvals = productFeatValFactory.GetAll();
      if (productfeatvals != null)
      {
        dtPrestaShopFeaturesVals = Utils.CreateDataTable(productfeatvals);
      }
      using (var stringwriter = new System.IO.StringWriter())
      {
        var serializer = new System.Xml.Serialization.XmlSerializer(productfeatvals.GetType());
        serializer.Serialize(stringwriter, productfeatvals);
        string x = stringwriter.ToString();
      }

      ProductFactory productFactory = new ProductFactory(edUrl.Text, edApiKey.Text, "");
      //ProductFactory productFactory = new ProductFactory(edUrl.Text, "sviluppoweb@m2informatica.it", "9iKdWvukPxwYhp2CDDdM!%");
      toolProgress.Value = 20;
      List<product> products = productFactory.GetAll();

      //List<long> ids = productFactory.GetIds();

      if (products != null)
      {
        toolStatus.Text = "Caricamento elenco articoli Prestashop...";
        toolProgress.Value = 40;
        dtPrestaShopArt = Utils.CreateDataTable(products);
        toolProgress.Value = 60;
        dgPS.DataSource = dtPrestaShopArt;
        toolStatus.Text = "Caricamento elenco articoli Prestashop...FINE";
      }


    }

    private void LeggiClientiPS()
    {
      //lo faccio fare sempre per controllo con i dati del server...

      //if (ckSincAnagra.Checked || ckImpAnagra.Checked)
      //{

      //contries = stati nazionali
      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
      CountryFactory countryFactory = new CountryFactory(edUrl.Text, edApiKey.Text, "");
      //ProductFactory productFactory = new ProductFactory(edUrl.Text, "sviluppoweb@m2informatica.it", "9iKdWvukPxwYhp2CDDdM!%");
      toolProgress.Value = 5;
      List<country> countries = countryFactory.GetAll();
      if (countries != null)
      {
        toolStatus.Text = "Caricamento elenco provincie Prestashop...";
        toolProgress.Value = 40;
        dtPrestaShopCountries = Utils.CreateDataTable(countries);
        toolProgress.Value = 60;
        toolStatus.Text = "Caricamento elenco province Prestashop...FINE";
        //id, id_default_group, id_lag = 2, id_shop, lastname, firstname, company, siret (partita iva o codice fiscale), website (idpaga)
        //an_contoweb, an_categ, 2, 1, an_cognome, an_nome, an_descr1, an_pariva p an_codfis, an_codpag
      }

      //states = provincie per stato
      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
      StateFactory stateFactory = new StateFactory(edUrl.Text, edApiKey.Text, "");
      //ProductFactory productFactory = new ProductFactory(edUrl.Text, "sviluppoweb@m2informatica.it", "9iKdWvukPxwYhp2CDDdM!%");
      toolProgress.Value = 15;
      List<state> states = stateFactory.GetAll();
      if (states != null)
      {
        toolStatus.Text = "Caricamento elenco provincie Prestashop...";
        toolProgress.Value = 40;
        dtPrestaShopStates = Utils.CreateDataTable(states);
        toolProgress.Value = 60;
        toolStatus.Text = "Caricamento elenco province Prestashop...FINE";
        //id, id_default_group, id_lag = 2, id_shop, lastname, firstname, company, siret (partita iva o codice fiscale), website (idpaga)
        //an_contoweb, an_categ, 2, 1, an_cognome, an_nome, an_descr1, an_pariva p an_codfis, an_codpag
      }


      //clienti ps
      Dictionary<string, string> spFilterO = new Dictionary<string, string>();
      spFilterO.Clear();
      spFilterO.Add("id_shop", edShop.Text);

      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
      CustomerFactory customerFactory = new CustomerFactory(edUrl.Text, edApiKey.Text, "");
      //ProductFactory productFactory = new ProductFactory(edUrl.Text, "sviluppoweb@m2informatica.it", "9iKdWvukPxwYhp2CDDdM!%");
      toolProgress.Value = 20;
      //orderFactory.GetByFilter(spFilterO, "", "1000"); // All();
      List<customer> customers = customerFactory.GetByFilter(spFilterO, "", ""); //.GetAll();
      //an_webvis
      //an_contoweb

      //List<long> ids = productFactory.GetIds();

      if (customers != null)
      {
        toolStatus.Text = "Caricamento elenco clienti Prestashop...";
        toolProgress.Value = 40;
        dtPrestaShopCli = Utils.CreateDataTable(customers);
        toolProgress.Value = 60;
        dgCS.DataSource = dtPrestaShopCli;
        toolStatus.Text = "Caricamento elenco clienti Prestashop...FINE";
        //id, id_default_group, id_lag = 2, id_shop, lastname, firstname, company, siret (partita iva o codice fiscale), website (idpaga)
        //an_contoweb, an_categ, 2, 1, an_cognome, an_nome, an_descr1, an_pariva p an_codfis, an_codpag
      }

      // DESTINAZIONI - In errore
      // Destinazione clienti PrestaShop
      #if DEBUG
            System.Net.WebRequest.DefaultWebProxy = new System.Net.WebProxy("http://127.0.0.1:8000");
            System.Net.ServicePointManager.ServerCertificateValidationCallback = (s, c, ch, e) => true;
      #endif
      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

      AddressFactory addressFactory = new AddressFactory(edUrl.Text.Trim(), edApiKey.Text.Trim(), "");

      toolProgress.Value = 20;
      toolStatus.Text = "Caricamento elenco indirizzi Prestashop...";


      try
      {
        List<long> ids = addressFactory.GetIds();
        MessageBox.Show($"IDs: {(ids?.Count ?? -1)}");
      }
      catch (Exception ex)
      {
        MessageBox.Show($"{ex.GetType().Name}: {ex.Message}");
      }


      try
      {
        Dictionary<string, string> spFilter = new Dictionary<string, string> { { "deleted", "0" } };
        List<address> addresses = addressFactory.GetByFilter(spFilter, null, null);

        if (addresses != null && addresses.Count > 0)
        {
          toolProgress.Value = 40;
          dtPrestaShopCliDest = Utils.CreateDataTable(addresses);
          toolProgress.Value = 60;
          toolStatus.Text = $"Caricamento elenco indirizzi Prestashop...FINE ({addresses.Count} record)";
        }
        else
        {
          toolStatus.Text = "Nessun indirizzo trovato.";
          toolProgress.Value = 0;
        }
      }
      catch (Bukimedia.PrestaSharp.PrestaSharpException psEx)
      {
        toolStatus.Text = "Errore PrestaShop.";
        toolProgress.Value = 0;
        MessageBox.Show(
            $"HTTP Status: {psEx.ResponseHttpStatusCode}\n\n" +
            $"Error: {psEx.ResponseErrorMessage}\n\n" +
            $"Response:\n{psEx.ResponseContent}",
            "Errore chiamata PrestaShop",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error);
      }
      catch (Exception ex)
      {
        toolStatus.Text = "Errore.";
        toolProgress.Value = 0;
        MessageBox.Show(
            $"{ex.GetType().Name}: {ex.Message}\n\n{ex.InnerException?.Message}",
            "Errore generico",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error);
      }

      //using (var http = new HttpClient())
      //{
      //  var creds = Convert.ToBase64String(
      //      System.Text.Encoding.ASCII.GetBytes($"{edApiKey.Text.Trim()}:"));

      //  http.DefaultRequestHeaders.Authorization =
      //      new System.Net.Http.Headers.AuthenticationHeaderValue("Basic", creds);

      //  var url = edUrl.Text.TrimEnd('/') + "/addresses?display=full";
      //  var response = http.GetAsync(url).Result;
      //  var xml = response.Content.ReadAsStringAsync().Result;

      //  // Conta gli <address> nell'XML
      //  int count = System.Text.RegularExpressions.Regex.Matches(xml, "<address>").Count;

      //  MessageBox.Show(
      //      $"HTTP Status: {(int)response.StatusCode} {response.StatusCode}\n" +
      //      $"Address tags trovati nell'XML: {count}\n" +
      //      $"Lunghezza response: {xml.Length} char\n\n" +
      //      $"Primi 2000 char:\n{xml.Substring(0, Math.Min(2000, xml.Length))}",
      //      "Test HTTP diretto");
      //}

      // --> fine destinazioni

    }


    private void LeggiClientiC()
    {
      if (!ckSincAnagra.Checked)
        return;

      //clienti cube
      string strSql = "select ";
      strSql += "an_conto, an_contoweb, an_categ, an_cognome, an_nome, an_descr1, an_pariva, an_codfis, an_codpag, an_persfg, an_cognomerapp, an_nomerapp ";
      strSql += "from anagra ";
      strSql += "where anagra.codditt = '" + edDitta.Text + "' and an_webvis = 'S' and an_tipo = 'C'";
      if (ckCoda.Checked)
      {
        strSql += " AND an_conto in (Select ps_conto from tabhhpscoda where codditt ='" + edDitta.Text + "' and ps_stato='I' and ps_coda = '" + sCoda + "' and isnull(ps_conto,0) <> 0) ";
      }

      dtAnagra = Utils.ExecuteQuery(strSql, edConn.Text);

      toolProgress.Value = 80;
      toolStatus.Text = "Caricamento griglia elenco clienti Business Cube...";
      dgC.DataSource = dtAnagra;
      dgC.Refresh();

    }

    private void LeggiPrezziPS()
    {
      if (!ckSincPrezzi.Checked)
        return;

      //caricamento fasce di prezzo
      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
      SpecificPriceFactory sprf = new SpecificPriceFactory(edUrl.Text, edApiKey.Text, "");
      //ProductFactory productFactory = new ProductFactory(edUrl.Text, "sviluppoweb@m2informatica.it", "9iKdWvukPxwYhp2CDDdM!%");

      List<specific_price> prezzi = sprf.GetAll();
      if (sprf != null)
      {
        toolStatus.Text = "Caricamento elenco prezzi Prestashop...";
        toolProgress.Value = 40;
        dtPrestaShopPrezzi = Utils.CreateDataTable(prezzi);
        toolProgress.Value = 60;
        dgPSP.DataSource = dtPrestaShopPrezzi;
        toolStatus.Text = "Caricamento elenco prezzi Prestashop...FINE";
      }

    }

    private void LeggiArticoliC()
    {

      if (!ckInviaArticoli.Checked)
        return;

      string strSql = "";
      bool bShop = false;

      //verifico esistenzacampo shop su artico
      strSql = "select COUNT(*) as conta from INFORMATION_SCHEMA.COLUMNS where TABLE_NAME = 'artico' and COLUMN_NAME = 'ar_hhcodshop'";
      DataTable dtShop = Utils.ExecuteQuery(strSql, edConn.Text);

      if (dtShop.Rows.Count != 0 && int.Parse(dtShop.Rows[0]["conta"].ToString()) > 0)
        bShop = true;



      //string strSql = "select artico.*, isnull(lc_prezzo,0) as lc_prezzo from artico left join listinig on listinig.codditt = artico.codditt and lc_codart = ar_codart and lc_listino = " + edListino.Text;
      //select artico.* from artico where codditt = '" + edDitta.Text + "' and ar_webvis = 'S'";
      strSql = "select ";
      strSql += "ar_codart, ar_descr, ax_descr, ar_hhcolore, ar_note, ax_note, ar_webdescr, ax_webdescr, ar_minord, ar_unmis, ar_gruppo, ar_sotgru, ar_codcla1, ar_codcla2, ar_gif1, ar_gif2, ar_hhgif3, ax_codvalu,  ";
      strSql += "ar_polriord, ";
      strSql += "ar_pesolor, ar_volume, ar_misura1, ar_misura2, ar_misura3, ";
      strSql += "sum(Isnull(ap_esist, 0)) AS xx_esist, sum( Isnull(ap_esist, 0) - Isnull(ap_prenot, 0) ) AS xx_dispnetta, sum( Isnull(ap_esist, 0) - Isnull(ap_prenot, 0) - ISNULL(ap_impeg, 0)) AS xx_disp, ";
      strSql += "sum( Isnull(ap_esist, 0) - Isnull(ap_impeg, 0) ) AS xx_dispweb, ar_flmod ";
      strSql += "from artico ";
      strSql += "left join artval on artval.codditt = artico.codditt and ar_codart = ax_codart ";
      strSql += "left join artpro on artpro.codditt = artico.codditt AND ap_codart = ar_codart ";
      strSql += "where artico.codditt = '" + edDitta.Text + "' and ar_webvis = 'S' "; //aggiungere lo shop
      if (edCodtipart.Text != "" && edCodtipart.Text != "0")
      {
        //ar_codtipa
        strSql += "AND ar_codtipa in (" + edCodtipart.Text + ") ";
      }

      if (bShop)
      {
        strSql += "AND ar_hhcodshop in (0, " + edShop.Text + ") ";
      }

      if (ckCoda.Checked)
      {
        strSql += " AND ar_codart in (Select ps_codart from tabhhpscoda where codditt ='" + edDitta.Text + "' and ps_stato='I' and ps_coda = '" + sCoda + "' and isnull((ps_codart),'') <> '' ) ";
      }
      strSql += "group by ";
      strSql += "ar_codart, ar_descr, ax_descr, ar_hhcolore, ar_note, ax_note, ar_webdescr, ax_webdescr, ar_minord, ar_unmis, ar_gruppo, ar_sotgru, ar_codcla1, ar_codcla2, ar_gif1, ar_gif2, ar_hhgif3, ax_codvalu, ";
      strSql += "ar_polriord, ";
      strSql += "ar_pesolor, ar_volume, ar_misura1, ar_misura2, ar_misura3, ar_flmod ";

      //ar_polriord = "G" = fabbisogno con lotto - > multiplo riordino in ar_minord

      dtArtico = Utils.ExecuteQuery(strSql, edConn.Text);
      toolProgress.Value = 80;
      toolStatus.Text = "Caricamento griglia elenco articoli Business Cube...";
      dgArtico.DataSource = dtArtico;
      dgArtico.Refresh();

    }


    private void LeggiListiniC()
    {
      string strSql = "select ";
      strSql += "listini.* ";
      strSql += "from listini ";
      strSql += "inner join artico on artico.codditt = listini.codditt and ar_codart = lc_codart ";
      strSql += "where listini.codditt = '" + edDitta.Text + "' and ar_webvis = 'S' ";
      strSql += "AND lc_listino in (" + edListino.Text + ") ";
      strSql += "AND lc_datscad = '20991231'";
      if (ckCoda.Checked)
      {
        strSql += " AND lc_codart in (Select ps_codart from tabhhpscoda where codditt ='" + edDitta.Text + "' and ps_stato='I' and ps_coda = '" + sCoda + "') ";
      }
      strSql += "order by lc_codart, lc_listino, lc_daquant ";

      dtListini = Utils.ExecuteQuery(strSql, edConn.Text);
      toolProgress.Value = 80;
      toolStatus.Text = "Caricamento griglia elenco listini Business Cube...";
      dgListini.DataSource = dtListini;
      dgListini.Refresh();

    }

    private void ConfrontaArticoliClienti()
    {
      //if (products != null)
      //{
      //confronto due datatable
      //articoli

      toolStatus.Text = "Confronto articoli...";
      string sKeys = "reference,ar_codart,id";
      DataTable dtCompArt = Utils.CompareArtDataTables(dtPrestaShopArt, dtArtico, sKeys, edShop.Text); //il primo è prestashop, il secondo Cube
      toolProgress.Value = 100;
      toolStatus.Text = "Caricamento griglia di confronto...";
      dgCompArt.DataSource = dtCompArt;
      //}
      toolStatus.Text = "Confronto clienti...";
      if (ckAPE.Checked)
        sKeys = "ape,an_contoweb,an_conto";
      else
        sKeys = "id,an_contoweb,an_conto";

      DataTable dtCompCli = Utils.CompareCliDataTables(dtPrestaShopCli, dtAnagra, sKeys, edShop.Text); //il primo è prestashop, il secondo Cube
      toolProgress.Value = 100;
      toolStatus.Text = "Caricamento griglia di confronto...";
      dgCompCli.DataSource = dtCompCli;
    }

    private void SvuotaDT()
    {
      if (dtAnagra != null)
      {
        dtAnagra.Clear();
      }

      if (dtArtico != null)
      {
        dtArtico.Clear();
      }
      if (dtListini != null)
        dtListini.Clear();

      if (dtPrestaShopArt != null)
        dtPrestaShopArt.Clear();

      if (dtPrestaShopCli != null)
        dtPrestaShopCli.Clear();

      if (dtPrestaShopCliDest != null)
        dtPrestaShopCliDest.Clear();

      if (dtPrestaShopCountries != null)
        dtPrestaShopCountries.Clear();

      if (dtPrestaShopFeatures != null)
        dtPrestaShopFeatures.Clear();

      if (dtPrestaShopFeaturesVals != null)
        dtPrestaShopFeaturesVals.Clear();

      if (dtPrestaShopOrd != null)
        dtPrestaShopOrd.Clear();

      if (dtPrestaShopOrdStates != null)
        dtPrestaShopOrdStates.Clear();

      if (dtPrestaShopPrezzi != null)
        dtPrestaShopPrezzi.Clear();

      if (dtPrestaShopStates != null)
        dtPrestaShopStates.Clear();

      dgArtFeatPS.Refresh();
      dgArtico.Refresh();
      dgC.Refresh();
      dgCompArt.Refresh();
      dgCompCli.Refresh();
      dgCS.Refresh();
      dgListini.Refresh();
      dgPS.Refresh();
      dgPSO.Refresh();
      dgPSP.Refresh();
    }

    private void cmdLeggi_Click(object sender, EventArgs e)
    {
      try
      {

        if (!ControllaText())
          return;

        SvuotaDT();
        string strSql = "";

        Cursor.Current = Cursors.WaitCursor;
        toolProgress.Value = 0;
        toolStatus.Text = "Download ordini Prestashop...";

        LeggiOrdiniPS();


        //so che è una merda, ma i valori degli attributi e delle funzioni sui tutti insieme in una unica entità
        //quindi il product ha 2 id: 1 è l'id tipo (idfeature), il secondo è l'id del valore (idfeature_value) poi c'è un array di 2 valore che contengono i valori in lingua

        //System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
        //ProductFeatureValueFactory pFeatureFactoryValues = new ProductFeatureValueFactory(edUrl.Text, edApiKey.Text, "");
        //List<product_feature_value> featureVals = pFeatureFactoryValues.GetAll();

        if (ckCoda.Checked)
        {
          strSql = "Update tabhhpscoda set ";
          strSql += "ps_coda = '" + sCoda + "', ";
          strSql += "ps_stato = 'I' ";
          strSql += "WHERE ps_coda is null and ";
          strSql += "ps_stato ='D' and ";
          strSql += "codditt ='" + edDitta.Text + "' ";

          Utils.ExecuteNonQuery(strSql, edConn.Text);

        }

        toolProgress.Value = 0;
        toolStatus.Text = "Download articoli Prestashop...";

        LeggiArticoliPS();

        toolProgress.Value = 0;
        toolStatus.Text = "Download clienti Prestashop...";

        LeggiClientiPS();

        LeggiClientiC();

        LeggiPrezziPS();

        LeggiArticoliC();

        LeggiListiniC();

        ConfrontaArticoliClienti();

        toolStatus.Text = "Operazione completata.";


        Cursor.Current = Cursors.Default;
      }
      catch (Exception ex)
      {
        if (!bCommand)
          MessageBox.Show("Errore: " + ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
        else
        {
          string sErr = "";

          sErr = "cmdLeggi_click" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
          sErr += "Errore: " + ex.Message.ToString() + "\r\n";
          sErr += "---------------------------------------------\r\n";

          Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
        }
      }
      toolProgress.Value = 0;
      Cursor.Current = Cursors.Default;
    }

    private void ReadParams()
    {
      if (!File.Exists(strParamFile))
        return;

      // Read the file contents back into a variable.
      Parametri object1 = Utils.ReadFromXmlFile<Parametri>(strParamFile);
      edUrl.Text = object1.Url;
      edConn.Text = object1.Connessione;
      edConnTrans.Text = object1.ConnessioneT;
      edApiKey.Text = object1.ApiKey;
      edImg.Text = object1.ImgFolder;
      edListino.Text = object1.Listino;
      edShop.Text = object1.Shop;
      edDitta.Text = object1.Ditta;
      edStatoChiuso.Text = object1.StatoChiuso;
      edStatoInCorso.Text = object1.StatoInCorso;
      edDataDa.Text = object1.Data;
      edDataA.Text = object1.DataA;
      edIVA.Text = object1.IVA;
      edRappeso.Text = object1.RAPPESO;
      edArtSconto.Text = object1.ARTSCONTO;
      edCodtipart.Text = object1.CODTIPART;
      if (edCodtipart.Text == "")
        edCodtipart.Text = "0";



      //object1.Usaapecodcli = "N";
      ckAPE.Checked = false;
      if (object1.Usaapecodcli == "S")
        ckAPE.Checked = true;

      ckPagato.Checked = false;
      if (object1.Pagato == "S")
        ckPagato.Checked = true;

      ckScorporo.Checked = false;
      if (object1.Scorporo == "S")
        ckScorporo.Checked = true;

      if (object1.Speseincorpo != null)
        edSpeseCorpo.Text = object1.Speseincorpo.ToString().Trim();

      //edTipoBF.Text = object1.TipoBF;
      //edMag.Text = object1.Mag;

      if (edStatoChiuso.Text == "")
        edStatoChiuso.Text = CURRENTSTATEELAB;
      if (edStatoInCorso.Text == "")
        edStatoInCorso.Text = CURRENTSTATEPENDING;

      ckImpOrd.Checked = false;
      if (object1.ImportaOrdini == "S")
        ckImpOrd.Checked = true;

      ckImpAnagra.Checked = false;
      if (object1.ImportaClienti == "S")
        ckImpAnagra.Checked = true;

      ckSincAnagra.Checked = false;
      if (object1.InviaClienti == "S")
        ckSincAnagra.Checked = true;

      ckInviaArticoli.Checked = false;
      if (object1.InviaArticoli == "S")
        ckInviaArticoli.Checked = true;

      ckSincPrezzi.Checked = false;
      if (object1.InviaPrezzi == "S")
        ckSincPrezzi.Checked = true;

      ckSincSK.Checked = false;
      if (object1.InviaSK == "S")
        ckSincSK.Checked = true;

      ckSincCateg.Checked = false;
      if (object1.SincCategorie == "S")
        ckSincCateg.Checked = true;

      // leggo le tabelle dai file xml in app.path
      cbTabelle.Items.Clear();
      gvTabelle.Tag = "";
      if (strXmlFiles.Length > 0)
      {
        for (int i = 0; i <= strXmlFiles.Length - 1; i++)
        {
          cbTabelle.Items.Add(Path.GetFileName(strXmlFiles[i]));
        }
        cbTabelle.SelectedIndex = 0;
        LoadFileTabelle();
      }
      //cbTabelle.Items
    }


    private void SaveFileTabelle()
    {
      if (cbTabelle.Items.Count == 0)
        return;

      DataSet dsTemp = new DataSet();
      dsTemp.Tables.Add(((DataTable)gvTabelle.DataSource).Copy());
      dsTemp.Tables[0].WriteXml(AppDomain.CurrentDomain.BaseDirectory + @"\" + gvTabelle.Tag.ToString());

    }

    private void LoadFileTabelle()
    {
      if (cbTabelle.Items.Count == 0)
        return;

      if (gvTabelle.Tag.ToString() != "")
      {
        SaveFileTabelle();
      }

      DataSet dataSet = new DataSet();
      dataSet.ReadXml(AppDomain.CurrentDomain.BaseDirectory + @"\" + cbTabelle.SelectedItem.ToString());
      if (cbTabelle.SelectedItem.ToString().ToLower().IndexOf("pagam") > -1)
      {
        //dataSet.Tables[0].Columns
        if (!dataSet.Tables[0].Columns.Contains("datetoday"))
        {
          dataSet.Tables[0].Columns.Add("datetoday", Type.GetType("System.String"));
        }
      }
      gvTabelle.DataSource = dataSet.Tables[0];
      gvTabelle.Tag = cbTabelle.SelectedItem.ToString();
    }

    private void frmMain_Load(object sender, EventArgs e)
    {

      string[] args = Environment.GetCommandLineArgs();
      if (args.Length > 1)
      {
        if (args[1] == "debug")
          bDebug = true;
      }
      ReadParams();

      bool created;
      mutex = new Mutex(false, "PrestaShopConnect", out created);
      if (!created)
      {
        Application.Exit();
      }

      sCoda = GetIDCoda(150);

      foreach (string arg in Environment.GetCommandLineArgs())
      {
        if (arg.ToLower() == "auto")
        {
          bCommand = true;
        }
        if (arg.ToLower() == "coda")
        {
          bCoda = true;
        }

      }

      if (edConn.Text != "")
      {
        //bExitsTBLog = true;

        try
        {
          DataTable dtLog = Utils.ExecuteQuery("Select count(*) as conta from information_schema.tables where table_name = 'tabhhpslog'", edConn.Text);
          if (dtLog != null)
          {
            if (dtLog.Rows.Count > 0 && int.Parse(dtLog.Rows[0]["conta"].ToString()) > 0)
              strConnLog = edConn.Text;
          }
          else
            strConnLog = "";
        }
        catch (Exception ex)
        {
          strConnLog = "";
        }


      }

      ckCoda.Checked = bCoda;

      if (bCommand)
      {
        string sMsg = "";

        sMsg = "Avvio procedura:   " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
        sMsg += "---------------------------------------------\r\n";
        Utils.WriteLog(sMsg, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);

        cmdLeggi_Click(null, null);
        cmdElab_Click(null, null);
        cmdEsci_Click(null, null);

        sMsg = "Termine procedura: " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
        sMsg += "---------------------------------------------\r\n";
        Utils.WriteLog(sMsg, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);

      }

    }

    private void ElaboraCategorie()
    {
      decimal conta;
      if (!ckSincCateg.Checked)
        return;

      string strSql = "";


      //Dictionary<string, string> spFilterO = new Dictionary<string, string>();
      //spFilterO.Clear();
      ////spFilterO.Add("valid", "1");
      //spFilterO.Add("id_shop_default", edShop.Text);

      //categorie articoli -- le inseriscono in prestashop, le aggiungo/modifico in Cube tabhhwcat
      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
      CategoryFactory categoryFactory = new CategoryFactory(edUrl.Text, edApiKey.Text, "");
      List<category> categories = categoryFactory.GetAll();
      //List<category> categories = categoryFactory.GetByFilter(spFilterO, "", "10000");
      conta = 0;
      if (categories != null)
      {

        strSql = "select * from tabhhwcat where ";
        strSql += "codditt ='" + edDitta.Text + "' and tb_idshop = " + edShop.Text;

        DataTable dtWCat = Utils.ExecuteQuery(strSql, edConn.Text);
        //language = 1 -> en
        //language = 2 -> it

        foreach (category cat in categories)
        {
          conta++;
          toolProgress.Value = (int)(conta / categories.Count * 100);

          if (cat.id != 1 && cat.id != 2)
          {
            if (dtWCat.Select("tb_codprestashop='" + cat.id.ToString() + "' and codditt ='" + edDitta.Text + "' and tb_idshop = " + edShop.Text).Length == 0)
            {
              strSql = "Insert into tabhhwcat (codditt, tb_codhhwcat, tb_deshhwcat, tb_deshhwcatest, tb_codprestashop, tb_idshop, tb_codparentshop) values (";
              strSql += "'" + edDitta.Text + "', ";
              strSql += "(select isnull(MAX(tb_codhhwcat),0)+1 from  tabhhwcat where codditt = '" + edDitta.Text + "'), ";
              strSql += "'" + cat.name[1].Value.ToString().Replace("'", "''") + "', ";
              strSql += "'" + cat.name[0].Value.ToString().Replace("'", "''") + "', ";
              strSql += "'" + cat.id.ToString() + "', ";
              strSql += "" + edShop.Text + ", ";
              strSql += "'" + cat.id_parent.ToString() + "' ";
              strSql += ")";

              Utils.ExecuteNonQuery(strSql, edConn.Text);

            }
            else
            {
              strSql = "update tabhhwcat set ";
              strSql += "tb_deshhwcat = '" + cat.name[1].Value.ToString().Replace("'", "''") + "', ";
              strSql += "tb_deshhwcatest = '" + cat.name[0].Value.ToString().Replace("'", "''") + "', ";
              strSql += "tb_codparentshop = '" + cat.id_parent.Value.ToString().Replace("'", "''") + "' ";
              strSql += "Where ";
              strSql += "codditt = '" + edDitta.Text + "' and ";
              strSql += "tb_idshop = " + edShop.Text + " and ";
              strSql += "tb_codprestashop = '" + cat.id.ToString() + "' ";

              Utils.ExecuteNonQuery(strSql, edConn.Text);
            }
          }
        }
      }

    }

    private void ElaboraArticoli()
    {
      int i = 0;
      string sCodicePS = "";
      string sCodiceArt = "";
      string sCodiceID = "";
      DataTable dtCompart = new DataTable();

      //if (dgComp.SelectedRows.Count > 0)
      if (ckInviaArticoli.Checked)
      {


        //controllo e filtro se sto importando 1 solo articolo con doppio click
        if (strIDCompArt != "")
        {

          //BindingSource bs = (BindingSource)dgCompArt.DataSource;
          dtCompart = (DataTable)dgCompArt.DataSource;

          DataView dv;
          if (strIDCompArt.Substring(0, 1) != "-")
            dv = new DataView(dtCompart, "ar_codart = '" + strIDCompArt + "' or reference = '" + strIDCompArt + "'", "", DataViewRowState.CurrentRows);
          else
            dv = new DataView(dtCompart, "id >= '" + strIDCompArt.Replace("-", "") + "'", "", DataViewRowState.CurrentRows);

          dgCompArt.DataSource = dv;
        }

        foreach (DataGridViewRow dr in dgCompArt.Rows)
        {
          i = i + 1;
          toolProgress.Value = (int)(i / (decimal)dgCompArt.Rows.Count * 100);
          sCodicePS = "";
          sCodiceArt = "";
          sCodiceID = "";

          string sOp;
          sOp = dr.Cells["operazione"].Value.ToString();


          if (sOp == "N")
            sCodiceArt = dr.Cells["ar_codart"].Value.ToString();
          else if (sOp == "U")
          {
            sCodicePS = dr.Cells["reference"].Value.ToString();
            sCodiceArt = dr.Cells["ar_codart"].Value.ToString();
            sCodiceID = dr.Cells["id"].Value.ToString();

            DataRow[] xRow = dtPrestaShopArt.Select("reference = '" + sCodicePS + "'");
            if (xRow.Count() == 0)
              sOp = "";

          }
          product Artico = null;
          ProductFactory productFactory = null;
          if (sOp == "N")
          {

            DataRow[] xRow = dtArtico.Select("ar_codart = '" + sCodiceArt + "'");
            //productFactory = new ProductFactory(edUrl.Text, edApiKey.Text, null);
            Artico = new product();
            System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;


            Artico.reference = xRow[0]["ar_codart"].ToString();
            Artico.active = 1;
            Artico.state = 1;
            if (xRow[0]["ar_polriord"].ToString() == "G")
            {
              Artico.minimal_quantity = Convert.ToInt64(xRow[0]["ar_minord"]); //1;
            }
            else
            {
              Artico.minimal_quantity = 1;
            }
            Artico.show_price = 1;
            Artico.available_for_order = 1; // 1 - ordinabile, 0 - no
            Artico.advanced_stock_management = 1;
            Artico.is_virtual = 0;
            Artico.visibility = "both";

            Artico.available_date = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            Artico.id_tax_rules_group = int.Parse(edIVA.Text); // 53; //prendere 22%
            Artico.id_category_default = 2; //1 = root,  2= Home, sotto aggiungo le altre // 12; // long.Parse(xRow[0]["ar_gruppo"].ToString()); // 12; //questo è importante! altrimenti non appare
            //viene sovrascritta in elabora categorie all'ultima gestita sulal sched articolo.
            //Artico.available_later = xRow[0]["ar_flmod"].ToString();
            Artico.available_later.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, xRow[0]["ar_flmod"].ToString()));
            Artico.available_later.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, xRow[0]["ar_flmod"].ToString()));

            Artico.id_shop_default = int.Parse(edShop.Text);
            Artico.price = 0; // dtListini.Select() //10;

            //cerco il prezzo nei listini = il primo valore - non più, ora solo listini
            //var dF = dtListini.AsEnumerable()
            // .Where(x => x.Field<string>("lc_codart") == xRow[0]["ar_codart"].ToString())
            // .OrderBy(y => y.Field<int>("lc_progr"))
            // .Take(1)
            // .Select(s => s.Field<decimal>("lc_prezzo")).FirstOrDefault();

            //if (dF != null)
            //{
            //  Artico.price = dF; // dtListini.Select() //10;
            //}

            Artico.name.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, xRow[0]["ax_descr"].ToString()));
            Artico.name.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, xRow[0]["ar_descr"].ToString()));
            Artico.link_rewrite.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, xRow[0]["ax_descr"].ToString()));
            Artico.link_rewrite.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, xRow[0]["ar_descr"].ToString()));

            //Artico.associations.categories.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.category((long)2)); // ora in gestisci_Catgegorie

            Artico.type = "simple";

            Artico.low_stock_threshold = 1;
            Artico.low_stock_alert = 1;
            Artico.unity = xRow[0]["ar_unmis"].ToString();

            //language = 1 -> en
            //language = 2 -> it
            Artico.description_short.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, xRow[0]["ax_note"].ToString()));
            Artico.description_short.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, xRow[0]["ar_note"].ToString()));

            //Artico.description.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, xRow[0]["ax_webdescr"].ToString()));
            //Artico.description.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, xRow[0]["ar_webdescr"].ToString()));

            //dimensioni e peso
            if (xRow[0]["ar_pesolor"] != null)
            {
              decimal dPeso = 0;
              if (edRappeso.Text.Trim() != "1")
              {
                dPeso = Convert.ToDecimal(xRow[0]["ar_pesolor"]) / int.Parse(edRappeso.Text.Trim());
                //xRow[0]["ar_pesolor"] = dPeso;
              }
              else
              {
                dPeso = Convert.ToDecimal(xRow[0]["ar_pesolor"]);
              }
              Artico.weight = dPeso;
            }

            if (xRow[0]["ar_misura1"] != null)
            {
              Artico.width = (decimal)xRow[0]["ar_misura1"]; //width, depth, height
            }
            if (xRow[0]["ar_misura2"] != null)
            {
              Artico.depth = (decimal)xRow[0]["ar_misura2"]; //width, depth, height
            }
            if (xRow[0]["ar_misura3"] != null)
            {
              Artico.height = (decimal)xRow[0]["ar_misura3"]; //width, depth, height
            }

            try
            {
              //Artico.associations.product_option_values
              //Artico.associations.product_features.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.category((long)1));            

              productFactory = new ProductFactory(edUrl.Text, edApiKey.Text, null);
              //var ret = productFactory.Add(Artico);
              Artico.associations.stock_availables.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.stock_available());
              Artico = productFactory.Add(Artico);

              //non ho stock, lo creo

              var Saf = new StockAvailableFactory(edUrl.Text, edApiKey.Text, null);
              var stock_av = new Bukimedia.PrestaSharp.Entities.stock_available();
              stock_av.id = Artico.associations.stock_availables[0].id;
              stock_av.id_product = Artico.id;
              stock_av.id_product_attribute = 0;
              stock_av.id_shop = int.Parse(edShop.Text); ;
              stock_av.quantity = (int)(decimal)xRow[0]["xx_dispweb"]; // 234; //(int)(decimal)xRow[0]["xx_disp"]; // 234;
                                                                       //stock_av.depends_on_stock = 1;
              stock_av.out_of_stock = 2; //default dello shop

              if (bDebug && stock_av.quantity == 0)
                stock_av.quantity = 1000;

              Saf.Update(stock_av);

              //inserisco le fasce di prezzo-----!!!!!!
              //lo faccio sotto sempre
              #region prezzi_vecchio
              //System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
              //specific_price FPrezzo;
              //SpecificPriceFactory sprf = new SpecificPriceFactory(edUrl.Text, edApiKey.Text, "");

              ////da qui
              //string sListini = edListino.Text;
              //for (int iSplit = 0; iSplit <= sListini.Split(',').Length - 1; iSplit++)
              //{
              //  string sListino = sListini.Split(',')[iSplit];

              //  DataRow[] pfRow = dtListini.Select("lc_codart = '" + sCodiceArt + "' and lc_listino = " + sListino);
              //  foreach (DataRow drp in pfRow)
              //  {
              //    FPrezzo = new specific_price();
              //    FPrezzo.id_product = Artico.id;
              //    FPrezzo.id_shop = int.Parse(edShop.Text); ;
              //    int nQ = 0;
              //    try
              //    {
              //      nQ = (int)(decimal)drp["lc_daquant"];
              //    }
              //    catch (Exception ex)
              //    {
              //      nQ = int.MaxValue;
              //    }
              //    if (nQ == 0)
              //      nQ = 1;

              //    FPrezzo.from_quantity = nQ;
              //    //FPrezzo.reduction_type = "percentage";
              //    FPrezzo.reduction_type = "amount";
              //    FPrezzo.reduction = 0; // ((decimal)drp["lc_hhsconto"]) / 100;
              //    FPrezzo.from = ((DateTime)drp["lc_datagg"]).ToString("yyyy-MM-dd hh:mm:ss");
              //    FPrezzo.to = ((DateTime)drp["lc_datscad"]).ToString("yyyy-MM-dd hh:mm:ss");

              //    FPrezzo.id_cart = 0; //obbligatorio
              //    FPrezzo.id_currency = 0;
              //    FPrezzo.id_group = long.Parse(sListino); // long.Parse(drp["lc_listino"].ToString()); //da aggiungere il codice listino come gruppo del cliente //(int)drp["lc_listino"];
              //    FPrezzo.id_shop_group = 0;
              //    FPrezzo.id_product_attribute = 0;
              //    FPrezzo.id_currency = 0;
              //    FPrezzo.id_country = 0;
              //    FPrezzo.id_customer = 0;
              //    FPrezzo.id_specific_price_rule = 0;
              //    FPrezzo.price = ((decimal)drp["lc_prezzo"]);
              //    FPrezzo.reduction_tax = 1;

              //    sprf.Add(FPrezzo);
              //  }
              //}
              ////a qui

              #endregion
              //productFactory.Update(Artico);
              AggiornaImmagini(Artico, xRow[0]);

            }
            catch (Exception ex)
            {
              if (!bCommand)
                MessageBox.Show(ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Error);
              else
              {
                string sErr = "";

                sErr = "Elabora articoli 1 " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
                sErr += "Errore: " + ex.Message.ToString() + "\r\n";
                sErr += "---------------------------------------------\r\n";

                Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
              }

            }

          }
          else if (sOp == "U")
          {
            //cerco per l'id nel dataset prestashop e rileggo.
            DataRow[] xRow = dtArtico.Select("ar_codart = '" + sCodicePS + "'");

            productFactory = new ProductFactory(edUrl.Text, edApiKey.Text, null);
            Artico = productFactory.Get(int.Parse(sCodiceID)); //int.Parse(sCodice)
            Artico.active = 1;
            Artico.state = 1;

            //se ce l'ho già...
            StockAvailableFactory StockAvailableFactory = new StockAvailableFactory(edUrl.Text, edApiKey.Text, null);
            long stockAvailableId = Artico.associations.stock_availables[0].id;
            Bukimedia.PrestaSharp.Entities.stock_available MyStockAvailable = StockAvailableFactory.Get(stockAvailableId);

            //dimensioni e peso
            decimal dPeso = 0;
            if (xRow[0]["ar_pesolor"] != null)
            {
              if (edRappeso.Text.Trim() != "1")
              {
                dPeso = Convert.ToDecimal(xRow[0]["ar_pesolor"]) / int.Parse(edRappeso.Text.Trim());
              }
              else
              {
                dPeso = Convert.ToDecimal(xRow[0]["ar_pesolor"]);
              }
              Artico.weight = dPeso;

              //Artico.weight = (decimal)xRow[0]["ar_pesolor"];
            }

            //if (MyStockAvailable.quantity != Convert.ToInt32(xRow[0]["xx_disp"]) ||
            if (MyStockAvailable.quantity != Convert.ToInt32(xRow[0]["xx_dispweb"]) ||
                Artico.name[0].Value.ToString().ToLower() != xRow[0]["ax_descr"].ToString().ToLower() ||
                Artico.name[1].Value.ToString().ToLower() != xRow[0]["ar_descr"].ToString().ToLower() ||
                //Artico.description[0].Value.ToString().ToLower() != xRow[0]["ax_webdescr"].ToString().ToLower() ||
                //Artico.description[1].Value.ToString().ToLower() != xRow[0]["ar_webdescr"].ToString().ToLower() ||
                //Artico.description_short[0].Value.ToString().ToLower() != xRow[0]["ax_webdescr"].ToString().ToLower() ||
                //Artico.description_short[1].Value.ToString().ToLower() != xRow[0]["ar_webdescr"].ToString().ToLower() ||
                Artico.available_later[0].Value.ToString().ToLower() != xRow[0]["ar_flmod"].ToString() ||

            //language = 1 -> en
            //language = 2 -> it
            (Artico.description_short[0].Value.ToString().ToLower() != xRow[0]["ax_note"].ToString().ToLower() && xRow[0]["ax_note"].ToString().ToLower() != "") ||
            (Artico.description_short[1].Value.ToString().ToLower() != xRow[0]["ar_note"].ToString().ToLower() && xRow[0]["ar_note"].ToString().ToLower() != "") ||
            (Artico.minimal_quantity != Convert.ToInt64(xRow[0]["ar_minord"]) ||
            (Artico.weight != dPeso)
            )

            //Artico.description_short.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, xRow[0]["ar_note"].ToString()));
                )
              try
              {

                Artico.name[0].Value = xRow[0]["ax_descr"].ToString();
                Artico.name[1].Value = xRow[0]["ar_descr"].ToString();
                //Artico.description[0].Value = xRow[0]["ax_webdescr"].ToString();
                //Artico.description[1].Value = xRow[0]["ar_webdescr"].ToString();
                Artico.description_short[0].Value = xRow[0]["ax_note"].ToString();
                Artico.description_short[1].Value = xRow[0]["ar_note"].ToString();
                //Artico.available_later.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)0, xRow[0]["ar_flmod"].ToString()));
                //Artico.available_later.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, xRow[0]["ar_flmod"].ToString()));
                Artico.available_later[0].Value = xRow[0]["ar_flmod"].ToString();
                Artico.available_later[1].Value = xRow[0]["ar_flmod"].ToString();
                //Artico.link_rewrite.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, xRow[0]["ax_descr"].ToString()));
                //Artico.link_rewrite.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, xRow[0]["ar_descr"].ToString()));

                //MyStockAvailable.quantity = Convert.ToInt32(xRow[0]["xx_disp"]); // Number of available products              
                MyStockAvailable.quantity = Convert.ToInt32(xRow[0]["xx_dispweb"]); // Number of available products              
                MyStockAvailable.out_of_stock = 2;
                StockAvailableFactory.Update(MyStockAvailable);

                //Artico.date_upd = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

                if (xRow[0]["ar_polriord"].ToString() == "G")
                {
                  Artico.minimal_quantity = Convert.ToInt64(xRow[0]["ar_minord"]); //1;
                }
                else
                {
                  Artico.minimal_quantity = 1;
                }

                if (xRow[0]["ar_misura1"] != null)
                {
                  Artico.width = (decimal)xRow[0]["ar_misura1"]; //width, depth, height
                }
                if (xRow[0]["ar_misura2"] != null)
                {
                  Artico.depth = (decimal)xRow[0]["ar_misura2"]; //width, depth, height
                }
                if (xRow[0]["ar_misura3"] != null)
                {
                  Artico.height = (decimal)xRow[0]["ar_misura3"]; //width, depth, height
                }

                //non la cambio più, si fa da web
                //Artico.id_category_default = 2; //1 = root,  2= Home, sotto aggiungo le altre // 12; // long.Parse(xRow[0]["ar_gruppo"].ToString()); // 12; //questo è importante! altrimenti non appare
                //aggiungere o modificare le altre cateorie 
                //aggiungere o modificare le altre cateorie 
                //productFactory.Update(Artico);              

              }
              catch (Exception ex)
              {
                if (!bCommand)
                  MessageBox.Show(ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                else
                {
                  string sErr = "";

                  sErr = "ElaboraArticoli 2 " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
                  sErr += "Errore: " + ex.Message.ToString() + "\r\n";
                  sErr += "---------------------------------------------\r\n";

                  Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
                }

              }

            AggiornaImmagini(Artico, xRow[0]);

          }


          GestisciCategorie(ref Artico, ref productFactory);

          AggiornaSK(Artico.reference.ToString(), ref Artico, ref productFactory);


          if (ckSincPrezzi.Checked)
          {
            //listini              
            //confronto per data

            // da qui

            string sListini = edListino.Text;
            for (int iSplit = 0; iSplit <= sListini.Split(',').Length - 1; iSplit++)
            {
              string sListino = sListini.Split(',')[iSplit];

              string strStartDate = "1900-01-01 00:00:00";
              string strEndDate = "2099-12-31 00:00:00";
              DateTime dDatafrom;
              DataRow[] listRow = dtListini.Select("lc_codart = '" + Artico.reference.ToString() + "' and lc_listino = " + sListino);
              if (listRow.Length > 0)
                dDatafrom = (DateTime)listRow[0]["lc_datagg"];
              else
                dDatafrom = Convert.ToDateTime(strStartDate);

              DateTime dDatato = Convert.ToDateTime(strEndDate);

              System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
              SpecificPriceFactory sprf = new SpecificPriceFactory(edUrl.Text, edApiKey.Text, "");
              //ProductFactory productFactory = new ProductFactory(edUrl.Text, "sviluppoweb@m2informatica.it", "9iKdWvukPxwYhp2CDDdM!%");
              Dictionary<string, string> spFilter = new Dictionary<string, string>();
              spFilter.Add("id_product", Artico.id.ToString());
              spFilter.Add("from", dDatafrom.ToString("yyyy-MM-dd hh:mm:ss"));
              spFilter.Add("to", dDatato.ToString("yyyy-MM-dd hh:mm:ss"));
              spFilter.Add("id_group", sListino);
              List<specific_price> prezzi = sprf.GetByFilter(spFilter, "", "1000"); // All();

              specific_price FPrezzo;

              try
              {
                if (prezzi.Count == 0)
                {

                  //non ho righe in prestashop al 31/12/2099 che hanno la mia data "da" quindi cerco quelle che ci sono ora con 31/12/2099 e metto to = la mia dataagg -1
                  //es. in bus ho 01/10/2020 31/12/2099
                  spFilter.Clear();
                  spFilter.Add("id_product", Artico.id.ToString());
                  spFilter.Add("to", dDatato.ToString("yyyy-MM-dd hh:mm:ss"));
                  spFilter.Add("id_group", sListino);
                  //spFilter.Add("id_group", drnp["lc_listino"].ToString()); 
                  prezzi = sprf.GetByFilter(spFilter, "", "1000"); // All();
                  foreach (specific_price sp1 in prezzi)
                  {
                    sp1.to = dDatafrom.AddDays(-1).ToString("yyyy-MM-dd hh:mm:ss");
                    sprf.Update(sp1);

                  }

                  //adesso inserisco le nuove righe


                  foreach (DataRow drnp in listRow)
                  {
                    FPrezzo = new specific_price();
                    FPrezzo.id_product = Artico.id;
                    FPrezzo.id_shop = int.Parse(edShop.Text);
                    int nQ = 0;
                    try
                    {
                      nQ = (int)(decimal)drnp["lc_daquant"];
                    }
                    catch (Exception ex)
                    {
                      nQ = int.MaxValue;
                    }
                    if (nQ == 0)
                      nQ = 1;

                    FPrezzo.from_quantity = nQ;
                    //FPrezzo.from_quantity = (int)(decimal)drnp["lc_aquant"];
                    //FPrezzo.reduction_type = "percentage";
                    FPrezzo.reduction_type = "amount";
                    FPrezzo.reduction = 0; // ((decimal)drnp["lc_hhsconto"]) / 100;
                    FPrezzo.from = ((DateTime)drnp["lc_datagg"]).ToString("yyyy-MM-dd hh:mm:ss");
                    FPrezzo.to = ((DateTime)drnp["lc_datscad"]).ToString("yyyy-MM-dd hh:mm:ss");

                    FPrezzo.id_cart = 0; //obbligatorio
                    FPrezzo.id_currency = 0;
                    FPrezzo.id_group = long.Parse(sListino);
                    FPrezzo.id_shop_group = 0;
                    FPrezzo.id_product_attribute = 0;
                    FPrezzo.id_currency = 0;
                    FPrezzo.id_country = 0;
                    FPrezzo.id_customer = 0;
                    FPrezzo.id_specific_price_rule = 0;
                    FPrezzo.price = ((decimal)drnp["lc_prezzo"]);
                    FPrezzo.reduction_tax = 1;

                    sprf.Add(FPrezzo);
                    //Thread.Sleep(500);
                  }
                  Thread.Sleep(250);
                  //productFactory.Update(Artico);
                }

              }
              catch (Exception ex)
              {
                if (!bCommand)
                  MessageBox.Show(ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Error);
                else
                {
                  string sErr = "";

                  sErr = "ElaboraArticoli 3 " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
                  sErr += "Errore: " + ex.Message.ToString() + "\r\n";
                  sErr += "---------------------------------------------\r\n";

                  Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
                }
              }

            }
            //a qui
          }

        }

        if (strIDCompArt != "")
        {
          //ripristino griglia
          dgCompArt.DataSource = dtCompart;
          dgCompArt.Refresh();
        }
      }
    }

    private void AggiornaImmagini(product Artico, DataRow xRow)
    {
      string sFileImg = "";
      try
      {
        System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
        ImageFactory imageFactory = new ImageFactory(edUrl.Text, edApiKey.Text, null);

        List<Bukimedia.PrestaSharp.Entities.AuxEntities.image> imgs = Artico.associations.images;

        if (imgs.Count == 0)
        {
          sFileImg = edImg.Text + @"\" + xRow["ar_gif1"].ToString();
          if (File.Exists(sFileImg))
          {
            imageFactory.AddProductImage((long)Artico.id, File.ReadAllBytes(sFileImg));
          }
        }
        else
        {
          sFileImg = edImg.Text + @"\" + xRow["ar_gif1"].ToString();
          if (File.Exists(sFileImg))
          {
            imageFactory.UpdateProductImage((long)Artico.id, (long)Artico.associations.images[0].id, File.ReadAllBytes(sFileImg));
          }
        }

        if (imgs.Count == 0)
        {
          sFileImg = edImg.Text + @"\" + xRow["ar_gif2"].ToString();
          if (File.Exists(sFileImg))
          {
            imageFactory.AddProductImage((long)Artico.id, File.ReadAllBytes(sFileImg));
          }
        }
        else
        {
          sFileImg = edImg.Text + @"\" + xRow["ar_gif2"].ToString();
          if (File.Exists(sFileImg))
          {
            imageFactory.UpdateProductImage((long)Artico.id, (long)Artico.associations.images[1].id, File.ReadAllBytes(sFileImg));
          }
        }

        if (imgs.Count == 0)
        {
          sFileImg = edImg.Text + @"\" + xRow["ar_hhgif3"].ToString();
          if (File.Exists(sFileImg))
          {
            imageFactory.AddProductImage((long)Artico.id, File.ReadAllBytes(sFileImg));
          }
        }
        else
        {
          sFileImg = edImg.Text + @"\" + xRow["ar_hhgif3"].ToString();
          if (File.Exists(sFileImg))
          {
            imageFactory.UpdateProductImage((long)Artico.id, (long)Artico.associations.images[2].id, File.ReadAllBytes(sFileImg));
          }
        }



      }
      catch (Exception ex)
      {
        if (!bCommand)
          MessageBox.Show(ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Error);
        else
        {
          string sErr = "";

          sErr = "ElaboraArticoli 2 " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
          sErr += "Errore: " + ex.Message.ToString() + "\r\n";
          sErr += "---------------------------------------------\r\n";

          Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
        }

      }
    }

    private void AggiornaSK(string sCodiceArt, ref product Artico, ref ProductFactory productFactory)
    {

      bool isTabSKON = false;
      DataSet dataSetSK = new DataSet();
      if (strXmlFiles.Length > 0)
      {
        //tabfunzioni.dat
        int index = cbTabelle.Items.IndexOf("tabfunzioni.dat");
        if (index > -1)
        {
          isTabSKON = true;
          dataSetSK.ReadXml(AppDomain.CurrentDomain.BaseDirectory + @"\tabfunzioni.dat");
        }
      }
      string sSQL = "";

      if (ckSincSK.Checked && isTabSKON)
      {
        if (dataSetSK.Tables[0].Select("busfieldname <> ''").Length > 0)
        {
          //sCodiceArt
          sSQL = "Select ar_codart, ";
          string sFields = string.Join(", ", dataSetSK.Tables[0].Rows.OfType<DataRow>().Where(s => s["busfieldname"].ToString().Trim() != "").Select(r => r["busfieldname"].ToString()));
          sSQL += sFields + " ";
          sSQL += "from artico where ";
          sSQL += "codditt = '" + edDitta.Text + "' and ar_codart = '" + sCodiceArt + "'";

          DataTable dtSK = Utils.ExecuteQuery(sSQL, edConn.Text);

          System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
          ProductFeatureFactory prf = new ProductFeatureFactory(edUrl.Text, edApiKey.Text, "");

          product_feature_value pfv;
          ProductFeatureValueFactory prfv = new ProductFeatureValueFactory(edUrl.Text, edApiKey.Text, "");


          //Artico.associations.product_features.Clear(); //li cancello e 
          //cerco se ci sono campi specifici 1 a 1 
          foreach (DataRow rsk in dataSetSK.Tables[0].Select("busfieldname <> ''"))
          {
            //dataSetSK.Tables[0].Select("busfieldname <> ''")
            if (dtSK.Rows[0][rsk["busfieldname"].ToString()].ToString() != "")
            {

              Dictionary<string, string> spFilterF = new Dictionary<string, string>();
              //spFilterF.Add("id", rsk["id"].ToString()); //prendo 
              //List<product_feature> pfl = prf.GetByFilter(spFilterF, "", "100"); //struttura

              spFilterF.Clear();
              spFilterF.Add("id_feature", rsk["id"].ToString()); //prendo 
              List<product_feature_value> pofv = new ProductFeatureValueFactory(edUrl.Text, edApiKey.Text, "").GetByFilter(spFilterF, "", "100");
              int ipos = 0;
              pfv = null;

              for (ipos = 0; ipos <= pofv.Count - 1; ipos++)
              {
                if (pofv[ipos].value[0].Value.ToString().ToLower() == dtSK.Rows[0][rsk["busfieldname"].ToString()].ToString().ToLower())
                {
                  pfv = pofv[ipos];
                }
              }

              if (pfv == null)
              {
                pfv = new product_feature_value();
                pfv.id_feature = int.Parse(rsk["id"].ToString());
                pfv.custom = 1;
                pfv.value.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, dtSK.Rows[0][rsk["busfieldname"].ToString()].ToString()));
                pfv.value.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, dtSK.Rows[0][rsk["busfieldname"].ToString()].ToString()));
                product_feature_value newid = prfv.Add(pfv);
                Artico.associations.product_features.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.product_feature { id = newid.id_feature.Value, id_feature_value = newid.id.Value });
              }
              else
              {
                Artico.associations.product_features.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.product_feature { id = pfv.id_feature.Value, id_feature_value = pfv.id.Value });
                //Thread.Sleep(500);
                //productFactory.Update(Artico);
              }

              //Artico.associations.product_features.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.product_feature { id = newid.id_feature.Value, id_feature_value = newid.id.Value });

            }
          }

        }

        //cerco per descrizione di "valarti" per questo articolo = attributi articolo
        //alv_descamp è a descrizione (alv_descamp) = alla descrizione in dataSetSK (name2)
        //il valore è in alv_valtext se è solo "testo", alv_desval se elenco di valori
        if (dataSetSK.Tables[0].Select("busfieldname = ''").Length > 0)
        {
          sSQL = "select alv_codart, isnull(alv_valtext,'') as alv_valtext, isnull(alv_valcombo,'') as alv_valcombo, alv_desval, isnull(ct_hhdescamp, alv_descamp ) as alv_descamp ";
          sSQL += "from valarti  ";
          sSQL += "inner join camtipa on camtipa.codditt = valarti.codditt and alv_codtipa = ct_codtipa and alv_ncampo = ct_ncampo ";
          sSQL += "where (alv_valtext <> '' or alv_valcombo <> '') and ";
          sSQL += "valarti.codditt = '" + edDitta.Text + "' and alv_codart = '" + sCodiceArt + "'";
          DataTable dtSK = Utils.ExecuteQuery(sSQL, edConn.Text);

          System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
          ProductFeatureFactory prf = new ProductFeatureFactory(edUrl.Text, edApiKey.Text, "");
          ProductFeatureValueFactory prfv = new ProductFeatureValueFactory(edUrl.Text, edApiKey.Text, "");

          foreach (DataRow rsk in dataSetSK.Tables[0].Select("busfieldname = '' or busfieldname is null "))
          {
            string sID = rsk["id"].ToString();
            string sCampo = "";
            sCampo = rsk["name2"].ToString();

            //if (sCampo.Length > 30)
            //  sCampo = rsk["name2"].ToString().Substring(0, 30); //ho messo il campo lungo hh

            foreach (DataRow drx in dtSK.Select("alv_descamp = '" + sCampo.Replace("'", "''") + "'"))
            {
              string sVal = "";
              if (drx["alv_valtext"].ToString() != "" || drx["alv_valcombo"].ToString() != "")
              {
                //valore testuale o combo

                if (drx["alv_valtext"].ToString() != "")
                  sVal = drx["alv_valtext"].ToString();
                else
                  sVal = drx["alv_desval"].ToString(); //memorizzo sempre la descrizione anche del combo, gli id non corrispondono

                Dictionary<string, string> spFilterF = new Dictionary<string, string>();

                if (Artico.associations.product_features.Count != 0)
                {
                  bool bElimina = false;
                  var xRef = Artico.associations.product_features.AsEnumerable().FirstOrDefault(x => x.id == long.Parse(rsk["id"].ToString()));
                  if (xRef == null)
                  {
                    AddPfv(ref Artico, rsk["id"].ToString(), sVal, drx["alv_valtext"].ToString(), ref prfv);
                    //productFactory.Update(Artico);

                  }
                  else
                  {
                    //aggiorno                    
                    try
                    {
                      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
                      product_feature_value pofv = new ProductFeatureValueFactory(edUrl.Text, edApiKey.Text, "").Get(xRef.id_feature_value);
                      if (pofv != null)
                      {
                        if (pofv.value[0].Value.ToLower() != sVal.ToLower())
                        {
                          pofv.value[0].Value = sVal;
                          pofv.value[1].Value = sVal;
                          prfv.Update(pofv);
                        }
                        else
                        {

                        }
                      }
                    }
                    catch (Exception ex)
                    {
                      //non la trova... va bene così
                      bElimina = true;
                    }
                    if (bElimina)
                    {
                      try
                      {
                        Artico.associations.product_features.Remove(xRef);
                        AddPfv(ref Artico, rsk["id"].ToString(), sVal, drx["alv_valtext"].ToString(), ref prfv);
                      }
                      catch (Exception ex)
                      {

                      }
                    }

                  }

                }
                else
                {
                  //Artico.associations.product_features.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.product_feature { id = pfv.id_feature.Value, id_feature_value = pfv.id.Value });
                  AddPfv(ref Artico, rsk["id"].ToString(), sVal, drx["alv_valtext"].ToString(), ref prfv);
                  //productFactory.Update(Artico);
                }
              }
              else
              {
                AddPfv(ref Artico, rsk["id"].ToString(), sVal, drx["alv_valtext"].ToString(), ref prfv);
                //productFactory.Update(Artico);
              }
            }
          }

        }

        Thread.Sleep(250);
        //Application.DoEvents();
        productFactory.Update(Artico);

      }
    }

    private void AddPfv(ref product Artico, string sID, string sVal, string sTipo, ref ProductFeatureValueFactory prfv)
    {
      product_feature_value pfv = new product_feature_value();

      //controllo se c'è già il valore sVal per l'sID
      Dictionary<string, string> spFilterF = new Dictionary<string, string>();
      spFilterF.Clear();
      spFilterF.Add("id_feature", sID); //prendo 
                                        //spFilterF.Add("id_lang", "2"); //prendo                
      List<product_feature_value> listprfv = new ProductFeatureValueFactory(edUrl.Text, edApiKey.Text, "").GetByFilter(spFilterF, "", "100");
      int ipos = 0;
      pfv = null;

      for (ipos = 0; ipos <= listprfv.Count - 1; ipos++)
      {
        if (listprfv[ipos].value[0].Value.ToString().ToLower() == sVal.ToLower())
        {
          pfv = listprfv[ipos];
          break;
        }
      }

      if (pfv == null)
      {
        //product_feature_value
        pfv = new product_feature_value();
        pfv.id_feature = int.Parse(sID);
        if (sTipo.ToString() != "")
        { pfv.custom = 1; }
        else
        { pfv.custom = 0; }

        pfv.value.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)1, sVal));
        pfv.value.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.language((long)2, sVal));
        product_feature_value newid = null;

        try
        {
          newid = prfv.Add(pfv);
          Artico.associations.product_features.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.product_feature { id = newid.id_feature.Value, id_feature_value = newid.id.Value });
          Thread.Sleep(500);
          Application.DoEvents();
        }
        catch (Exception ex)
        {
          //Application.DoEvents();
          //niente, ogni tanto dà errore ma poi salva... boh!
          //probabilmente è già presente
        }
      }
      else
      {
        //aggiorno
        long iLId = listprfv[ipos].id.GetValueOrDefault();
        product_feature_value pofv = new ProductFeatureValueFactory(edUrl.Text, edApiKey.Text, "").Get(iLId);
        if (pofv.value[0].Value.ToLower() != sVal.ToLower())
        {
          pofv.value[0].Value = sVal;
          pofv.value[1].Value = sVal;
          prfv.Update(pofv);
        }
        int conta = 0;
        foreach (var xpf in Artico.associations.product_features)
        {
          if (xpf.id == pofv.id_feature && xpf.id_feature_value == pofv.id)
          {
            break;
          }
          else
            conta = conta + 1;
        }

        if (conta == Artico.associations.product_features.Count)
          Artico.associations.product_features.Add(new Bukimedia.PrestaSharp.Entities.AuxEntities.product_feature { id = pofv.id_feature.Value, id_feature_value = pofv.id.Value });

      }
    }

    private void ElaboraClienti()
    {
      //sincronizza i clienti di Cube in PS - gestione margom
      //i clienti sono inseriti su PS, poi inseriti a mano su Cube indicando l'id ps in an_contoweb
      //Cube aggiorna in PS
      string sIDField = "id";

      if (ckSincAnagra.Checked)
      {
        //clienti 
        //i = 1;

        if (ckAPE.Checked)
          sIDField = "ape";

        decimal conta = 0;
        foreach (DataGridViewRow drc in dgCompCli.Rows)
        {
          conta++;
          toolProgress.Value = (int)(conta / dgCompCli.Rows.Count * 100);
          //  i = i + 1;
          //  toolProgress.Value = (int)(i / (decimal)dgCompCli.Rows.Count * 100);
          if (drc.Cells["operazione"].Value.ToString() == "U")
          {
            DataRow[] xRow = dtAnagra.Select("an_conto = '" + drc.Cells["an_conto"].Value.ToString() + "'");
            if (xRow.Length > 0)
            {

              if (xRow[0]["an_contoweb"].ToString() == drc.Cells[sIDField].Value.ToString())
              {
                CustomerFactory customerFactory = new CustomerFactory(edUrl.Text, edApiKey.Text, null);
                customer cliente = null;
                if (!ckAPE.Checked)
                  cliente = customerFactory.Get(int.Parse(drc.Cells[sIDField].Value.ToString())); //int.Parse(sCodice)
                else
                {
                  //filter
                  Dictionary<string, string> spFilterO = new Dictionary<string, string>();
                  spFilterO.Clear();
                  spFilterO.Add("ape", drc.Cells[sIDField].Value.ToString());
                  //cliente = customerFactory.Get(int.Parse(drc.Cells[sIDField].Value.ToString())); //int.Parse(sCodice)
                  List<customer> customers = customerFactory.GetByFilter(spFilterO, "", "10000"); //.GetAll();
                  if (customers.Count > 0)
                  {
                    cliente = customers[0];
                  }
                }

                if (cliente != null)
                {
                  //cliente.id_default_group = int.Parse(xRow[0]["an_categ"].ToString()); //da sincronizzare

                  //cliente.id_lang = 2;
                  cliente.id_shop = int.Parse(edShop.Text);
                  if (xRow[0]["an_persfg"].ToString() == "G")
                  {
                    cliente.lastname = xRow[0]["an_cognomerapp"].ToString();
                    cliente.firstname = xRow[0]["an_nomerapp"].ToString();
                  }
                  else
                  {
                    cliente.lastname = xRow[0]["an_cognome"].ToString();
                    cliente.firstname = xRow[0]["an_nome"].ToString();

                  }

                  cliente.company = xRow[0]["an_descr1"].ToString();
                  string sCod = "";
                  if (xRow[0]["an_pariva"].ToString().Trim() != "")
                  {
                    sCod = xRow[0]["an_pariva"].ToString().Trim();
                  }
                  else
                  {
                    sCod = xRow[0]["an_codfis"].ToString().Trim();
                  }
                  if (sCod != "")
                    cliente.siret = sCod; // xRow[0]["an_pariva"].ToString().Trim();

                  cliente.website = xRow[0]["an_codpag"].ToString();
                  //cliente.siret = "";
                  //id, id_default_group, id_lag = 2, id_shop, lastname, firstname, company, siret (partita iva o codice fiscale), website (idpaga)
                  //an_contoweb, an_categ, 2, 1, an_cognome, an_nome, an_descr1, an_pariva p an_codfis, an_codpag
                  customerFactory.Update(cliente);

                }
              }
            }
          }
        }
      }
    }


    private void ElaboraOrdini()
    {
      //in questa versione leggo prima l'indirizzo di fatturazione e di spedizione e il primo viene gestito come cliente, il secondo abbinato al primo

      bool isTabPagON = false;
      DataSet dataSetPag = new DataSet();
      DataTable dtNazioni = new DataTable();
      dtNazioni = Utils.ExecuteQuery("select tb_codstat, tb_siglaiso from tabstat where tb_isstato = 'S'", edConn.Text);
      string strSql = "";

      if (!ckImpOrd.Checked)
        return;

      //leggo se c'è il file delle tabelle dei pagamenti
      if (strXmlFiles.Length > 0)
      {
        //tabpagamenti.dat
        int index = cbTabelle.Items.IndexOf("tabpagamenti.dat");
        if (index > -1)
        {
          isTabPagON = true;
          dataSetPag.ReadXml(AppDomain.CurrentDomain.BaseDirectory + @"\tabpagamenti.dat");
        }
      }
      decimal conta = 0;

      //controllo e filtro se sto importando 1 solo ordine con doppio click
      if (strIDOrdine != "")
      {
        DataView dv;
        dv = new DataView(dtPrestaShopOrd, "id = '" + strIDOrdine + "' ", "", DataViewRowState.CurrentRows);
        dgPSO.DataSource = dv;
      }

      foreach (DataGridViewRow dro in dgPSO.Rows)
      {
        conta++;
        toolProgress.Value = (int)(conta / dgPSO.Rows.Count * 100);

        System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
        OrderFactory orderFactory = new OrderFactory(edUrl.Text, edApiKey.Text, "");
        //toolProgress.Value = 20;

        //leggo l'ordine sulla riga attuale della griglia
        Dictionary<string, string> spFilterO = new Dictionary<string, string>();
        spFilterO.Add("current_state", edStatoInCorso.Text);
        spFilterO.Add("id", dro.Cells["id"].Value.ToString());
        List<order> orders = orderFactory.GetByFilter(spFilterO, "", "1000"); // All();

        if (orders != null)
        {
          SqlConnection connection = new SqlConnection(edConnTrans.Text);
          connection.Open();

          foreach (order o in orders)
          {
            bool bOk = true;

            string sCustomerId = "";
            string sDestDivId = "";
            string sFattDivId = "";
            //leggo
            //se NON importa anagra leggo il customer id da prestashop e lo confronto con an_contox di cube e se non c'è inserisco anagrax da account che è già verificato
            //es. margom
            string sDescr1a = "";
            string sDescr2a = "";
            string sCoga = "";
            string sNoma = "";
            string sTela = "";
            string sTelb = "";
            string sNotea = "";
            string sDatNasc = "";
            string sSesso = "";
            string sPiVA = "";
            string sEmail = "";

            string sIndir = "";
            string sCap = "";
            string sCitta = "";

            string sNazione = "I";
            string sProv = "";

            string sDtIns = "";

            int nVersX = 1;
            bool bInserisciNuovo = false;

            sDtIns = DateTime.Now.ToString("yyyyMMdd hh:mm");
            SqlCommand command = connection.CreateCommand();
            if (!ckImpAnagra.Checked)
            {
              // NON LO FA SE SELEZIONATO FA ELSE
              //
              //metto in join i clienti in modo da cercare se effettivamente in cube il cliente c'è, se c'è prendo quello con la an_versx più alta, atrimenti inserisco
              bInserisciNuovo = false;
              nVersX = 1;
              strSql = "select clienti.an_conto as codcube, anagrax.* ";
              strSql += "from anagrax ";
              strSql += "left join clienti on clienti.codditt = anagrax.codditt and clienti.an_conto = anagrax.an_conto ";
              strSql += "and clienti.an_contoweb = anagrax.an_contox ";
              strSql += " where ";

              if (ckAPE.Checked)
              {
                sCustomerId = o.id_customer.ToString();
                //cerco APE 
                DataRow[] drA = dtPrestaShopCli.Select("id = " + sCustomerId + "");
                if (drA.Length > 0)
                  sCustomerId = drA[0]["APE"].ToString();
                else
                  sCustomerId = o.id_customer.ToString();
              }
              else
              {
                sCustomerId = o.id_customer.ToString();
              }
              //strSql += "anagrax.codditt ='" + edDitta.Text + "' and anagrax.an_contox = '" + sCustomerId + "' "; // "' and anagrax.an_versx = 1 ";
              strSql += "anagrax.codditt ='" + edDitta.Text + "' and anagrax.an_hhprestashop = '" + sCustomerId + "' "; // "' and anagrax.an_versx = 1 ";
              strSql += "order by anagrax.an_contox desc, anagrax.an_versx desc ";
              //strSql += "order by anagrax.an_contox desc,anagrax.an_versx desc ";
              DataTable dtAnagrax = Utils.ExecuteQuery(strSql, edConnTrans.Text);

              int nRows = 0;
              if (dtAnagrax != null)
                nRows = dtAnagrax.Rows.Count;

              if (nRows == 0)
              {
                bInserisciNuovo = true;
              }
              else
              {
                //controllo se il cliente in cube è stato cancellato ma esiste in prestashop
                if (dtAnagrax.Rows[0]["codcube"].ToString() == "")
                {
                  //caso stronzo: ho già importato in transito ma non sono ancora stati inseriti in cube, quindi di fatto c'è in transito e non in cube, lo inserisco
                  if (dtAnagrax.Rows[0]["an_impbus"].ToString() == "S")
                  {
                    nVersX = int.Parse(dtAnagrax.Rows[0]["an_versx"].ToString()) + 1; //sicuramente l'hanno cancellato da cube
                    bInserisciNuovo = true;
                  }
                  else
                  {
                    nVersX = int.Parse(dtAnagrax.Rows[0]["an_versx"].ToString()); //cancellato da cube, mai importato prima, lo riutilizzo
                    bInserisciNuovo = false;
                  }
                }
                else
                {
                  nVersX = int.Parse(dtAnagrax.Rows[0]["an_versx"].ToString());
                  bInserisciNuovo = false;
                }
              }

              string sCustomerIdVTE = sCustomerId.ToString();
              if (nRows > 0)
              {
                // sCustomerId diventa ACCXXXX_XXXXXX --> an_contox
                sCustomerIdVTE = dtAnagrax.Rows[0]["an_contox"].ToString();
              }


              if (bInserisciNuovo)
              {
                string sWhere = "";
                if (ckAPE.Checked)
                {
                  sWhere = "APE = '" + sCustomerId + "'";
                }
                else
                {
                  sWhere = "id = " + sCustomerId + "";
                }

                DataRow[] drA = dtPrestaShopCli.Select(sWhere);
                if (drA.Length > 0)
                {

                  //devo inserirlo in anagrax
                  sPiVA = drA[0]["siret"].ToString();
                  sEmail = drA[0]["email"].ToString();

                  sCoga = drA[0]["lastname"].ToString(); //.Replace("'", "''");
                  if (sCoga.Length > 30)
                    sCoga = sCoga.Substring(0, 30);

                  sNoma = drA[0]["firstname"].ToString(); //.Replace("'", "''");
                  if (sNoma.Length > 30)
                    sNoma = sNoma.Substring(0, 30);

                  sDescr1a = drA[0]["company"].ToString(); //.Replace("'", "''");
                  sDescr2a = "";

                  if (sDescr1a == "")
                    sDescr1a = (sCoga + " " + sNoma).Trim();

                  if (sDescr1a.Length > 50)
                  {
                    sDescr2a = sDescr1a.Substring(50, sDescr1a.Length - 50);
                    sDescr1a = sDescr1a.Substring(0, 50);
                  }

                  // CAMBIO LOGICHE INSERIMENTO PER VTE
                  if (sCustomerId == sCustomerIdVTE)
                    if (ckAPE.Checked)
                      sCustomerIdVTE = drA[0]["ape"].ToString();
                    else
                      sCustomerIdVTE = drA[0]["id"].ToString();


                  if (drA[0]["birthday"].ToString() != "0000-00-00")
                    sDatNasc = drA[0]["birthday"].ToString();
                  else
                    sDatNasc = "";

                  sSesso = "F";
                  if (drA[0]["id_gender"].ToString() == "1")
                    sSesso = "M";
                  strSql = "INSERT INTO anagrax (";
                  strSql += "codditt, an_contox, an_versx, an_dtins, an_descr1, an_descr2, an_cognome, an_nome, an_codfis, an_pariva, an_persfg, an_privato, an_email, an_datnasc, an_sesso  ";
                  strSql += ", an_indir, an_cap, an_citta, an_prov, an_stato, an_telef, an_cell ";
                  if (ckAPE.Checked)
                  {
                    strSql += ", an_conto, an_impbus ";
                  }
                  //se chkape, lo inserisco con an_conto e con an_stato = I importato
                  strSql += ", an_hhprestashop) values (";
                  strSql += "'" + edDitta.Text + "', ";
                  //if (ckAPE.Checked)
                  //  strSql += "'" + drA[0]["ape"].ToString() + "', ";
                  //else
                  //  strSql += "'" + drA[0]["id"].ToString() + "', ";

                  strSql += "'" + sCustomerIdVTE.ToString() + "', ";

                  //strSql += "" + "1" + ", ";
                  strSql += "" + nVersX.ToString() + ", ";
                  strSql += "'" + sDtIns + "', ";
                  strSql += "'" + sDescr1a.ToUpper().Replace("'", "''") + "', ";
                  strSql += "'" + sDescr2a.ToUpper().Replace("'", "''") + "', ";

                  strSql += "'" + sCoga.ToUpper().Replace("'", "''") + "', ";
                  strSql += "'" + sNoma.ToUpper().Replace("'", "''") + "', ";
                  long v = 0;
                  if (long.TryParse(sPiVA, out v))
                  {
                    strSql += "'" + sPiVA.ToUpper().Replace("'", "''") + "', ";
                    strSql += "'" + sPiVA.ToUpper().Replace("'", "''") + "', ";
                    strSql += "'G',";
                    strSql += "'N',";
                  }
                  else
                  {
                    strSql += "'" + sPiVA.ToUpper().Replace("'", "''") + "', ";
                    strSql += "'', ";
                    strSql += "'F',";
                    strSql += "'S',";
                  }
                  strSql += "'" + sEmail.Replace("'", "''") + "', ";
                  strSql += "'" + sDatNasc + "', ";
                  strSql += "'" + sSesso + "', ";
                  strSql += "'" + sIndir.Replace("'", "''") + "', ";
                  strSql += "'" + sCap + "', ";
                  strSql += "'" + sCitta.Replace("'", "''") + "', ";
                  strSql += "'" + sProv.Replace("'", "''") + "', ";
                  strSql += "'" + sNazione.Replace("'", "''") + "', ";
                  strSql += "'" + sTela + "', ";
                  strSql += "'" + sTelb + "' ";
                  if (ckAPE.Checked)
                  {
                    strSql += ", " + sCustomerId + " ";
                    strSql += ", 'S' ";
                  }
                  strSql += ", " + sCustomerIdVTE + " ";
                  strSql += ") ";
                  Utils.ExecuteNonQuery(strSql, edConnTrans.Text);
                }
                else
                {
                  //se non c'è in questa modalità lo inseriscon con gli stessi dati...
                }
              }
              else
              {
                //niente... c'è già sull'ordine 
              }
              //cerco la destinazione per destdivx
              DataRow[] drAdd = dtPrestaShopCliDest.Select("id_customer = " + o.id_customer + " and id = " + o.id_address_delivery);

              sDestDivId = "";
              //almeno uno dovrebbe esserci sempre. e invece no! 08/02/2021
              if (drAdd.Length > 0)
              {
                sDestDivId = drAdd[0]["id"].ToString();
                strSql = "select * from destdivx where ";
                strSql += "codditt ='" + edDitta.Text + "' and dd_contox = '" + sCustomerId + "' and dd_versx = " + nVersX.ToString() + " and dd_coddestx = '" + sDestDivId + "'";
                DataTable dtDestvivx = Utils.ExecuteQuery(strSql, edConnTrans.Text);

                if (dtDestvivx.Rows.Count == 0)
                {
                  //lo inserisco
                  DataRow[] drStato = dtPrestaShopCountries.Select("id = " + drAdd[0]["id_country"].ToString());
                  if (drStato.Length > 0)
                  {
                    sNazione = drStato[0]["iso_code"].ToString();
                    DataRow[] drProv = dtPrestaShopStates.Select("id_country = " + drAdd[0]["id_country"] + " and id = " + drAdd[0]["id_state"].ToString());
                    if (drProv.Length > 0)
                      sProv = drProv[0]["iso_code"].ToString();

                    DataRow[] drNaz = dtNazioni.Select("tb_siglaiso ='" + sNazione + "'");
                    if (drNaz.Length > 0)
                      sNazione = drNaz[0]["tb_codstat"].ToString();

                  }

                  sNotea = "";
                  sTela = drAdd[0]["phone"].ToString();
                  if (sTela.Length > 18)
                  {
                    sTela = sTela.Substring(0, 18);
                    sNotea = drAdd[0]["phone"].ToString();
                  }
                  //sDescr1 = drAdd["address1"].ToString().Replace("'", "''") + " " + drAdd["address2"].ToString().Replace("'", "''");
                  sDescr1a = drAdd[0]["address1"].ToString() + " " + drAdd[0]["address2"].ToString();
                  if (sDescr1a.Length > 70)
                  {
                    sDescr1a = sDescr1a.Substring(0, 70).Trim(); //indirizzo
                  }

                  sDescr2a = drAdd[0]["alias"].ToString(); //.Replace("'", "''");
                  if (sDescr2a.Length > 15)
                  {
                    sDescr2a = sDescr2a.Substring(0, 15).Trim(); //dd_coddest
                  }

                  sCoga = drAdd[0]["lastname"].ToString(); //.Replace("'", "''");
                  if (sCoga.Length > 50)
                    sCoga = sCoga.Substring(0, 50); //nomdest

                  sNoma = drAdd[0]["firstname"].ToString(); //.Replace("'", "''");
                  if (sNoma.Length > 50)
                    sNoma = sNoma.Substring(0, 50); //nomedest2

                  strSql = "INSERT INTO destdivx (";
                  strSql += "codditt, dd_contox, dd_versx, dd_contoversx, dd_coddestx, dd_dtins, dd_nomdest, dd_nomdest2, ";
                  strSql += "dd_inddest, dd_capdest, dd_locdest, dd_telef, dd_note, dd_prodest, dd_stato  ";
                  strSql += ") values (";
                  strSql += "'" + edDitta.Text + "', ";
                  strSql += "'" + sCustomerId + "', ";
                  //strSql += "1, ";
                  //strSql += "1, ";
                  strSql += nVersX.ToString() + ", ";
                  strSql += nVersX.ToString() + ", ";

                  strSql += "'" + sDestDivId + "', ";
                  //strSql += "'" + sDescr2a.Replace("'", "''") + "', ";
                  strSql += "'" + sDtIns + "', ";
                  strSql += "'" + sCoga.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sNoma.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sDescr1a.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + drAdd[0]["postcode"].ToString() + "', ";
                  strSql += "'" + drAdd[0]["city"].ToString().Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sTela + "', ";
                  strSql += "'" + sNotea + "', ";
                  strSql += "'" + sProv + "', ";
                  strSql += "'" + sNazione + "' ";

                  strSql += ")";

                  Utils.ExecuteNonQuery(strSql, edConnTrans.Text);

                }
                else
                {
                  //niente
                }
              }
              else
              {
                bOk = false;
                if (!bCommand)
                  MessageBox.Show("Errore: Indirizzo mancante: " + sDestDivId.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                else
                {
                  string sErr = "";

                  sErr = "Elabora ordini 17 - " + o.reference.ToString() + " " + DateTime.Now.ToString("yyyy -MM-dd HH:mm:ss") + "\r\n";
                  sErr += "Errore: indirizzo mancant - " + sDestDivId.ToString() + "\r\n";
                  sErr += "---------------------------------------------\r\n";

                  Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
                }
              }


            }
            else
            {
              sCustomerId = o.id_customer.ToString();
              DataRow[] drA = dtPrestaShopCli.Select("id = " + sCustomerId + "");

              //qui si scatena l'inferno dei controlli :->
              DataRow[] drAddInvoice = dtPrestaShopCliDest.Select("id_customer = " + o.id_customer.ToString() + " and id = " + o.id_address_invoice);
              //ci deve essere per forza.
              if (drAddInvoice.Length > 0)
              {

                sPiVA = drAddInvoice[0]["vat_number"].ToString();
                sEmail = drA[0]["email"].ToString(); // drAddInvoice[0]["email"].ToString();
                sSesso = "M";

                sCoga = drAddInvoice[0]["lastname"].ToString(); //.Replace("'", "''");
                if (sCoga.Length > 30)
                  sCoga = sCoga.Substring(0, 30);

                sNoma = drAddInvoice[0]["firstname"].ToString(); //.Replace("'", "''");
                if (sNoma.Length > 30)
                  sNoma = sNoma.Substring(0, 30);

                sDescr1a = drAddInvoice[0]["company"].ToString(); //.Replace("'", "''");
                sDescr2a = "";

                if (sDescr1a == "")
                {
                  sDescr1a = (sCoga + " " + sNoma).Trim();
                  //sDescr1a = sDescr1a.Replace("'", "''");
                }

                if (sDescr1a.Length > 50)
                {
                  sDescr2a = sDescr1a.Substring(50, sDescr1a.Length - 50);
                  sDescr1a = sDescr1a.Substring(0, 50);
                }

                string sCF = drAddInvoice[0]["dni"].ToString();

                //gestisco qui vat_number = partita iva, dni = codice fiscale, persona F/G e Privato S/N
                string sPRIV = "S";
                if (sPiVA != "")
                {
                  sPRIV = "N";
                }

                string sPFG = "F";
                if (sCF != "")
                {
                  long v = 0;
                  if (long.TryParse(sCF, out v))
                  {
                    sPFG = "G";
                  }
                  else
                  {
                    sPFG = "F";
                  }
                }
                else
                {
                  sPFG = "G";
                }

                if (sPiVA == "" && sCF == "")
                {
                  sPRIV = "S";
                  sPFG = "F";
                }
                long v1 = 0;
                if (!long.TryParse(sPiVA, out v1))
                {
                  sPiVA = "";
                  sPRIV = "S";
                  sPFG = "F";
                }

                DataRow[] drStato = dtPrestaShopCountries.Select("id = " + drAddInvoice[0]["id_country"].ToString());
                if (drStato.Length > 0)
                {
                  sNazione = drStato[0]["iso_code"].ToString();
                  DataRow[] drProv = dtPrestaShopStates.Select("id_country = " + drAddInvoice[0]["id_country"] + " and id = " + drAddInvoice[0]["id_state"].ToString());
                  if (drProv.Length > 0)
                    sProv = drProv[0]["iso_code"].ToString();

                  DataRow[] drNaz = dtNazioni.Select("tb_siglaiso ='" + sNazione + "'");
                  if (drNaz.Length > 0)
                    sNazione = drNaz[0]["tb_codstat"].ToString();

                }

                sNotea = "";
                sTela = drAddInvoice[0]["phone"].ToString();
                if (sTela.Length > 18)
                {
                  sTela = sTela.Substring(0, 18);
                  sNotea = drAddInvoice[0]["phone"].ToString();
                }
                sTelb = drAddInvoice[0]["phone_mobile"].ToString();
                if (sTelb.Length > 18)
                {
                  sTelb = sTela.Substring(0, 18);
                }

                //sDescr1 = drAdd["address1"].ToString().Replace("'", "''") + " " + drAdd["address2"].ToString().Replace("'", "''");
                sIndir = drAddInvoice[0]["address1"].ToString() + " " + drAddInvoice[0]["address2"].ToString();
                //sIndir = sIndir.Trim().Replace("'", "''");
                if (sIndir.Length > 70)
                {
                  sIndir = sIndir.Substring(0, 70); //indirizzo
                }

                sCitta = drAddInvoice[0]["city"].ToString(); //.Replace("'", "''"); //50
                if (sCitta.Length > 50)
                {
                  sCitta = sCitta.Substring(0, 50).Trim();
                }
                sCap = drAddInvoice[0]["postcode"].ToString(); //10
                if (sCap.Length > 10)
                {
                  sCap = sCap.Substring(0, 10).Trim();
                }
                //Ho letto tutti i dati possibili da account e indirizzo si fatturazione.
                //cerco in anagrax + clienti, se non c'è inserisco, perché potrebbe esserci in anagrax, ma non in "anagra di cube" perché l'hanno cancellato

                // GTS -- Qui fa controlli incrociati su Cube e su anagrax

                strSql = "SELECT clienti.an_conto as codcube, anagrax.* from anagrax ";
                strSql += "left join clienti on clienti.codditt= anagrax.codditt and clienti.an_conto = anagrax.an_conto and clienti.an_contoweb = anagrax.an_contox ";

                strSql += "where anagrax.codditt = '" + edDitta.Text + "' and ";
                //strSql += "an_versx = 1 and ";
                strSql += "anagrax.an_descr1 = '" + sDescr1a.Replace("'", "''").ToUpper() + "' and ";
                strSql += "anagrax.an_descr2 ='" + sDescr2a.Replace("'", "''").ToUpper() + "' and ";

                strSql += "anagrax.an_cognome ='" + sCoga.Replace("'", "''").ToUpper() + "' and ";
                strSql += "anagrax.an_nome = '" + sNoma.Replace("'", "''").ToUpper() + "' and ";
                strSql += "anagrax.an_codfis = '" + sCF.Replace("'", "''").ToUpper() + "' and ";
                strSql += "anagrax.an_pariva = '" + sPiVA.Replace("'", "''") + "' and ";
                strSql += "anagrax.an_persfg = '" + sPFG.Replace("'", "''") + "' and ";
                strSql += "anagrax.an_privato = '" + sPRIV.Replace("'", "''") + "' and ";
                strSql += "anagrax.an_email = '" + sEmail.Replace("'", "''") + "' and ";
                strSql += "anagrax.an_datnasc = '" + sDatNasc + "' and ";
                //strSql += "anagrax.an_sesso = '" + sSesso + "' AND ";
                // NO CONTROLLO sSesso
                strSql += "anagrax.an_indir = '" + sIndir.Replace("'", "''").ToUpper() + "' and ";
                strSql += "anagrax.an_cap = '" + sCap.Replace("'", "''").ToUpper() + "' and ";
                strSql += "anagrax.an_citta = '" + sCitta.Replace("'", "''").ToUpper() + "' and ";
                strSql += "anagrax.an_prov = '" + sProv.Replace("'", "''").ToUpper() + "' and ";
                strSql += "anagrax.an_stato = '" + sNazione.Replace("'", "''") + "' and ";
                strSql += "anagrax.an_telef = '" + sTela.Replace("'", "''") + "' and ";
                strSql += "anagrax.an_cell = '" + sTela.Replace("'", "''") + "' ";
                strSql += "order by anagrax.an_contox desc,anagrax.an_versx desc ";

                DataTable dtAnagrax = new DataTable();
                DataTable dtDestdivx = new DataTable();
                dtAnagrax = Utils.ExecuteQuery(strSql, edConnTrans.Text);
                bInserisciNuovo = false;
                nVersX = 1;
                int nRows = dtAnagrax.Rows.Count;

                if (nRows == 0)
                {
                  bInserisciNuovo = true;
                }
                else
                {
                  //controllo se il cliente in cube è stato cancellato ma esiste in prestashop
                  if (dtAnagrax.Rows[0]["codcube"].ToString() == "")
                  {
                    //if (dtAnagrax.Rows[0]["an_conto"].ToString() == "0" || dtAnagrax.Rows[0]["an_conto"].ToString() == "")
                    //{                      
                    //  nVersX = int.Parse(dtAnagrax.Rows[0]["an_versx"].ToString()) + 1;
                    //  bInserisciNuovo = true;
                    //}
                    //else
                    //{
                    //caso stronzo: ho già importato in transito ma non sono ancora stati inseriti in cube, quindi di fatto c'è in transito e non in cube, lo inserisco
                    if (dtAnagrax.Rows[0]["an_impbus"].ToString() == "S")
                    {
                      nVersX = int.Parse(dtAnagrax.Rows[0]["an_versx"].ToString()) + 1; //sicuramente l'hanno cancellato da cube
                      bInserisciNuovo = true;
                    }
                    else
                    {
                      nVersX = int.Parse(dtAnagrax.Rows[0]["an_versx"].ToString()); //cancellato da cube, mai importato prima, lo riutilizzo
                      bInserisciNuovo = false;
                    }
                    //}
                  }
                  else
                  {
                    nVersX = int.Parse(dtAnagrax.Rows[0]["an_versx"].ToString());
                    bInserisciNuovo = false;
                  }
                }

                //if (dtAnagrax.Rows.Count == 0)
                if (bInserisciNuovo)
                {
                  //non c'è lo inserisco
                  //prendo il max


                  strSql = "SELECT isnull(max(cast( an_contox as int)),0) from anagrax where isnumeric(an_contox) = 1 and ";
                  strSql += "codditt = '" + edDitta.Text + "'";
                  dtAnagrax = Utils.ExecuteQuery(strSql, edConnTrans.Text);

                  // HERE - GTS 4/12
                  sCustomerId = (int.Parse(dtAnagrax.Rows[0][0].ToString()) + 1).ToString();

                  //inserisco
                  strSql = "INSERT INTO anagrax (";
                  strSql += "codditt, an_contox, an_versx, an_dtins, an_descr1, an_descr2, an_cognome, an_nome, an_codfis, an_pariva, an_persfg, an_privato, an_email, an_datnasc, an_sesso  ";
                  strSql += ", an_indir, an_cap, an_citta, an_prov, an_stato, an_telef, an_cell, an_hhprestashop ";
                  strSql += ") values (";

                  strSql += "'" + edDitta.Text + "', ";

                  strSql += "'" + sCustomerId + "', ";

                  //strSql += " 1, ";
                  strSql += nVersX.ToString() + ", ";

                  strSql += "'" + sDtIns + "', ";
                  strSql += "'" + sDescr1a.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sDescr2a.Replace("'", "''").ToUpper() + "', ";

                  strSql += "'" + sCoga.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sNoma.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sCF.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sPiVA.Replace("'", "''") + "', ";
                  strSql += "'" + sPFG.Replace("'", "''") + "', ";
                  strSql += "'" + sPRIV.Replace("'", "''") + "', ";
                  strSql += "'" + sEmail.Replace("'", "''") + "', ";
                  strSql += "'" + sDatNasc + "', ";
                  strSql += "'" + sSesso + "', ";
                  strSql += "'" + sIndir.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sCap.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sCitta.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sProv.Replace("'", "''").ToUpper() + "', ";
                  strSql += "'" + sNazione.Replace("'", "''") + "', ";
                  strSql += "'" + sTela.Replace("'", "''") + "', ";
                  strSql += "'" + sTela.Replace("'", "''") + "', ";
                  strSql += "'" + sCustomerId.ToString() + "' ";
                  strSql += ")";

                  command.CommandText = strSql;
                  command.ExecuteNonQuery();

                }
                else
                {
                  //c'è, prendo l'id
                  sCustomerId = dtAnagrax.Rows[0]["an_contox"].ToString();
                }

                DataRow[] drAddDest = dtPrestaShopCliDest.Select("id_customer = " + o.id_customer.ToString() + " and id = " + o.id_address_delivery);
                //ci deve essere per forza.
                if (drAddDest.Length > 0)
                {
                  //lo cerco con tutti gli altri dati su destdivx                  

                  sCoga = drAddDest[0]["lastname"].ToString(); //.Replace("'", "''");
                  if (sCoga.Length > 30)
                    sCoga = sCoga.Substring(0, 30);

                  sNoma = drAddDest[0]["firstname"].ToString(); //.Replace("'", "''");
                  if (sNoma.Length > 30)
                    sNoma = sNoma.Substring(0, 30);

                  sDescr1a = drAddDest[0]["company"].ToString(); //.Replace("'", "''");
                  sDescr2a = "";

                  if (sDescr1a == "")
                  {
                    sDescr1a = (sCoga + " " + sNoma).Trim();
                    //sDescr1a = sDescr1a.Replace("'", "''");
                  }

                  if (sDescr1a.Length > 50)
                  {
                    sDescr2a = sDescr1a.Substring(50, sDescr1a.Length - 50);
                    sDescr1a = sDescr1a.Substring(0, 50);
                  }


                  DataRow[] drStat1 = dtPrestaShopCountries.Select("id = " + drAddDest[0]["id_country"].ToString());
                  if (drStat1.Length > 0)
                  {
                    sNazione = drStat1[0]["iso_code"].ToString();
                    DataRow[] drProv = dtPrestaShopStates.Select("id_country = " + drAddDest[0]["id_country"] + " and id = " + drAddDest[0]["id_state"].ToString());
                    if (drProv.Length > 0)
                      sProv = drProv[0]["iso_code"].ToString();

                    DataRow[] drNaz = dtNazioni.Select("tb_siglaiso ='" + sNazione + "'");
                    if (drNaz.Length > 0)
                      sNazione = drNaz[0]["tb_codstat"].ToString();

                  }

                  sNotea = "";
                  sTela = drAddDest[0]["phone"].ToString();
                  if (sTela.Length > 18)
                  {
                    sTela = sTela.Substring(0, 18);
                    sNotea = drAddDest[0]["phone"].ToString();
                  }
                  sTelb = drAddDest[0]["phone_mobile"].ToString();
                  if (sTelb.Length > 18)
                  {
                    sTelb = sTela.Substring(0, 18);
                  }

                  //sDescr1 = drAdd["address1"].ToString().Replace("'", "''") + " " + drAdd["address2"].ToString().Replace("'", "''");
                  sIndir = drAddDest[0]["address1"].ToString() + " " + drAddDest[0]["address2"].ToString();
                  //sIndir = sIndir.Trim().Replace("'", "''");
                  if (sIndir.Length > 70)
                  {
                    sIndir = sIndir.Substring(0, 70); //indirizzo
                  }

                  sCitta = drAddDest[0]["city"].ToString(); //.Replace("'", "''"); //50
                  if (sCitta.Length > 50)
                  {
                    sCitta = sCitta.Substring(0, 50).Trim();
                  }
                  sCap = drAddDest[0]["postcode"].ToString(); //10
                  if (sCap.Length > 10)
                  {
                    sCap = sCap.Substring(0, 10).Trim();
                  }

                  strSql = "select * from destdivx where ";
                  strSql += "codditt ='" + edDitta.Text + "' and dd_contox = '" + sCustomerId + "' and dd_versx = " + nVersX.ToString() + " and ";
                  strSql += "dd_nomdest = '" + sCoga.Replace("'", "''") + "' and ";
                  strSql += "dd_nomdest2 = '" + sNoma.Replace("'", "''") + "' and ";
                  strSql += "dd_inddest = '" + sIndir.Replace("'", "''") + "' and ";
                  strSql += "dd_capdest = '" + sCap.Replace("'", "''") + "' and ";
                  strSql += "dd_locdest = '" + sCitta.Replace("'", "''") + "' and ";
                  strSql += "dd_telef = '" + sTela + "' and ";
                  strSql += "dd_note = '" + sNotea + "' and ";
                  strSql += "dd_prodest = '" + sProv.Replace("'", "''") + "' and ";
                  strSql += "dd_stato = '" + sNazione + "' ";

                  DataTable dtDestvivx = Utils.ExecuteQuery(strSql, edConnTrans.Text);

                  if (dtDestvivx.Rows.Count == 0)
                  {
                    //strSql = "SELECT isnull(max(cast(an_contox as int)),0) from anagrax where isnumeric(an_contox) = 1 and ";
                    strSql = "SELECT isnull(max(cast(dd_coddestx as VARCHAR)),0) from destdivx where isnumeric(dd_coddestx) = 1 and ";
                    strSql += "codditt = '" + edDitta.Text + "'";
                    dtDestdivx = Utils.ExecuteQuery(strSql, edConnTrans.Text);
                    sDestDivId = (int.Parse(dtDestdivx.Rows[0][0].ToString()) + 1).ToString();

                    //inserisco
                    strSql = "INSERT INTO destdivx (";
                    strSql += "codditt, dd_contox, dd_versx, dd_contoversx, dd_coddestx, dd_dtins, dd_nomdest, dd_nomdest2, ";
                    strSql += "dd_inddest, dd_capdest, dd_locdest, dd_telef, dd_note, dd_prodest, dd_stato  ";
                    strSql += ") values (";
                    strSql += "'" + edDitta.Text + "', ";
                    strSql += "'" + sCustomerId + "', ";
                    //strSql += "1, ";
                    //strSql += "1, ";
                    strSql += nVersX.ToString() + ", ";
                    strSql += nVersX.ToString() + ", ";
                    strSql += "'" + sDestDivId + "', ";
                    //strSql += "'" + sDescr2a.Replace("'", "''") + "', ";
                    strSql += "'" + sDtIns + "', ";
                    strSql += "'" + sCoga.Replace("'", "''").ToUpper() + "', ";
                    strSql += "'" + sNoma.Replace("'", "''").ToUpper() + "', ";
                    strSql += "'" + sIndir.Replace("'", "''").ToUpper() + "', ";
                    strSql += "'" + sCap.Replace("'", "''").ToUpper() + "', ";
                    strSql += "'" + sCitta.Replace("'", "''").ToUpper() + "', ";
                    strSql += "'" + sTela.Replace("'", "''") + "', ";
                    strSql += "'" + sNotea.Replace("'", "''") + "', ";
                    strSql += "'" + sProv.Replace("'", "''") + "', ";
                    strSql += "'" + sNazione + "' ";
                    strSql += ")";

                    Utils.ExecuteNonQuery(strSql, edConnTrans.Text);

                  }
                  else
                  {
                    sDestDivId = dtDestvivx.Rows[0]["dd_coddestx"].ToString();
                  }
                }

              }
              else
              {
                bOk = false;
                if (!bCommand)
                  MessageBox.Show("Errore: Indirizzo mancante: " + o.id_address_invoice.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                else
                {
                  string sErr = "";

                  sErr = "Elabora ordini 17 - " + o.reference.ToString() + " " + DateTime.Now.ToString("yyyy -MM-dd HH:mm:ss") + "\r\n";
                  sErr += "Errore: indirizzo mancante - " + o.id_address_invoice.ToString() + "\r\n";
                  sErr += "---------------------------------------------\r\n";

                  Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
                }
              }

            }

            if (bOk)
            {
              //inserito cliente e destinazione, procedo con l'ordine.

              SqlCommand commandT = connection.CreateCommand();
              SqlTransaction transaction;
              transaction = connection.BeginTransaction("SampleTransaction_" + o.reference);

              commandT.Connection = connection;
              commandT.Transaction = transaction;

              try
              {
                //GTS ins ordine
                strSql = "INSERT INTO testordx (";
                strSql += "codditt, td_numordx, td_versx, td_contox, td_dtins, td_datord, td_codpaga, td_coddestx, td_tipork, td_anno, ";
                //strSql += "td_seriex, td_tipobf, ";
                strSql += "td_speacc, td_datcons, td_pagato, td_scorpo  ";
                strSql += ") values (";
                strSql += "'" + edDitta.Text + "', ";
                strSql += "'" + o.reference + "', ";
                //strSql += "1, ";
                strSql += nVersX.ToString() + ", ";
                //strSql += "" + dtAnagra.Select("an_contoweb='" + o.id_customer.ToString() + "'")[0]["an_conto"].ToString() + ",";
                strSql += "'" + sCustomerId + "',";

                strSql += "GETDATE(),";
                string sDatOrd = o.date_add;

                //strSql += "" + dtAnagra.Select("an_contoweb='" + o.id_customer.ToString() + "'")[0]["an_codpag"].ToString() + " ";
                if (isTabPagON)
                {


                  string sPag = "0";
                  try
                  {
                    sPag = dataSetPag.Tables[0].Select("payment='" + o.payment.ToString() + "'")[0]["td_codpaga"].ToString();
                    if (dataSetPag.Tables[0].Select("payment='" + o.payment.ToString() + "'")[0]["datetoday"].ToString() == "S")
                    {
                      sDatOrd = DateTime.Now.ToString("yyyy-MM-dd hh:mm:ss");
                    }
                  }
                  catch (Exception ex)
                  {
                    //niente, vuol che non l'ho trovato e va bene 0, poi lo gestiranno loro
                  }

                  if (sPag == "")
                    sPag = "0";

                  strSql += "'" + sDatOrd + "', ";
                  strSql += "" + sPag + ", ";

                }
                else
                {
                  strSql += "'" + sDatOrd + "', ";
                  strSql += "" + dtPrestaShopCli.Select("id=" + o.id_customer.ToString() + "")[0]["website"].ToString() + ", ";
                }


                strSql += "" + sDestDivId + ", ";
                strSql += "'R', ";

                //strSql += "" + Convert.ToDateTime(o.date_add).Year.ToString() + ", ";
                strSql += "" + Convert.ToDateTime(sDatOrd).Year.ToString() + ", ";

                //SpesePiedeIvateDbTra  se = -1 allora vanno ivate
                if (edSpeseCorpo.Text == "")
                {
                  strSql += "" + o.total_shipping_tax_incl.ToString().Replace(",", ".") + ", ";
                }
                else
                {
                  strSql += "0, ";
                }


                //strSql += "" + o.total_shipping_tax_excl.ToString().Replace(",", ".") + " ";

                //strSql += "'" + o.date_add + "', "; //data consegna per genium
                strSql += "'" + sDatOrd + "', "; //data consegna per genium

                if (ckPagato.Checked)
                  strSql += " " + o.total_paid.ToString("#0.00").Replace(",", ".") + ", "; //per pagato //da parametro
                else
                  strSql += " 0, "; //per pagato //da parametro

                if (ckScorporo.Checked)
                  strSql += " 'S' "; //per scorporo IVA
                else
                  strSql += " 'N' "; //per pagato //da parametro

                strSql += ")";
                commandT.CommandText = strSql;
                commandT.ExecuteNonQuery();

                int iRiga = 1;

                foreach (order_row or in o.associations.order_rows)
                {

                  // VALIDAZIONE KIT ANALITICO - 29/10/2025
                  bool IsKitAnalitico = false;
                  IsKitAnalitico = Utils.CheckIsKitAnalitico(or.product_reference, edConnTrans.Text);
                  if (IsKitAnalitico)
                  {
                    or.unit_price_tax_incl = 0;
                    or.unit_price_tax_excl = 0;
                  }

                  strSql = "INSERT INTO movordx (";
                  strSql += "codditt, mo_numordx, mo_numordversx, mo_rigax, mo_codart, mo_quant, mo_prezzo, mo_valore, mo_dtins  ";
                  strSql += ") values (";
                  strSql += "'" + edDitta.Text + "', ";
                  strSql += "'" + o.reference + "', ";
                  //strSql += "1, ";
                  strSql += nVersX.ToString() + ", ";

                  strSql += iRiga.ToString() + ", ";
                  strSql += "'" + or.product_reference + "',";
                  strSql += or.product_quantity.ToString().Replace(",", ".") + ", ";

                  if (ckScorporo.Checked)
                  {
                    strSql += or.unit_price_tax_incl.ToString().Replace(",", ".") + ", ";
                    strSql += (or.product_quantity * or.unit_price_tax_incl).ToString().Replace(",", ".") + ", ";
                  }
                  else
                  {
                    strSql += or.unit_price_tax_excl.ToString().Replace(",", ".") + ", ";
                    strSql += (or.product_quantity * or.unit_price_tax_excl).ToString().Replace(",", ".") + ", ";
                  }

                  strSql += "'" + sDtIns + "' ";
                  strSql += ")";
                  commandT.CommandText = strSql;
                  commandT.ExecuteNonQuery();

                  iRiga++;

                }

                if (edSpeseCorpo.Text != "")
                {
                  strSql = "INSERT INTO movordx (";
                  strSql += "codditt, mo_numordx, mo_numordversx, mo_rigax, mo_codart, mo_quant, mo_prezzo, mo_valore, mo_dtins, mo_note  ";
                  strSql += ") values (";
                  strSql += "'" + edDitta.Text + "', ";
                  strSql += "'" + o.reference + "', ";
                  //strSql += "1, ";
                  strSql += nVersX.ToString() + ", ";

                  strSql += iRiga.ToString() + ", ";
                  strSql += "'" + edSpeseCorpo.Text + "',";
                  strSql += "1, ";

                  if (ckScorporo.Checked)
                  {
                    strSql += "" + o.total_shipping_tax_incl.ToString().Replace(",", ".") + ", ";
                    strSql += "" + o.total_shipping_tax_incl.ToString().Replace(",", ".") + ", ";
                  }
                  else
                  {
                    //strSql += or.unit_price_tax_excl.ToString().Replace(",", ".") + ", ";
                    strSql += "" + o.total_shipping_tax_excl.ToString().Replace(",", ".") + ", ";
                    strSql += "" + o.total_shipping_tax_excl.ToString().Replace(",", ".") + ", ";
                  }


                  strSql += "'" + sDtIns + "', ";
                  strSql += "'' ";
                  strSql += ")";
                  commandT.CommandText = strSql;
                  commandT.ExecuteNonQuery();
                  iRiga++;

                }

                if (o.total_discounts_tax_excl != 0)
                {
                  strSql = "INSERT INTO movordx (";
                  strSql += "codditt, mo_numordx, mo_numordversx, mo_rigax, mo_codart, mo_quant, mo_prezzo, mo_valore, mo_dtins, mo_note  ";
                  strSql += ") values (";
                  strSql += "'" + edDitta.Text + "', ";
                  strSql += "'" + o.reference + "', ";
                  //strSql += "1, ";
                  strSql += nVersX.ToString() + ", ";

                  strSql += iRiga.ToString() + ", ";
                  strSql += "'" + edArtSconto.Text + "',";
                  strSql += "1, ";

                  if (ckScorporo.Checked)
                  {
                    //strSql += or.unit_price_tax_incl.ToString().Replace(",", ".") + ", ";
                    strSql += "-" + o.total_discounts_tax_incl.ToString().Replace(",", ".") + ", ";
                    strSql += "-" + o.total_discounts_tax_incl.ToString().Replace(",", ".") + ", ";
                  }
                  else
                  {
                    //strSql += or.unit_price_tax_excl.ToString().Replace(",", ".") + ", ";
                    strSql += "-" + o.total_discounts_tax_excl.ToString().Replace(",", ".") + ", ";
                    strSql += "-" + o.total_discounts_tax_excl.ToString().Replace(",", ".") + ", ";
                  }


                  strSql += "'" + sDtIns + "', ";
                  strSql += "'Sconto a Voi riservato' ";
                  strSql += ")";
                  commandT.CommandText = strSql;
                  commandT.ExecuteNonQuery();
                  iRiga++;
                }

                transaction.Commit();
              }
              catch (Exception ex)
              {
                transaction.Rollback();
                //log
                bOk = false;
                if (!bCommand)
                  MessageBox.Show("Errore: " + ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                else
                {
                  string sErr = "";

                  sErr = "Elabora ordini 10 - " + o.reference.ToString() + " " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
                  sErr += "Errore: " + ex.Message.ToString() + "\r\n";
                  sErr += "---------------------------------------------\r\n";

                  Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
                }
              }

              if (bOk)
              {
                try
                {
                  o.current_state = long.Parse(edStatoChiuso.Text);
                  orderFactory.Update(o);
                }
                catch (Exception ex)
                {
                  if (!bCommand)
                    MessageBox.Show("Errore: " + ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
                  else
                  {
                    string sErr = "";

                    sErr = "Elabora ordini 20 - " + o.reference.ToString() + " " + DateTime.Now.ToString("yyyy -MM-dd HH:mm:ss") + "\r\n";
                    sErr += "Errore: " + ex.Message.ToString() + "\r\n";
                    sErr += "---------------------------------------------\r\n";

                    Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
                  }
                }

                //fine --- importo clienti e destinazioni
              }

              connection.Close();
            }
          }
        }

      }

      //ripristino griglia ordini
      dgPSO.DataSource = dtPrestaShopOrd;
      dgPSO.Refresh();

    }

    #region OLD
    //private void ElaboraOrdiniOld()
    //{
    //  bool isTabPagON = false;
    //  DataSet dataSetPag = new DataSet();
    //  DataTable dtNazioni = new DataTable();
    //  dtNazioni = Utils.ExecuteQuery("select tb_codstat, tb_siglaiso from tabstat where tb_isstato = 'S'", edConn.Text);

    //  string strSql = "";
    //  if (ckImpOrd.Checked)
    //  {

    //    //leggo se c'è il file delle tabelle dei pagamenti
    //    if (strXmlFiles.Length > 0)
    //    {
    //      //tabpagamenti.dat
    //      int index = cbTabelle.Items.IndexOf("tabpagamenti.dat");
    //      if (index > -1)
    //      {
    //        isTabPagON = true;
    //        dataSetPag.ReadXml(AppDomain.CurrentDomain.BaseDirectory + @"\tabpagamenti.dat");
    //      }
    //    }
    //    decimal conta = 0;

    //    if (strIDOrdine != "")
    //    {
    //      DataView dv;
    //      dv = new DataView(dtPrestaShopOrd, "id = '" + strIDOrdine + "' ", "", DataViewRowState.CurrentRows);
    //      dgPSO.DataSource = dv;
    //    }

    //    //ordini per ultimi
    //    foreach (DataGridViewRow dro in dgPSO.Rows)
    //    {
    //      conta++;
    //      toolProgress.Value = (int)(conta / dgPSO.Rows.Count * 100);

    //      System.Net.ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; // Tls12;
    //      OrderFactory orderFactory = new OrderFactory(edUrl.Text, edApiKey.Text, "");
    //      //toolProgress.Value = 20;

    //      Dictionary<string, string> spFilterO = new Dictionary<string, string>();
    //      spFilterO.Add("current_state", edStatoInCorso.Text);
    //      spFilterO.Add("id", dro.Cells["id"].Value.ToString());
    //      List<order> orders = orderFactory.GetByFilter(spFilterO, "", "1000"); // All();
    //      if (orders != null)
    //      {

    //        SqlConnection connection = new SqlConnection(edConnTrans.Text);
    //        connection.Open();

    //        foreach (order o in orders)
    //        {
    //          bool bOk = true;

    //          SqlCommand command = connection.CreateCommand();
    //          SqlTransaction transaction;
    //          transaction = connection.BeginTransaction("SampleTransaction_" + o.reference);

    //          command.Connection = connection;
    //          command.Transaction = transaction;

    //          try
    //          {
    //            string sDtIns = "";
    //            sDtIns = DateTime.Now.ToString("yyyyMMdd hh:mm");

    //            strSql = "INSERT INTO testordx (";
    //            strSql += "codditt, td_numordx, td_versx, td_contox, td_dtins, td_datord, td_codpaga, td_coddestx, td_tipork, td_anno, ";
    //            //strSql += "td_seriex, td_tipobf, ";
    //            strSql += "td_speacc  ";
    //            strSql += ") values (";
    //            strSql += "'" + edDitta.Text + "', ";
    //            strSql += "'" + o.reference + "', ";
    //            strSql += "1, ";
    //            //strSql += "" + dtAnagra.Select("an_contoweb='" + o.id_customer.ToString() + "'")[0]["an_conto"].ToString() + ",";
    //            strSql += "'" + o.id_customer.ToString() + "',";

    //            strSql += "'" + sDtIns + "', ";
    //            strSql += "'" + o.date_add + "', ";
    //            //strSql += "" + dtAnagra.Select("an_contoweb='" + o.id_customer.ToString() + "'")[0]["an_codpag"].ToString() + " ";
    //            if (isTabPagON)
    //            {
    //              string sPag = "0";
    //              try
    //              {
    //                sPag = dataSetPag.Tables[0].Select("payment='" + o.payment.ToString() + "'")[0]["td_codpaga"].ToString();
    //              }
    //              catch (Exception ex)
    //              {
    //                //niente, vuol che non l'ho trovato e va bene 0, poi lo gestiranno loro
    //              }

    //              if (sPag == "")
    //                sPag = "0";
    //              strSql += "" + sPag + ", ";

    //            }
    //            else
    //            {
    //              strSql += "" + dtPrestaShopCli.Select("id=" + o.id_customer.ToString() + "")[0]["website"].ToString() + ", ";
    //            }
    //            strSql += "" + o.id_address_delivery + ", ";
    //            strSql += "'R', ";
    //            strSql += "" + Convert.ToDateTime(o.date_add).Year.ToString() + ", ";

    //            //if (edSerie.Text.Trim() == "")
    //            //  strSql += "' ', ";
    //            //else
    //            //  strSql += "'" + edSerie.Text + "', ";
    //            //strSql += "" + edTipoBF.Text + ", ";

    //            //SpesePiedeIvateDbTra  se = -1 allora vanno ivate
    //            strSql += "" + o.total_shipping_tax_incl.ToString().Replace(",", ".") + " ";
    //            //strSql += "" + o.total_shipping_tax_excl.ToString().Replace(",", ".") + " ";

    //            strSql += ")";
    //            command.CommandText = strSql;
    //            command.ExecuteNonQuery();

    //            int iRiga = 1;

    //            foreach (order_row or in o.associations.order_rows)
    //            {

    //              strSql = "INSERT INTO movordx (";
    //              strSql += "codditt, mo_numordx, mo_numordversx, mo_rigax, mo_codart, mo_quant, mo_prezzo, mo_valore, mo_dtins  ";
    //              strSql += ") values (";
    //              strSql += "'" + edDitta.Text + "', ";
    //              strSql += "'" + o.reference + "', ";
    //              strSql += "1, ";
    //              strSql += iRiga.ToString() + ", ";
    //              strSql += "'" + or.product_reference + "',";
    //              strSql += or.product_quantity.ToString().Replace(",", ".") + ", ";
    //              strSql += or.unit_price_tax_excl.ToString().Replace(",", ".") + ", ";
    //              strSql += (or.product_quantity * or.unit_price_tax_excl).ToString().Replace(",", ".") + ", ";
    //              strSql += "'" + sDtIns + "' ";
    //              strSql += ")";
    //              command.CommandText = strSql;
    //              command.ExecuteNonQuery();

    //              iRiga++;

    //            }

    //            transaction.Commit();
    //          }
    //          catch (Exception ex)
    //          {
    //            transaction.Rollback();
    //            //log
    //            bOk = false;
    //            if (!bCommand)
    //              MessageBox.Show("Errore: " + ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
    //            else
    //            {
    //              string sErr = "";

    //              sErr = "Elabora ordini 10 - " + o.reference.ToString() + " " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n";
    //              sErr += "Errore: " + ex.Message.ToString() + "\r\n";
    //              sErr += "---------------------------------------------\r\n";

    //              Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
    //            }
    //          }

    //          if (bOk)
    //          {
    //            try
    //            {
    //              o.current_state = long.Parse(edStatoChiuso.Text);
    //              orderFactory.Update(o);
    //            }
    //            catch (Exception ex)
    //            {
    //              if (!bCommand)
    //                MessageBox.Show("Errore: " + ex.Message.ToString(), Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Exclamation);
    //              else
    //              {
    //                string sErr = "";

    //                sErr = "Elabora ordini 20 - " + o.reference.ToString() + " " + DateTime.Now.ToString("yyyy -MM-dd HH:mm:ss") + "\r\n";
    //                sErr += "Errore: " + ex.Message.ToString() + "\r\n";
    //                sErr += "---------------------------------------------\r\n";

    //                Utils.WriteLog(sErr, AppDomain.CurrentDomain.BaseDirectory, edDitta.Text, strConnLog);
    //              }
    //            }
    //            //importo i clienti e le destinazioni
    //            //18/01/2021 - idati di anagrax devono essere presi sempre dall'indirizzo di fatturazione
    //            if (ckImpAnagra.Checked)
    //            {
    //              string sDescr1a = "";
    //              string sDescr2a = "";
    //              string sCoga = "";
    //              string sNoma = "";
    //              string sTela = "";
    //              string sTelb = "";
    //              string sNotea = "";
    //              string sDatNasc = "";
    //              string sSesso = "";
    //              string sPivaCodfisc = "";
    //              string sEmail = "";

    //              string sIndir = "";
    //              string sCap = "";
    //              string sCitta = "";

    //              string sNazione = "I";
    //              string sProv = "";

    //              strSql = "select * from anagrax where ";
    //              strSql += "codditt ='" + edDitta.Text + "' and an_contox = '" + o.id_customer + "' and an_versx = 1";
    //              DataTable dtAnagrax = Utils.ExecuteQuery(strSql, edConnTrans.Text);

    //              //confronta anagrax con clienti di PS
    //              foreach (DataRow drA in dtPrestaShopCli.Select("id = " + o.id_customer + ""))
    //              {
    //                //adesso verifico se sull'ordine c'è l'indirizzo di fatturazione.
    //                //Se c'è, lo sostituisco a quello dell'account
    //                //o.id_address_invoice
    //                string sDtIns = "";
    //                sDtIns = DateTime.Now.ToString("yyyyMMdd hh:mm");

    //                DataRow[] drAddInvoice = dtPrestaShopCliDest.Select("id_customer = " + o.id_customer.ToString() + " and id = " + o.id_address_invoice);
    //                if (drAddInvoice.Length == 0)
    //                {
    //                  sPivaCodfisc = drA["siret"].ToString();
    //                  sEmail = drA["email"].ToString();

    //                  sCoga = drA["lastname"].ToString(); //.Replace("'", "''");
    //                  if (sCoga.Length > 30)
    //                    sCoga = sCoga.Substring(0, 30);

    //                  sNoma = drA["firstname"].ToString(); //.Replace("'", "''");
    //                  if (sNoma.Length > 30)
    //                    sNoma = sNoma.Substring(0, 30);

    //                  sDescr1a = drA["company"].ToString(); //.Replace("'", "''");
    //                  sDescr2a = "";

    //                  if (sDescr1a == "")
    //                    sDescr1a = (sCoga + " " + sNoma).Trim();

    //                  if (sDescr1a.Length > 50)
    //                  {
    //                    sDescr2a = sDescr1a.Substring(50, sDescr1a.Length - 50);
    //                    sDescr1a = sDescr1a.Substring(0, 50);
    //                  }


    //                  if (drA["birthday"].ToString() != "0000-00-00")
    //                    sDatNasc = drA["birthday"].ToString();
    //                  else
    //                    sDatNasc = "";

    //                  sSesso = "F";
    //                  if (drA["id_gender"].ToString() == "1")
    //                    sSesso = "M";
    //                }
    //                else
    //                {
    //                  sPivaCodfisc = drAddInvoice[0]["vat_number"].ToString();
    //                  sEmail = drA["email"].ToString(); // drAddInvoice[0]["email"].ToString();
    //                  sSesso = "M";

    //                  sCoga = drAddInvoice[0]["lastname"].ToString(); //.Replace("'", "''");
    //                  if (sCoga.Length > 30)
    //                    sCoga = sCoga.Substring(0, 30);

    //                  sNoma = drAddInvoice[0]["firstname"].ToString(); //.Replace("'", "''");
    //                  if (sNoma.Length > 30)
    //                    sNoma = sNoma.Substring(0, 30);

    //                  sDescr1a = drAddInvoice[0]["company"].ToString(); //.Replace("'", "''");
    //                  sDescr2a = "";

    //                  if (sDescr1a == "")
    //                  {
    //                    sDescr1a = (sCoga + " " + sNoma).Trim();
    //                    //sDescr1a = sDescr1a.Replace("'", "''");
    //                  }

    //                  if (sDescr1a.Length > 50)
    //                  {
    //                    sDescr2a = sDescr1a.Substring(50, sDescr1a.Length - 50);
    //                    sDescr1a = sDescr1a.Substring(0, 50);
    //                  }

    //                  //string sDtIns = "";
    //                  //sDtIns = DateTime.Now.ToString("yyyyMMdd hh:mm");

    //                  //if (drA["birthday"].ToString() != "0000-00-00")
    //                  //  sDatNasc = drA["birthday"].ToString();
    //                  //else
    //                  //  sDatNasc = "";

    //                  //sSesso = "F";
    //                  //if (drA["id_gender"].ToString() == "1")
    //                  //  sSesso = "M";

    //                  DataRow[] drStato = dtPrestaShopCountries.Select("id = " + drAddInvoice[0]["id_country"].ToString());
    //                  if (drStato.Length > 0)
    //                  {
    //                    sNazione = drStato[0]["iso_code"].ToString();
    //                    DataRow[] drProv = dtPrestaShopStates.Select("id_country = " + drAddInvoice[0]["id_country"] + " and id = " + drAddInvoice[0]["id_state"].ToString());
    //                    if (drProv.Length > 0)
    //                      sProv = drProv[0]["iso_code"].ToString();

    //                    DataRow[] drNaz = dtNazioni.Select("tb_siglaiso ='" + sNazione + "'");
    //                    if (drNaz.Length > 0)
    //                      sNazione = drNaz[0]["tb_codstat"].ToString();

    //                  }

    //                  sNotea = "";
    //                  sTela = drAddInvoice[0]["phone"].ToString();
    //                  if (sTela.Length > 18)
    //                  {
    //                    sTela = sTela.Substring(0, 18);
    //                    sNotea = drAddInvoice[0]["phone"].ToString();
    //                  }
    //                  sTelb = drAddInvoice[0]["phone_mobile"].ToString();
    //                  if (sTelb.Length > 18)
    //                  {
    //                    sTelb = sTela.Substring(0, 18);
    //                  }

    //                  //sDescr1 = drAdd["address1"].ToString().Replace("'", "''") + " " + drAdd["address2"].ToString().Replace("'", "''");
    //                  sIndir = drAddInvoice[0]["address1"].ToString() + " " + drAddInvoice[0]["address2"].ToString();
    //                  //sIndir = sIndir.Trim().Replace("'", "''");
    //                  if (sIndir.Length > 70)
    //                  {
    //                    sIndir = sIndir.Substring(0, 70); //indirizzo
    //                  }

    //                  sCitta = drAddInvoice[0]["city"].ToString(); //.Replace("'", "''"); //50
    //                  if (sCitta.Length > 50)
    //                  {
    //                    sCitta = sCitta.Substring(0, 50).Trim();
    //                  }
    //                  sCap = drAddInvoice[0]["postcode"].ToString(); //10
    //                  if (sCap.Length > 10)
    //                  {
    //                    sCap = sCap.Substring(0, 10).Trim();
    //                  }

    //                }

    //                if (dtAnagrax.Rows.Count == 0)
    //                {
    //                  //devo inserirlo in anagrax
    //                  strSql = "INSERT INTO anagrax (";
    //                  strSql += "codditt, an_contox, an_versx, an_dtins, an_descr1, an_descr2, an_cognome, an_nome, an_codfis, an_pariva, an_persfg, an_privato, an_email, an_datnasc, an_sesso  ";
    //                  strSql += ", an_indir, an_cap, an_citta, an_prov, an_stato, an_telef, an_cell ";
    //                  strSql += ") values (";
    //                  strSql += "'" + edDitta.Text + "', ";
    //                  strSql += "'" + drA["id"].ToString() + "', ";
    //                  strSql += "" + "1" + ", ";
    //                  strSql += "'" + sDtIns + "', ";
    //                  strSql += "'" + sDescr1a.ToUpper().Replace("'", "''") + "', ";
    //                  strSql += "'" + sDescr2a.ToUpper().Replace("'", "''") + "', ";

    //                  strSql += "'" + sCoga.ToUpper().Replace("'", "''") + "', ";
    //                  strSql += "'" + sNoma.ToUpper().Replace("'", "''") + "', ";
    //                  long v = 0;
    //                  if (long.TryParse(sPivaCodfisc, out v))
    //                  {
    //                    strSql += "'" + sPivaCodfisc.ToUpper().Replace("'", "''") + "', ";
    //                    strSql += "'" + sPivaCodfisc.ToUpper().Replace("'", "''") + "', ";
    //                    strSql += "'G',";
    //                    strSql += "'N',";
    //                  }
    //                  else
    //                  {
    //                    strSql += "'" + sPivaCodfisc.ToUpper().Replace("'", "''") + "', ";
    //                    strSql += "'', ";
    //                    strSql += "'F',";
    //                    strSql += "'S',";
    //                  }
    //                  strSql += "'" + sEmail.Replace("'", "''") + "', ";
    //                  strSql += "'" + sDatNasc + "', ";
    //                  strSql += "'" + sSesso + "', ";
    //                  strSql += "'" + sIndir.Replace("'", "''") + "', ";
    //                  strSql += "'" + sCap + "', ";
    //                  strSql += "'" + sCitta.Replace("'", "''") + "', ";
    //                  strSql += "'" + sProv.Replace("'", "''") + "', ";
    //                  strSql += "'" + sNazione.Replace("'", "''") + "', ";
    //                  strSql += "'" + sTela + "', ";
    //                  strSql += "'" + sTelb + "' ";

    //                  strSql += ") ";
    //                  Utils.ExecuteNonQuery(strSql, edConnTrans.Text);
    //                }
    //                else
    //                {
    //                  //aggiorno in anagrax, NO NON lo aggiorno più
    //                  #region "OLDAGG"
    //                  /*
    //                  if (
    //                    drA["company"].ToString().ToLower() != sDescr1a.ToLower() + sDescr2a.ToLower() ||
    //                    drA["firstname"].ToString().ToLower() != dtAnagrax.Rows[0]["an_nome"].ToString().ToLower() ||
    //                    drA["lastname"].ToString().ToLower() != dtAnagrax.Rows[0]["an_cognome"].ToString().ToLower() ||
    //                    //drA["siret"].ToString().ToLower() != dtAnagrax.Rows[0]["an_codfis"].ToString().ToLower() ||
    //                    drA["email"].ToString().ToLower() != dtAnagrax.Rows[0]["an_email"].ToString().ToLower()
    //                  )
    //                  {
    //                    strSql = "UPDATE anagrax SET ";

    //                    strSql += "an_descr1 = '" + sDescr1a.ToUpper() + "', ";
    //                    strSql += "an_descr2 = '" + sDescr2a.ToUpper() + "', ";
    //                    strSql += "an_cognome = '" + sCoga.ToUpper() + "', ";
    //                    strSql += "an_nome = '" + sNoma.ToUpper() + "', ";

    //                    long v = 0;
    //                    if (long.TryParse(drA["siret"].ToString(), out v))
    //                    {
    //                      strSql += "an_pariva = '" + drA["siret"].ToString() + "', ";
    //                      strSql += "an_codfis = '" + drA["siret"].ToString().ToUpper() + "', ";
    //                      strSql += "an_persfg = 'G', ";
    //                      strSql += "an_privato = 'N', ";
    //                    }
    //                    else
    //                    {
    //                      strSql += "an_pariva = '', ";
    //                      strSql += "an_codfis = '" + drA["siret"].ToString().ToUpper() + "', ";
    //                      strSql += "an_persfg = 'F', ";
    //                      strSql += "an_privato = 'S', ";
    //                    }
    //                    strSql += "an_email = '" + drA["email"].ToString() + "' ";
    //                    strSql += "WHERE an_contox = '" + drA["id"].ToString() + "' and an_versx = '1'";
    //                    Utils.ExecuteNonQuery(strSql, edConnTrans.Text);
    //                  }

    //                  */
    //                  #endregion
    //                }
    //              }
    //              //dd_prodest, dd_stato                
    //              //an_prov, an_stato
    //              //confronta anagrax con clienti di PS
    //              foreach (DataRow drAdd in dtPrestaShopCliDest.Select("id_customer = " + o.id_customer.ToString()))
    //              {

    //                DataRow[] drStato = dtPrestaShopCountries.Select("id = " + drAdd["id_country"].ToString());
    //                if (drStato.Length > 0)
    //                {
    //                  sNazione = drStato[0]["iso_code"].ToString();
    //                  DataRow[] drProv = dtPrestaShopStates.Select("id_country = " + drAdd["id_country"] + " and id = " + drAdd["id_state"].ToString());
    //                  if (drProv.Length > 0)
    //                    sProv = drProv[0]["iso_code"].ToString();

    //                  DataRow[] drNaz = dtNazioni.Select("tb_siglaiso ='" + sNazione + "'");
    //                  if (drNaz.Length > 0)
    //                    sNazione = drNaz[0]["tb_codstat"].ToString();

    //                }

    //                sNotea = "";
    //                sTela = drAdd["phone"].ToString();
    //                if (sTela.Length > 18)
    //                {
    //                  sTela = sTela.Substring(0, 18);
    //                  sNotea = drAdd["phone"].ToString();
    //                }
    //                //sDescr1 = drAdd["address1"].ToString().Replace("'", "''") + " " + drAdd["address2"].ToString().Replace("'", "''");
    //                sDescr1a = drAdd["address1"].ToString() + " " + drAdd["address2"].ToString();
    //                if (sDescr1a.Length > 70)
    //                {
    //                  sDescr1a = sDescr1a.Substring(0, 70).Trim(); //indirizzo
    //                }

    //                sDescr2a = drAdd["alias"].ToString(); //.Replace("'", "''");
    //                if (sDescr2a.Length > 15)
    //                {
    //                  sDescr2a = sDescr2a.Substring(0, 15).Trim(); //dd_coddest
    //                }

    //                sCoga = drAdd["lastname"].ToString(); //.Replace("'", "''");
    //                if (sCoga.Length > 50)
    //                  sCoga = sCoga.Substring(0, 50); //nomdest

    //                sNoma = drAdd["firstname"].ToString(); //.Replace("'", "''");
    //                if (sNoma.Length > 50)
    //                  sNoma = sNoma.Substring(0, 50); //nomedest2

    //                strSql = "select * from destdivx where ";
    //                strSql += "codditt ='" + edDitta.Text + "' and dd_contox = '" + o.id_customer + "' and dd_versx = 1 and dd_coddestx = '" + drAdd["id"].ToString() + "'";
    //                DataTable dtDestvivx = Utils.ExecuteQuery(strSql, edConnTrans.Text);

    //                //DataRow[] xrRow = dtDestvivx.Select("dd_coddestx = '" + sDescr2a.Replace("'", "''") + "' and dd_contoversx = " + drAdd["id"].ToString());
    //                string sDtIns = "";
    //                sDtIns = DateTime.Now.ToString("yyyyMMdd hh:mm");

    //                if (dtDestvivx.Rows.Count == 0)
    //                {
    //                  //inserisco
    //                  strSql = "INSERT INTO destdivx (";
    //                  strSql += "codditt, dd_contox, dd_versx, dd_contoversx, dd_coddestx, dd_dtins, dd_nomdest, dd_nomdest2, ";
    //                  strSql += "dd_inddest, dd_capdest, dd_locdest, dd_telef, dd_note, dd_prodest, dd_stato  ";
    //                  strSql += ") values (";
    //                  strSql += "'" + edDitta.Text + "', ";
    //                  strSql += "'" + drAdd["id_customer"].ToString() + "', ";
    //                  strSql += "1, ";
    //                  strSql += "1, ";
    //                  strSql += "'" + drAdd["id"].ToString() + "', ";
    //                  //strSql += "'" + sDescr2a.Replace("'", "''") + "', ";
    //                  strSql += "'" + sDtIns + "', ";
    //                  strSql += "'" + sCoga.Replace("'", "''").ToUpper() + "', ";
    //                  strSql += "'" + sNoma.Replace("'", "''").ToUpper() + "', ";
    //                  strSql += "'" + sDescr1a.Replace("'", "''").ToUpper() + "', ";
    //                  strSql += "'" + drAdd["postcode"].ToString() + "', ";
    //                  strSql += "'" + drAdd["city"].ToString().Replace("'", "''").ToUpper() + "', ";
    //                  strSql += "'" + sTela + "', ";
    //                  strSql += "'" + sNotea + "', ";
    //                  strSql += "'" + sProv + "', ";
    //                  strSql += "'" + sNazione + "' ";

    //                  strSql += ")";

    //                  Utils.ExecuteNonQuery(strSql, edConnTrans.Text);

    //                }
    //                else
    //                {
    //                  if (
    //                     dtDestvivx.Rows[0]["dd_nomdest"].ToString().ToLower() != sCoga.ToLower() ||
    //                     dtDestvivx.Rows[0]["dd_nomdest2"].ToString().ToLower() != sNoma.ToLower() ||
    //                     dtDestvivx.Rows[0]["dd_inddest"].ToString().ToLower() != sDescr1a.ToLower() ||
    //                     dtDestvivx.Rows[0]["dd_capdest"].ToString().ToLower() != drAdd["postcode"].ToString() ||
    //                     dtDestvivx.Rows[0]["dd_locdest"].ToString().ToLower() != drAdd["city"].ToString().ToLower() ||
    //                     dtDestvivx.Rows[0]["dd_telef"].ToString().ToLower() != sTela ||
    //                     dtDestvivx.Rows[0]["dd_coddestx"].ToString().ToLower() != drAdd["id"].ToString()
    //                     //xrRow[0]["dd_coddestx"].ToString().ToLower() != sDescr2a.ToLower() ||
    //                     //xrRow[0]["dd_contoversx"].ToString().ToLower() != drAdd["id"].ToString()
    //                     )
    //                  {
    //                    strSql = "UPDATE destdivx SET ";
    //                    //strSql += "dd_coddestx = 'indirizzo', ";
    //                    strSql += "dd_nomdest = '" + sCoga.Replace("'", "''").ToUpper() + "',";
    //                    strSql += "dd_nomdest2 = '" + sNoma.Replace("'", "''").ToUpper() + "',";
    //                    strSql += "dd_inddest = '" + sDescr1a.Replace("'", "''").ToUpper() + "',";
    //                    strSql += "dd_capdest = '" + drAdd["postcode"].ToString() + "', ";
    //                    strSql += "dd_locdest = '" + drAdd["city"].ToString().Replace("'", "''").ToUpper() + "', ";
    //                    strSql += "dd_telef = '" + sTela + "', ";
    //                    strSql += "dd_note = '" + sNotea + "', ";
    //                    strSql += "dd_prodest = '" + sNotea + "', ";
    //                    strSql += "dd_stato = '" + sNotea + "' ";

    //                    strSql += "WHERE ";
    //                    strSql += "codditt = '" + edDitta.Text + "' and ";
    //                    strSql += "dd_contox = '" + drAdd["id_customer"].ToString() + "' and ";
    //                    strSql += "dd_versx = 1 and ";
    //                    strSql += "dd_coddestx = '" + sDescr1a.Replace("'", "''") + "' and ";
    //                    strSql += "dd_contoversx = " + drAdd["id"].ToString() + "";


    //                    Utils.ExecuteNonQuery(strSql, edConnTrans.Text);
    //                  }
    //                }

    //                if (drAdd["id"].ToString() == o.id_address_invoice.ToString())
    //                {
    //                  string sPI = "";
    //                  long v1 = 0;

    //                  if (long.TryParse(drAdd["vat_number"].ToString(), out v1))
    //                    sPI = drAdd["vat_number"].ToString();

    //                  string sCF = drAdd["dni"].ToString();

    //                  //gestisco qui vat_number = partita iva, dni = codice fiscale, persona F/G e Privato S/N
    //                  string sPRIV = "S";
    //                  if (sPI != "")
    //                  {
    //                    sPRIV = "N";
    //                  }

    //                  string sPFG = "F";
    //                  if (sCF != "")
    //                  {
    //                    long v = 0;
    //                    if (long.TryParse(sCF, out v))
    //                    {
    //                      sPFG = "G";
    //                    }
    //                    else
    //                    {
    //                      sPFG = "F";
    //                    }
    //                  }
    //                  else
    //                  {
    //                    sPFG = "G";
    //                  }

    //                  if (sPI == "" && sCF == "")
    //                  {
    //                    sPRIV = "S";
    //                    sPFG = "F";
    //                  }

    //                  //questo è l'indirizzo della sede principale e serve per aggiornare anagrax
    //                  strSql = "UPDATE anagrax SET ";
    //                  strSql += "an_indir = '" + sDescr1a.Replace("'", "''").ToUpper() + "',";
    //                  strSql += "an_cap = '" + drAdd["postcode"].ToString() + "', ";
    //                  strSql += "an_citta = '" + drAdd["city"].ToString().Replace("'", "''").ToUpper() + "', ";
    //                  strSql += "an_telef = '" + sTela + "', ";
    //                  strSql += "an_prov = '" + sProv + "', ";
    //                  strSql += "an_stato = '" + sNazione + "', ";
    //                  strSql += "an_pariva = '" + sPI + "', ";
    //                  strSql += "an_codfis = '" + sCF.ToUpper() + "', ";
    //                  strSql += "an_persfg = '" + sPFG + "', ";
    //                  strSql += "an_privato = '" + sPRIV + "' ";

    //                  strSql += "WHERE codditt = '" + edDitta.Text + "' ";
    //                  strSql += "and an_contox = '" + drAdd["id_customer"].ToString() + "' ";
    //                  strSql += "and an_versx = 1";

    //                  Utils.ExecuteNonQuery(strSql, edConnTrans.Text);
    //                }

    //              }

    //            }
    //            //fine --- importo clienti e destinazioni
    //          }

    //        }

    //        connection.Close();
    //      }
    //    }

    //    dgPSO.DataSource = dtPrestaShopOrd;
    //    dgPSO.Refresh();

    //  }

    //  strIDOrdine = "";
    //}
    #endregion

    private void cmdElab_Click(object sender, EventArgs e)
    {
      SaveFileTabelle();

      string strSql;
      //tabgmer - gruppo merceologico
      //tabsgme - sottogruppo
      //tabcfam - amiglie
      if (dgCompArt.Rows.Count == 0 && dgArtico.Rows.Count == 0 && dgPS.Rows.Count == 0 && dgC.Rows.Count == 0 && dgPSO.Rows.Count == 0 & dgCS.Rows.Count == 0)
        return;
      if (!ControllaText())
        return;
      toolProgress.Value = 0;
      //int nMax = Convert.ToInt32(dtPrestaShop.Compute("max([id])", string.Empty));  //dgPS.Rows.Count + 100;

      toolStatus.Text = "Elaborazione in corso...";
      Application.DoEvents();
      ElaboraCategorie();
      toolProgress.Value = 30;
      Application.DoEvents();
      ElaboraArticoli();
      toolProgress.Value = 50;
      Application.DoEvents();
      ElaboraClienti();
      toolProgress.Value = 70;
      Application.DoEvents();
      if (ckCoda.Checked)
      {
        strSql = "Delete from tabhhpscoda ";
        strSql += "WHERE ps_coda = '" + sCoda + "' and ";
        strSql += "ps_stato ='I' and ";
        strSql += "codditt ='" + edDitta.Text + "' ";

        Utils.ExecuteNonQuery(strSql, edConn.Text);
      }

      //ElaboraOrdini();
      ElaboraOrdini();

      toolProgress.Value = 100;
      Application.DoEvents();

      toolStatus.Text = "Elaborazione terminata.";
      toolProgress.Value = 0;
      Application.DoEvents();
    }

    private void GestisciCategorie(ref product Artico, ref ProductFactory productfactory)
    {

      if (ckSincCateg.Checked == false)
        return;

      if (Artico.associations.categories.Count > 0)
        return; //per ora va bene così

      Artico.id_category_default = 2; //home
      long idCatDef = 0;
      //if (Artico.associations.categories.Count > 0)
      //{
      //  Artico.associations.categories.Clear();
      //  Artico.associations.categories.TrimExcess();
      //  Artico.position_in_category = null; //QUESTA E' UNA MERDA!!! se non lo resetti non ti permette di gestire le nuove categorie UN MERDA GALATTICA
      //}

      productfactory.Update(Artico); //altrimenti va in chiave doppia....
      Thread.Sleep(250);
      //Application.DoEvents();

      //home = 2 la devo mettere SEMPRE!!!!!!
      Bukimedia.PrestaSharp.Entities.AuxEntities.category catH = new Bukimedia.PrestaSharp.Entities.AuxEntities.category();
      catH.id = 2;
      Artico.associations.categories.Add(catH);

      //select* from tabcate where codditt = 'provacrm' and tb_codcate >= 100 
      string strSql = "";
      strSql = "select * from tabhhwcat where codditt = '" + edDitta.Text + "'";
      DataTable dtCate = Utils.ExecuteQuery(strSql, edConn.Text);

      //strSql = "select ar_codart, ar_hhcat01, ar_hhcat02, ar_hhcat03, ar_hhcat04, ar_hhcat05, ar_hhcat06, ar_hhcat07, ar_hhcat08, ar_hhcat09, ar_hhcat10 from artico where codditt = '" + edDitta.Text + "' and ar_codart = '" + xRow["ar_codart"].ToString() + "'";
      strSql = "select ar_codart, ar_hhcat01, ar_hhcat02, ar_hhcat03, ar_hhcat04, ar_hhcat05, ar_hhcat06, ar_hhcat07, ar_hhcat08, ar_hhcat09, ar_hhcat10 from artico where codditt = '" + edDitta.Text + "' and ar_codart = '" + Artico.reference + "'";
      DataTable dtArt = Utils.ExecuteQuery(strSql, edConn.Text);

      if (dtArt.Rows.Count > 0)
      {

        //Artico.associations.categories.Clear();
        //mettere param elabora solo la prima cat.
        int i = 1;
        for (i = 1; i <= 10; i++)
        {
          if (dtArt.Rows[0]["ar_hhcat" + i.ToString("00")].ToString() != "0")
          {
            DataRow[] xR = dtCate.Select("tb_codhhwcat = " + dtArt.Rows[0]["ar_hhcat" + i.ToString("00")].ToString() + " ");
            if (xR.Length > 0)
            {
              Bukimedia.PrestaSharp.Entities.AuxEntities.category cat = new Bukimedia.PrestaSharp.Entities.AuxEntities.category();
              //dtCate.se            
              cat.id = int.Parse(xR[0]["tb_codprestashop"].ToString());
              Artico.associations.categories.Add(cat);
              idCatDef = cat.id; //l'ultima, sempre
            }
          }
        }
      }
      //Artico.associations.categories.TrimExcess();
      Artico.id_category_default = idCatDef;

      Thread.Sleep(250);
      //Application.DoEvents();
      productfactory.Update(Artico);

    }

    private void cmdSfoglia_Click(object sender, EventArgs e)
    {
      folderDialog.ShowDialog();
      if (folderDialog.SelectedPath != "")
        edImg.Text = folderDialog.SelectedPath;

    }

    private void frmMain_FormClosing(object sender, FormClosingEventArgs e)
    {
      RunBeforeExit();
    }

    private void dgPSO_MouseDoubleClick(object sender, MouseEventArgs e)
    {
      if (dgPSO.CurrentRow == null)
        return;

      //Console.WriteLine(dgPSO.CurrentRow.Cells[0].Value.ToString()); //ID dell'ordine
      strIDOrdine = dgPSO.CurrentRow.Cells[0].Value.ToString();

      switch (MessageBox.Show("Elaborare solo questo ordine?", Application.ProductName, MessageBoxButtons.YesNo, MessageBoxIcon.Question))
      {
        case DialogResult.Yes:
          ElaboraOrdini();
          strIDOrdine = "";
          break;

        case DialogResult.No:
          strIDOrdine = "";
          break;

      }


    }

    private void edRappeso_Validating(object sender, CancelEventArgs e)
    {
      int distance;
      if (int.TryParse(((TextBox)sender).Text, out distance) == false)
      {
        // it's a valid integer => you could use the distance variable here
        e.Cancel = true;
        ((TextBox)sender).Text = "1";
      }
    }

    private void dgCompArt_MouseDoubleClick(object sender, MouseEventArgs e)
    {
      if (dgCompArt.CurrentRow == null)
        return;

      string sMsg = "";

      if (e.Button.ToString() == "Left")
      {
        sMsg = "Elaborare solo questo articolo?";

        if (dgCompArt.CurrentRow.Cells[0].Value.ToString() == "N")
          strIDCompArt = dgCompArt.CurrentRow.Cells[2].Value.ToString(); //ar_codart
        else
          strIDCompArt = dgCompArt.CurrentRow.Cells[1].Value.ToString(); //ar_codart
      }
      else
      {
        strIDCompArt = "-" + dgCompArt.CurrentRow.Cells[3].Value.ToString(); //id
        sMsg = "Elaborare gli articolo con ID > " + strIDCompArt.ToString() + "?";

      }

      switch (MessageBox.Show(sMsg, Application.ProductName, MessageBoxButtons.YesNo, MessageBoxIcon.Question))
      {
        case DialogResult.Yes:
          ElaboraArticoli();
          strIDCompArt = "";
          break;

        case DialogResult.No:
          strIDCompArt = "";
          break;

      }
    }
  }
}
