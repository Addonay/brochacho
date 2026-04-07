using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Policy;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Schema;
using WFAppKml;
using EXCEL = Microsoft.Office.Interop.Excel;


namespace WFAppKml
{
    public partial class Form1 : Form    {
        
        List<LTESite> siteDB = new List<LTESite>();   //EXCEL.Application ExcelApplication;
        LTESite st;
        int i;
        int j;
        bool gensectors;
        bool limitrange;

        public Form1()
        {
            InitializeComponent();
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            prgBarProgress.Width = this.Width - 3;
            gensectors= true;
            chkBxGenSectors.Checked = gensectors;
        }

        private string GetXsDdocument(HttpClient client, string xsdUrl) {
            string xsdtemplate;
            System.Threading.Tasks.Task<string> KmlTask;
            KmlTask= client.GetStringAsync(xsdUrl);
            xsdtemplate = KmlTask.Result;
            KmlTask.Dispose();
            return xsdtemplate;
        }
        private void button1_Click(object sender, EventArgs e)
        {
            //load excel data
            limitrange=chkBxLimitRange.Checked;
            if (loaddata()){
                lnkGenerate.Enabled = true;
                bool done=writeoutput();
            }
        }

        private bool writeoutput() {
            int idx;
            idx = 0;
            bool done = false;
            ListViewItem lstitem;
            KmlSectorGenerator KmlSector = new KmlSectorGenerator();

            // Step 1: Fetch the XSD template from a URL
            string xsdUrl = "http://schemas.opengis.net/kml/2.2.0/ogckml22.xsd"; // Replace with your XSD URL
            string xsdContent;

            using (HttpClient client = new HttpClient())
            {
                xsdContent = GetXsDdocument(client, xsdUrl);
            }

            //validate the schema
            XmlSchemaSet schemaSet = new XmlSchemaSet();
            schemaSet.Add("http://www.opengis.net/kml/2.2", xsdUrl);

            idx += 1;
            lstitem = lstvwProgress.Items.Add(idx.ToString());
            lstitem.SubItems.Add("XSD template downloaded successfully");

            // Step 2: Generate XML structure (manually for this example)
            XmlDocument kmlDocument = new XmlDocument();

            //XmlElement kmlRootxml = kmlDocument.CreateElement("xml");
            //kmlRootxml.SetAttribute("version", "1.0");
            //kmlRootxml.SetAttribute("encoding", "UTF-8");
            //kmlDocument.AppendChild(kmlRootxml);

            XmlElement kmlRoot = kmlDocument.CreateElement("kml");
            kmlRoot.SetAttribute("xmlns", "http://www.opengis.net/kml/2.2");
            kmlDocument.AppendChild(kmlRoot);

            XmlElement documentElement = kmlDocument.CreateElement("Document");
            kmlRoot.AppendChild(documentElement);

            idx += 1;
            lstitem = lstvwProgress.Items.Add(idx.ToString());
            lstitem.SubItems.Add("child appended..");

            //Step 2a: add styles
            // ---------------------------
            // Create a Style element (placemarkStyle)
            // ---------------------------
            XmlElement StyleElement = kmlDocument.CreateElement("Style");
            //XmlAttribute test= StyleElement.Attributes;
            StyleElement.SetAttributeNode("id", "placemarkStyle");

            // Create an IconStyle element
            XmlElement iconStyle = kmlDocument.CreateElement("IconStyle");
            XmlElement color = kmlDocument.CreateElement("color");
            color.InnerText = "ff0000e6"; // RGBA: Blue color
            iconStyle.AppendChild(color);

            XmlElement scale = kmlDocument.CreateElement("scale");
            scale.InnerText = "0.8";
            iconStyle.AppendChild(scale);

            XmlElement icon = kmlDocument.CreateElement("Icon");
            XmlElement href = kmlDocument.CreateElement("href");
            href.InnerText = "http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png";
            icon.AppendChild(href);
            iconStyle.AppendChild(icon);
            StyleElement.AppendChild(iconStyle); // Add IconStyle to Style

            //------LabelStyle-----
            XmlElement LabelStyle = kmlDocument.CreateElement("LabelStyle");
            XmlElement Labelcolor = kmlDocument.CreateElement("color");
            Labelcolor.InnerText = "ff009900"; // RGBA: green color
            LabelStyle.AppendChild(Labelcolor);
            //scale
            XmlElement Labelscale = kmlDocument.CreateElement("scale");
            Labelscale.InnerText = "0.0"; //disable labels from being visual
            LabelStyle.AppendChild(Labelscale);
            StyleElement.AppendChild(LabelStyle);

            //-------------------------
            //--add line style element
            XmlElement lnstylehigh = kmlDocument.CreateElement("LineStyle");
            XmlElement lnstylecolorhigh = kmlDocument.CreateElement("color");
            lnstylecolorhigh.InnerText = "00E16941";
            lnstylehigh.AppendChild(lnstylecolorhigh);
            XmlElement lnstylewidthhigh = kmlDocument.CreateElement("width");
            lnstylewidthhigh.InnerText = "1";
            lnstylehigh.AppendChild(lnstylewidthhigh);
            StyleElement.AppendChild(lnstylehigh);
            //-------------------------

            // ---------------------------
            documentElement.AppendChild(StyleElement);
            // ---------------------------




            ///////////////////////////////



            // ---------------------------
            // Create a Style element (lowplacemarkStyle)
            // ---------------------------
            XmlElement lowStyleElement = kmlDocument.CreateElement("Style");
            lowStyleElement.SetAttributeNode("id", "lowplacemarkStyle");

            // Create an IconStyle element
            XmlElement lowiconStyle = kmlDocument.CreateElement("IconStyle");
            XmlElement lowcolor = kmlDocument.CreateElement("color");
            lowcolor.InnerText = "ffff0000"; // RGBA: Blue color  //zzRRGGBB
            lowiconStyle.AppendChild(lowcolor);

            XmlElement lowscale = kmlDocument.CreateElement("scale");
            lowscale.InnerText = "1.3";
            lowiconStyle.AppendChild(lowscale);

            XmlElement lowicon = kmlDocument.CreateElement("Icon");
            XmlElement lowhref = kmlDocument.CreateElement("href");
            lowhref.InnerText = "http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png";
            lowicon.AppendChild(lowhref);
            lowiconStyle.AppendChild(lowicon);  // Add IconStyle to Style

            lowStyleElement.AppendChild(lowiconStyle);

            //------LabelStyle-----
            XmlElement lowLabelStyle = kmlDocument.CreateElement("LabelStyle");
            XmlElement lowLabelcolor = kmlDocument.CreateElement("color");
            lowLabelcolor.InnerText = "ff34ff33"; // RGBA: green color
            lowLabelStyle.AppendChild(lowLabelcolor);
            //scale
            XmlElement lowLabelscale = kmlDocument.CreateElement("scale");
            lowLabelscale.InnerText = "0.0"; //disable labels from being visual
            lowLabelStyle.AppendChild(lowLabelscale);
            lowStyleElement.AppendChild(lowLabelStyle);

            //-------------------------
            //--add line style element
            XmlElement lnstyle = kmlDocument.CreateElement("LineStyle");
            XmlElement lnstylecolor = kmlDocument.CreateElement("color");
            lnstylecolor.InnerText = "00E16941";
            lnstyle.AppendChild(lnstylecolor);
            XmlElement lnstylewidth = kmlDocument.CreateElement("width");
            lnstylewidth.InnerText = "1";
            lnstyle.AppendChild(lnstylewidth);
            lowStyleElement.AppendChild(lnstyle);
            //-------------------------

            // ---------------------------
            documentElement.AppendChild(lowStyleElement);
            // ---------------------------


            //----------Sector Style 1--------------------
            XmlElement SecStyleElement = kmlDocument.CreateElement("Style");
            SecStyleElement.SetAttributeNode("id", "SectorplacemarkStyle800");
            //--
            //--LineStyle
            XmlElement secLineStyle = kmlDocument.CreateElement("LineStyle");
            //color
            XmlElement secLinecolor = kmlDocument.CreateElement("color");
            secLinecolor.InnerText = "7f00ff00"; //50% green
            secLineStyle.AppendChild(secLinecolor);
            //width
            XmlElement secLinewidth = kmlDocument.CreateElement("width");
            secLinewidth.InnerText = "2";
            secLineStyle.AppendChild(secLinewidth);
            SecStyleElement.AppendChild(secLineStyle);
            //--PolyStyle
            XmlElement secPolyStyle = kmlDocument.CreateElement("PolyStyle");
            //color
            XmlElement secPolycolor = kmlDocument.CreateElement("color");
            secPolycolor.InnerText = "7f00ff00";
            secPolyStyle.AppendChild(secPolycolor);
            //fill
            XmlElement secPolyfill = kmlDocument.CreateElement("fill");
            secPolyfill.InnerText = "1";
            secPolyStyle.AppendChild(secPolyfill);
            SecStyleElement.AppendChild(secPolyStyle);
            documentElement.AppendChild(SecStyleElement);
            //-------------------------------------------



            //----------Sector Style 2--------------------
            SecStyleElement = kmlDocument.CreateElement("Style");
            SecStyleElement.SetAttributeNode("id", "SectorplacemarkStyle900");
            //--
            //--LineStyle
            secLineStyle = kmlDocument.CreateElement("LineStyle");
            //color
            secLinecolor = kmlDocument.CreateElement("color");
            secLinecolor.InnerText = "ff0000e6";  //45% blue
            secLineStyle.AppendChild(secLinecolor);
            //width
            secLinewidth = kmlDocument.CreateElement("width");
            secLinewidth.InnerText = "2";
            secLineStyle.AppendChild(secLinewidth);
            SecStyleElement.AppendChild(secLineStyle);
            //--PolyStyle
            secPolyStyle = kmlDocument.CreateElement("PolyStyle");
            //color
            secPolycolor = kmlDocument.CreateElement("color");
            secPolycolor.InnerText = "ff0000e6";
            secPolyStyle.AppendChild(secPolycolor);
            //fill
            secPolyfill = kmlDocument.CreateElement("fill");
            secPolyfill.InnerText = "1";
            secPolyStyle.AppendChild(secPolyfill);
            SecStyleElement.AppendChild(secPolyStyle);
            documentElement.AppendChild(SecStyleElement);
            //-------------------------------------------

            //----------Sector Style 3--------------------
            SecStyleElement = kmlDocument.CreateElement("Style");
            SecStyleElement.SetAttributeNode("id", "SectorplacemarkStyle1800");
            //--
            //--LineStyle
            secLineStyle = kmlDocument.CreateElement("LineStyle");
            //color
            secLinecolor = kmlDocument.CreateElement("color");
            secLinecolor.InnerText = "ffff3300";  //50% red
            secLineStyle.AppendChild(secLinecolor);
            //width
            secLinewidth = kmlDocument.CreateElement("width");
            secLinewidth.InnerText = "2";
            secLineStyle.AppendChild(secLinewidth);
            SecStyleElement.AppendChild(secLineStyle);
            //--PolyStyle
            secPolyStyle = kmlDocument.CreateElement("PolyStyle");
            //color
            secPolycolor = kmlDocument.CreateElement("color");
            secPolycolor.InnerText = "ffff3300";
            secPolyStyle.AppendChild(secPolycolor);
            //fill
            secPolyfill = kmlDocument.CreateElement("fill");
            secPolyfill.InnerText = "1";
            secPolyStyle.AppendChild(secPolyfill);
            SecStyleElement.AppendChild(secPolyStyle);
            documentElement.AppendChild(SecStyleElement);
            //-------------------------------------------


            //----------Sector Style 4--------------------
            SecStyleElement = kmlDocument.CreateElement("Style");
            SecStyleElement.SetAttributeNode("id", "SectorplacemarkStyle2100");
            //--
            //--LineStyle
            secLineStyle = kmlDocument.CreateElement("LineStyle");
            //color
            secLinecolor = kmlDocument.CreateElement("color");
            secLinecolor.InnerText = "ffff9900";  //50% orange
            secLineStyle.AppendChild(secLinecolor);
            //width
            secLinewidth = kmlDocument.CreateElement("width");
            secLinewidth.InnerText = "2";
            secLineStyle.AppendChild(secLinewidth);
            SecStyleElement.AppendChild(secLineStyle);
            //--PolyStyle
            secPolyStyle = kmlDocument.CreateElement("PolyStyle");
            //color
            secPolycolor = kmlDocument.CreateElement("color");
            secPolycolor.InnerText = "ffff9900";
            secPolyStyle.AppendChild(secPolycolor);
            //fill
            secPolyfill = kmlDocument.CreateElement("fill");
            secPolyfill.InnerText = "1";
            secPolyStyle.AppendChild(secPolyfill);
            SecStyleElement.AppendChild(secPolyStyle);
            documentElement.AppendChild(SecStyleElement);
            //-------------------------------------------


            //----------Sector Style 5--------------------
            SecStyleElement = kmlDocument.CreateElement("Style");
            SecStyleElement.SetAttributeNode("id", "SectorplacemarkStyle2300");
            //--
            //--LineStyle
            secLineStyle = kmlDocument.CreateElement("LineStyle");
            //color
            secLinecolor = kmlDocument.CreateElement("color");
            secLinecolor.InnerText = "ffffff00";  //50% yellow
            secLineStyle.AppendChild(secLinecolor);
            //width
            secLinewidth = kmlDocument.CreateElement("width");
            secLinewidth.InnerText = "2";
            secLineStyle.AppendChild(secLinewidth);
            SecStyleElement.AppendChild(secLineStyle);
            //--PolyStyle
            secPolyStyle = kmlDocument.CreateElement("PolyStyle");
            //color
            secPolycolor = kmlDocument.CreateElement("color");
            secPolycolor.InnerText = "ffffff00";
            secPolyStyle.AppendChild(secPolycolor);
            //fill
            secPolyfill = kmlDocument.CreateElement("fill");
            secPolyfill.InnerText = "1";
            secPolyStyle.AppendChild(secPolyfill);
            SecStyleElement.AppendChild(secPolyStyle);
            documentElement.AppendChild(SecStyleElement);
            //-------------------------------------------


            //----------Sector Style 6--------------------
            SecStyleElement = kmlDocument.CreateElement("Style");
            SecStyleElement.SetAttributeNode("id", "SectorplacemarkStyle2600");
            //--
            //--LineStyle
            secLineStyle = kmlDocument.CreateElement("LineStyle");
            //color
            secLinecolor = kmlDocument.CreateElement("color");
            secLinecolor.InnerText = "ff00ffff";  //50% cyan
            secLineStyle.AppendChild(secLinecolor);
            //width
            secLinewidth = kmlDocument.CreateElement("width");
            secLinewidth.InnerText = "2";
            secLineStyle.AppendChild(secLinewidth);
            SecStyleElement.AppendChild(secLineStyle);
            //--PolyStyle
            secPolyStyle = kmlDocument.CreateElement("PolyStyle");
            //color
            secPolycolor = kmlDocument.CreateElement("color");
            secPolycolor.InnerText = "ff00ffff";
            secPolyStyle.AppendChild(secPolycolor);
            //fill
            secPolyfill = kmlDocument.CreateElement("fill");
            secPolyfill.InnerText = "1";
            secPolyStyle.AppendChild(secPolyfill);
            SecStyleElement.AppendChild(secPolyStyle);
            documentElement.AppendChild(SecStyleElement);
            //-------------------------------------------


            //----------Sector Style 7--------------------
            SecStyleElement = kmlDocument.CreateElement("Style");
            SecStyleElement.SetAttributeNode("id", "SectorplacemarkStylelow");
            //--
            //--LineStyle
            secLineStyle = kmlDocument.CreateElement("LineStyle");
            //color
            secLinecolor = kmlDocument.CreateElement("color");
            secLinecolor.InnerText = "ffff0000";  //red
            secLineStyle.AppendChild(secLinecolor);
            //width
            secLinewidth = kmlDocument.CreateElement("width");
            secLinewidth.InnerText = "2";
            secLineStyle.AppendChild(secLinewidth);
            SecStyleElement.AppendChild(secLineStyle);
            //--PolyStyle
            secPolyStyle = kmlDocument.CreateElement("PolyStyle");
            //color
            secPolycolor = kmlDocument.CreateElement("color");
            secPolycolor.InnerText = "ffff0000";  //red
            secPolyStyle.AppendChild(secPolycolor);
            //fill
            secPolyfill = kmlDocument.CreateElement("fill");
            secPolyfill.InnerText = "1";
            secPolyStyle.AppendChild(secPolyfill);
            SecStyleElement.AppendChild(secPolyStyle);
            documentElement.AppendChild(SecStyleElement);
            //-------------------------------------------


            //----------Sector Style 8--------------------
            SecStyleElement = kmlDocument.CreateElement("Style");
            SecStyleElement.SetAttributeNode("id", "SectorplacemarkStyledefault");
            //--
            //--LineStyle
            secLineStyle = kmlDocument.CreateElement("LineStyle");
            //color
            secLinecolor = kmlDocument.CreateElement("color");
            secLinecolor.InnerText = "ff000099";  //30% darkblue
            secLineStyle.AppendChild(secLinecolor);
            //width
            secLinewidth = kmlDocument.CreateElement("width");
            secLinewidth.InnerText = "2";
            secLineStyle.AppendChild(secLinewidth);
            SecStyleElement.AppendChild(secLineStyle);
            //--PolyStyle
            secPolyStyle = kmlDocument.CreateElement("PolyStyle");
            //color
            secPolycolor = kmlDocument.CreateElement("color");
            secPolycolor.InnerText = "ff000099";
            secPolyStyle.AppendChild(secPolycolor);
            //fill
            secPolyfill = kmlDocument.CreateElement("fill");
            secPolyfill.InnerText = "1";
            secPolyStyle.AppendChild(secPolyfill);
            SecStyleElement.AppendChild(secPolyStyle);
            documentElement.AppendChild(SecStyleElement);
            //-------------------------------------------
            ///////////////////////////////////////////






            prgBarProgress.Minimum = 0;
            prgBarProgress.Maximum = j;
            j = siteDB.Count;
            for (i = 0; i < j; i++)
            {
                if ((j % 50) == 0 && (i < j))
                {
                    prgBarProgress.Value = i;
                }
                st = siteDB[i];  //reference
                                 //Step 3: Add placemark details
                XmlElement placemark = kmlDocument.CreateElement("Placemark");
                documentElement.AppendChild(placemark);
                //--name
                XmlElement name = kmlDocument.CreateElement("name");
                name.InnerText = siteDB[i].SiteID; //elementname=SiteID
                placemark.AppendChild(name);

                //--placemarkStyle  ...at (10percentile)    (st.Trafficpermhz>=142)
                if (st.Speed < 3.00)  //    st.Availability <=99.00
                {
                    XmlElement placemarkStyle = kmlDocument.CreateElement("styleUrl");
                    placemarkStyle.InnerText = "#lowplacemarkStyle";
                    placemark.AppendChild(placemarkStyle);
                }
                else
                {
                    XmlElement placemarkStyle = kmlDocument.CreateElement("styleUrl");
                    placemarkStyle.InnerText = "#placemarkStyle";
                    placemark.AppendChild(placemarkStyle);
                }

                //--description
                XmlElement desc = kmlDocument.CreateElement("description");
                desc.InnerText = "description <br/>" + siteDB[i].getdescription() + "";
                placemark.AppendChild(desc);

                idx += 1;
                lstitem = lstvwProgress.Items.Add(idx.ToString());
                lstitem.SubItems.Add("location appended..");

                XmlElement point = kmlDocument.CreateElement("Point");
                placemark.AppendChild(point);

                XmlElement coordinates = kmlDocument.CreateElement("coordinates");
                coordinates.InnerText = siteDB[i].LONG.ToString() + ", " + siteDB[i].LAT.ToString() + ", 0"; // Example coordinates (Nairobi)
                point.AppendChild(coordinates);


                //--------create a sector for the cell-----------
                if (gensectors) {                
                    XmlElement LTESector;  //= kmlDocument.CreateElement("Placemark");
                    if (limitrange) {
                        int lim_range = 200;
                        switch (siteDB[i].Spectrum)
                        {
                            case 700:
                                lim_range += 90;
                                break;
                            case 800:
                                lim_range += 80;
                                break;
                            case 1800:
                                lim_range += 70;
                                break;
                            case 2100:
                                lim_range += 60;
                                break;
                            case 2600:
                                lim_range += 50;
                                break;
                            case 3500:
                                lim_range += 40;
                                break;
                            default:
                                break;
                        }  //siteDB[i].Sector_Range
                        LTESector = KmlSector.CreateKmlSector(kmlDocument, siteDB[i].LAT, siteDB[i].LONG, lim_range, siteDB[i].Sector_AZ - (siteDB[i].Sector_HBW / 2), siteDB[i].Sector_AZ + (siteDB[i].Sector_HBW / 2), siteDB[i], "sec-" + siteDB[i].SiteID, 32);
                    }
                    else {
                        LTESector = KmlSector.CreateKmlSector(kmlDocument, siteDB[i].LAT, siteDB[i].LONG, siteDB[i].Sector_Range, siteDB[i].Sector_AZ - (siteDB[i].Sector_HBW / 2), siteDB[i].Sector_AZ + (siteDB[i].Sector_HBW / 2), siteDB[i], "sec-" + siteDB[i].SiteID, 32);
                    }
                    documentElement.AppendChild(LTESector);
                }
                //-----------------------------------------------


                //------Allow the system to refresh screen---
                if ((j % 50) == 0 && (i < j))
                {
                    System.Threading.Thread.Sleep(50);
                }
                //-------------------------------------------

            }
            idx += 1;
            lstitem = lstvwProgress.Items.Add(idx.ToString());
            lstitem.SubItems.Add("Cordinates added..");

            // Step 4: Save the KML file
            //"C:\\Users\\Anthony\\source\\repos\\WFAppKml\\bin\\Debug\\"
            string kmlFilePath = System.Windows.Forms.Application.StartupPath + "\\output.kml";
            kmlDocument.Save(kmlFilePath);

            idx += 1;
            lstitem = lstvwProgress.Items.Add(idx.ToString());
            lstitem.SubItems.Add($"KML file created: {kmlFilePath}");
            done = true;

            return (done);
        }
        private void button2_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void openSiteDBToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private string getfilepath(string xInitialDirectory) {
            string selectedFilePath="";
            OpenFileDialog openFileDialog = new OpenFileDialog();

            // Optional: Set initial directory
            openFileDialog.InitialDirectory = xInitialDirectory;

            // Optional: Set filter to show specific file types
            openFileDialog.Filter = "Excel files (*.xlsx)|*.xlsx|Excel 97 (*.xls)|*.xls";
            openFileDialog.FilterIndex = 1; // Default filter

            // Optional: Restore the previously selected directory and file name.
            openFileDialog.RestoreDirectory = true;

            // Optional: Allow multiple file selections
            openFileDialog.Multiselect = false; //or true;

            if (openFileDialog.ShowDialog() == DialogResult.OK) {
                try {
                    if (openFileDialog.Multiselect) { 
                    
                    }
                    else
                    {
                        selectedFilePath = openFileDialog.FileName;

                    }
                }
                catch {
                
                }
            }
            return selectedFilePath;
        }
        private bool loaddata()
        {
            
            int u;
            int v;
            bool done=false;
            bool fd;
            string excelpath = "E:\\KE\\";
            excelpath=getfilepath(excelpath);
            if (excelpath.Length == 0) {
                return false;
            }

            // Create an instance of Excel application
            EXCEL.Application excelApp = new EXCEL.Application();
            Workbook wkbook = excelApp.Workbooks.Open(excelpath);

            // Access the first worksheet
            Worksheet wksheet = (Worksheet)wkbook.Sheets[1]; //wksheetname
            
            string ProcessedSites="";
            i = 1;
            j = 1;
            u= 0;
            v = j;
            LTESite refst = null;
            int idx;

            //get site of sheet
            ProcessedSites = "x";
            while (ProcessedSites.Length>0) {
                i += 100;
                ProcessedSites = wksheet.Cells[i, 2].text;                
            }
            j = i;
            //reverse back to a non empty row
            for (i = j; i >= (j - 105); i--) {
                ProcessedSites = wksheet.Cells[i, 2].text;
                if (ProcessedSites.Length>0) {
                    j = i;
                    break;
                }
                i -= 1;
            }
            j = i;
            ProcessedSites = "";

            //EXCEL.Range rg;
			
            idx = 0;
            lstVwSiteDB.Items.Clear();
            prgBarProgress.Minimum = 0;
            prgBarProgress.Maximum = j;
            ListViewItem lstitem;
            for (i = 2; i <= j; i++)
            {
                if ((i % 50) == 0 && (i < j))
                {
                    prgBarProgress.Value = i;
                }
                if (ProcessedSites.Contains(wksheet.Cells[i, 2].text))
                {
                    //Cells for this site processed before, so find the entry
                    fd = false;
                    st = new LTESite();
                    st.SiteID = wksheet.Cells[i, 5].text; //SiteID    ->cellname
                    st.CellID = wksheet.Cells[i, 6].text; //cellid    ->cellid
                    u = Binary_Search(siteDB, st, out fd);
                    if (fd && u>=0) {
                        //item found
                        if (siteDB[u].SiteID == wksheet.Cells[i, 5].text)    //	->cellname
                        {
                            //enrich the data
                            refst = siteDB[u];
                            refst.CellID += "/" + wksheet.Cells[i, 6].text; //    ->cellid
                            refst.CI += "/" + wksheet.Cells[i, 2].text;     //CI  ->UNIQUE_ID
                            refst.Configuration += "/" + wksheet.Cells[i, 302].text; //Configuration    ->MIMO_CONFIG
                            refst.Bandwidth += "/" + wksheet.Cells[i, 189].text; //Bandwidth  		    ->Bandwidth                           
                            //st.Speed
                            double xc = 0;
                            
                            //TrafficVolume
                            if (double.TryParse(wksheet.Cells[i, 14].text, out xc))   //	->Total_Data_Volume
                            {
                                st.Volume = xc;
                                refst.Volume += st.Volume;
                            }
                            //speed
                            xc = 0.0;
                            if (double.TryParse(wksheet.Cells[i, 131].text, out xc))  //	->EA=>DL_User_throughput
                            {
                                st.Speed = xc;
                                st.Speed = st.Speed/1000;
                                refst.speed_num += st.Speed;
                            }
                            //Bandwidth
                            xc = 0.0;
                            st.Bandwidth = wksheet.Cells[i, 189].text;
                            st.Bandwidth=st.Bandwidth.Replace(" ", "");
                            st.Bandwidth=st.Bandwidth.Replace("MHz", "");
                            st.Bandwidth=st.Bandwidth.Replace("Mhz", "");
                            if (double.TryParse(st.Bandwidth, out xc))  //    ->Bandwidth
                            {
                                if (xc > 0)
                                {
                                    st.Bandwidthvalue = xc;
                                    refst.Bandwidthvalue += st.Bandwidthvalue;
                                    st.Trafficpermhz += (st.Volume / st.Bandwidthvalue);
                                    refst.Trafficpermhz += (refst.Volume / refst.Bandwidthvalue);
                                }
                            }
                            
                            //increament counters
                            refst.cell_cnt += 1;

                            //update control
                            lstitem = lstVwSiteDB.Items[u];
                            lstitem.SubItems[4].Text = refst.Configuration; //4  (configuration)
                            lstitem.SubItems[5].Text = refst.Bandwidth; //5  (bandwidth)
                            
                        }
                    }
                }
                else {
                    //new site being processed
                    st = new LTESite();
                    //rg = wksheet.Range("A"+i.ToString());
                    st.SiteID = wksheet.Cells[i, 5].text; //SiteID		->cellname
                    st.CellID = wksheet.Cells[i, 6].text; //cellid      ->cellid
                    ProcessedSites += "|" + st.SiteID;
                    st.WCell = wksheet.Cells[i, 1].text; //WCell   		->period_start_time
                    st.SITE_NAME = wksheet.Cells[i, 301].text; //SITE_NAME  ->Physical_Site_Id
                    st.FOE = wksheet.Cells[i, 186].text; //FOE   			->FOE    RFEngineer[275]
                    st.TAC = wksheet.Cells[i, 194].text; //TAC				->County
                    st.CI = wksheet.Cells[i, 2].text; //CI					->UNIQUE_ID
                    st.xTxR = wksheet.Cells[i, 302].text; //FOURT4R_Cells_2T2R_Cells		->MIMO_CONFIG
                    st.Site_Prefence = wksheet.Cells[i, 7].text; //Site_Prefence			->Site_Prefence
                    st.Clutter = wksheet.Cells[i, 193].text; //Clutter					    ->Town
                    st.ENodeBId = wksheet.Cells[i, 4].text; //ENodeBId						->siteid
                    st.REGION = wksheet.Cells[i, 190].text; //REGION						->ZONE
                    st.Carrier_Count = wksheet.Cells[i, 271].text; //Carrier_Count			->Carriers (string>int convertion)
                    st.Macro_IBS = wksheet.Cells[i, 8].text; //Macro_IBS					->Macro_IBS
                    if (!(st.Configuration.Contains(wksheet.Cells[i, 15].text))) {
                        st.Configuration = wksheet.Cells[i, 302].text; //Configuration    ->MIMO_CONFIG
                    }                    
                    st.ONAIR_DATE = wksheet.Cells[i, 10].text; //ONAIR_DATE
                    st.SITE_STATUS = wksheet.Cells[i, 9].text; //SITE_STATUS			 ->SITE_STATUS
                    
                    double xc;
                    
                    //Availability
                    xc = 0.0;
                    if (double.TryParse(wksheet.Cells[i, 135].text, out xc))  //->rna_4g[135]		Cell_Outage_minutes[68]
                    {
                        st.Availability = xc;
                    }
                    //Traffic Volume
                    xc = 0.0;
                    if (double.TryParse(wksheet.Cells[i, 14].text, out xc)) //	->Total_Data_Volume
                    {
                        st.Volume = xc;
                        //refst.Volume += st.Volume;
                    }

                    //Spectrum
                    st.Bandwidth = wksheet.Cells[i, 188].text;     //Spectrum
                    st.Bandwidth=st.Bandwidth.Replace(" ", "");
                    st.Bandwidth=st.Bandwidth.Replace("MHz", "");
                    st.Bandwidth=st.Bandwidth.Replace("Mhz", "");
                    if (double.TryParse(st.Bandwidth, out xc))
                    { //		 ->Spectrum 
                        if (xc > 0)
                        {
                            st.Spectrum = xc;                            
                        }
                    }

                    //Bandwidth
                    st.Bandwidth = wksheet.Cells[i, 189].text;
                    st.Bandwidth=st.Bandwidth.Replace(" ", "");
                    st.Bandwidth=st.Bandwidth.Replace("MHz", "");
                    st.Bandwidth=st.Bandwidth.Replace("Mhz", "");
                    if (double.TryParse(st.Bandwidth, out xc))
                    { //		 ->Bandwidth 
                        if (xc>0) {
                            st.Bandwidthvalue = xc;
                            //refst.Bandwidthvalue += st.Bandwidthvalue;
                            st.Trafficpermhz += (st.Volume / st.Bandwidthvalue);
                            //refst.Trafficpermhz += (refst.Volume / st.Bandwidthvalue);
                        }                        
                    }

                    //Speed
                    xc = 0.0;
                    if (double.TryParse(wksheet.Cells[i, 131].text, out xc))  //	->DL_User_throughput
                    {
                        st.Speed = xc;
                        st.Speed = st.Speed / 1000;
                    }
                    //PS_Drop
                    xc = 0.0;
                    if (double.TryParse(wksheet.Cells[i, 64].text, out xc))	 //		->PS_Drop_Call_Rate
                    {
                        st.Drop = xc;
                    }
                    //LONGITUDE
                    if (double.TryParse(wksheet.Cells[i, 313].text, out xc))  //	->LONGITUDE
                    {
                        st.LONG = xc;
                    }
                    //LATITUDE
                    if (double.TryParse(wksheet.Cells[i, 312].text, out xc))  //	->LATITUDE
                    {
                        st.LAT = xc;
                    }
                    //Sector_AZMUTH
                    if (double.TryParse(wksheet.Cells[i, 314].text, out xc))  //	->AZMUTH
                    {
                        st.Sector_AZ = xc;
                    }
                    //Sector_Range
                    if (double.TryParse(wksheet.Cells[i, 315].text, out xc))  //	->Sector_Range
                    {
                        st.Sector_Range = xc;
                    }
                    //Sector_ABH
                    if (double.TryParse(wksheet.Cells[i, 316].text, out xc))  //	->Sector_ABH
                    {
                        st.Sector_ABH = xc;
                    }
                    //Sector_MTilt
                    if (double.TryParse(wksheet.Cells[i, 317].text, out xc))  //	->Sector_MTilt
                    {
                        st.Sector_MTilt = xc;
                    }
                    //Sector_ETilt
                    if (double.TryParse(wksheet.Cells[i, 318].text, out xc))  //	->Sector_ETilt
                    {
                        st.Sector_ETilt = xc;
                    }
                    //Sector_HBW
                    if (double.TryParse(wksheet.Cells[i, 319].text, out xc))  //	->Sector_HBW
                    {
                        st.Sector_HBW = xc;
                    }
                    //Sector_dlRsBoost
                    if (double.TryParse(wksheet.Cells[i, 320].text, out xc))  //	->Sector_dlRsBoost
                    {
                        st.Sector_dlRsBoost = xc;
                    }
                    //Sector_PMax
                    if (double.TryParse(wksheet.Cells[i, 321].text, out xc))  //	->Sector_PMax
                    {
                        st.Sector_PMax = xc;
                    }
                    //Sector_R1
                    if (double.TryParse(wksheet.Cells[i, 326].text, out xc))  //	->Sector_R1 [0-1.64KM]
                    {
                        st.Sector_R1 = xc;
                    }
                    //Sector_R2
                    if (double.TryParse(wksheet.Cells[i, 327].text, out xc))  //	->Sector_R2 [1.64-3.36KM]
                    {
                        st.Sector_R2 = xc;
                    }
                    //Sector_R3
                    if (double.TryParse(wksheet.Cells[i, 328].text, out xc))  //	->Sector_R3 [>3.36KM]
                    {
                        st.Sector_R3 = xc;
                    }
                    st.VENDOR = wksheet.Cells[i, 191].text; //Vendor				->VENDOR

                    

                    //Trafficpermhz
                    if (double.TryParse(wksheet.Cells[i, 189].text, out xc))  //    ->Bandwidth
                    {						
                        st.Trafficpermhz = (st.Volume/xc);
                    }


                    //siteDB.Add(st);
                    //siteDB.Append(st);
                    siteDB =InsertInOrder(siteDB, st);


                    //---------------------------------
                    //add items to the listview control
                    //---------------------------------
                    idx += 1;
                    lstitem = lstVwSiteDB.Items.Add(idx.ToString());
                    lstitem.SubItems.Add(st.SiteID);  //1
                    lstitem.SubItems.Add(st.CellID);  //2
                    lstitem.SubItems.Add(st.SITE_NAME);  //3
                    lstitem.SubItems.Add(st.Configuration); //4
                    lstitem.SubItems.Add(st.Bandwidth);   //5

                    //increament counters
                    st.cell_cnt += 1;
                    st.speed_num+= st.Speed;
                }

                

                //------Allow the system to refresh screen---
                if ((j % 50) == 0 && (i < j))
                {
                    System.Threading.Thread.Sleep(50);
                }
                //-------------------------------------------

            }

            // Clean up: Close workbook and quit Excel application
            wkbook.Close(false);
            excelApp.Quit();

            // --------------------
            // Release COM objects
            // --------------------
            //-->System.Runtime.InteropServices.Marshal.ReleaseComObject(range);
            //System.Runtime.InteropServices.Marshal.ReleaseComObject(wksheet);
            //System.Runtime.InteropServices.Marshal.ReleaseComObject(wkbook);
            //System.Runtime.InteropServices.Marshal.ReleaseComObject(excelApp);

            done = true;
            return done;
        }

        static List<LTESite> InsertInOrder(List<LTESite> SiteDBlist, LTESite element)
        {
            bool fd = false;
            int index = Binary_Search(SiteDBlist,element,out fd); // Perform a binary search.
            if (fd)
            {
                SiteDBlist.Insert(index, element); // Insert the element at the correct position.
            }
            else
            {
                if (index >= 0)
                {
                    if (string.Compare(SiteDBlist[index].SiteID, element.SiteID) < 0)
                    {
                        SiteDBlist.Insert(index+1, element); // Insert the element at after current position.
                    }
                    else
                    {
                        SiteDBlist.Insert(index - 0, element); // Insert the element at before current position.
                    }
                }
                else
                {
                    // Get the insertion index if element is not found.
                    index = SiteDBlist.Count;
                    SiteDBlist.Insert(index, element); // Insert the element at the correct position.
                }
            }
            return SiteDBlist;
        }

        static int Binary_Search(List<LTESite> SiteDBlist, LTESite element, out bool found)
        {
            int left = 0;
            int right = SiteDBlist.Count - 1;
            int middle= -1;
            bool fd = false;

            if (SiteDBlist.Count == 0)
            {
                middle = -1;
            }
            else { 
                while (left <= right)
                {
                    middle = (int)(left + (right - left) / 2); // Prevents overflow.

                    if (SiteDBlist[middle].SiteID == element.SiteID)
                    {
                        fd = true;
                        found = fd;
                        return middle; // Target found.
                    }
                    else if (string.Compare(SiteDBlist[middle].SiteID,element.SiteID)<0)
                    {
                        left = middle + 1; // Narrow search to the right half.
                    }
                    else
                    {
                        right = middle - 1; // Narrow search to the left half.
                    }
                }
            }
            found = fd;
            return middle; // Target not found (-1), return [middle] as an estimate.
        }

        private void lnkGenerate_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            if (lnkGenerate.Enabled)
            {                 
                bool done = writeoutput();
            }
        }

        private void chkBxGenSectors_CheckedChanged(object sender, EventArgs e)
        {            
            gensectors=chkBxGenSectors.Checked;
        }

        private void chkBxLimitRange_CheckedChanged(object sender, EventArgs e)
        {

        }
    }

    public class LTESite {
        string l_CellID;
        string l_SiteID;
        string l_WCell;
        string l_SITE_NAME;
        string l_FOE;
        string l_TAC;
        string l_CI;
        string l_xTxR;
        string l_Site_Prefence;
        string l_Clutter;
        string l_ENodeBId;
        string l_REGION;
        string l_Configuration;
        string l_ONAIR_DATE;
        string l_SITE_STATUS;
        string l_Carrier_Count;
        string l_Macro_IBS;
        double l_Spectrum;
        string l_Bandwidth;
        double l_Bandwidthvalue;
        double l_LONG;
        double l_LAT;
        //sector variables
        double l_Sector_AZ;     //Sec-Azmuth
        double l_Sector_Range;  //Sec-Range
        double l_Sector_HBW;    //BW
        double l_Sector_ABH;    //ABH
        double l_Sector_MTilt;  //M Tilt
        double l_Sector_ETilt;  //E Tilt
        double l_Sector_dlRsBoost;  //dlRsBoost
        double l_Sector_PMax;   //PMax
        double l_Sector_R1;   //0-1.64KM
        double l_Sector_R2;   //1.64-3.36KM
        double l_Sector_R3;   //>3.36KM
        string l_VENDOR;

        //Performance variables
        double l_Availability;
        double l_volume;
        double l_speed;
        double l_drop;
        //decision variables
        double l_trafficpermhz;

        //internal variables
        double l_speed_num;
        int l_cell_cnt;
        

        public LTESite()
        {
            l_CellID = "";
            l_SiteID = "";
            l_WCell = "";
            l_SITE_NAME = "";
            l_FOE = "";
            l_TAC = "";
            l_CI = "";
            l_xTxR = "";
            l_Site_Prefence = "";
            l_Clutter = "";
            l_ENodeBId = "";
            l_REGION = "";
            l_Carrier_Count = "";
            l_Macro_IBS = "";
            l_Configuration = "";
            l_ONAIR_DATE = "";
            l_SITE_STATUS = "";
            l_Spectrum = 700; //default frequency
            l_Bandwidth = "";
            l_LONG = 0.0;
            l_LAT = 0.0;
            l_Sector_AZ = 32.5;   //default heading
            l_Sector_Range = 500; //default range
            l_Sector_HBW = 65.00;
            l_VENDOR = "";
            l_Availability = 0.0;
            l_volume = 0.0;
            l_speed = 0.0;
            l_drop = 0.0;
            l_trafficpermhz = 0.0;
            l_Sector_R1 = 0;
            l_Sector_R2 = 0;
            l_Sector_R3 = 0;
        }

        public string CellID{
            set{ l_CellID=value;}
            get{return l_CellID; }
        }
        public string SiteID
        {
            set { l_SiteID = value; }
            get { return l_SiteID; }
        }
        public string WCell
        {
            set { l_WCell = value; }
            get { return l_WCell; }
        }
        public string SITE_NAME
        {
            set { l_SITE_NAME = value; }
            get { return l_SITE_NAME; }
        }
        public string FOE
        {
            set { l_FOE = value; }
            get { return l_FOE; }
        }
        public string TAC
        {
            set { l_TAC = value; }
            get { return l_TAC; }
        }
        public string CI
        {
            set { l_CI = value; }
            get { return l_CI; }
        }
        public string xTxR
        {
            set { l_xTxR = value; }
            get { return l_xTxR; }
        }
        public string Site_Prefence
        {
            set { l_Site_Prefence = value; }
            get { return l_Site_Prefence; }
        }
        public string Clutter
        {
            set { l_Clutter = value; }
            get { return l_Clutter; }
        }
        public string ENodeBId
        {
            set { l_ENodeBId = value; }
            get { return l_ENodeBId; }
        }
        public string REGION
        {
            set { l_REGION = value; }
            get { return l_REGION; }
        }
        public string Carrier_Count
        {
            set { l_Carrier_Count = value; }
            get { return l_Carrier_Count; }
        }
        public string Macro_IBS
        {
            set { l_Macro_IBS = value; }
            get { return l_Macro_IBS; }
        }
        public string Configuration
        {
            set { l_Configuration = value; }
            get { return l_Configuration; }
        }
        public string ONAIR_DATE
        {
            set { l_ONAIR_DATE = value; }
            get { return l_ONAIR_DATE; }
        }
        public string SITE_STATUS
        {
            set { l_SITE_STATUS = value; }
            get { return l_SITE_STATUS; }
        }
        
        public double Spectrum
        {
            set { l_Spectrum = value; }
            get { return l_Spectrum; }
        }
        public string Bandwidth
        {
            set { l_Bandwidth = value; }
            get { return l_Bandwidth; }
        }
        public double Bandwidthvalue
        {
            set { l_Bandwidthvalue = value; }
            get { return l_Bandwidthvalue; }
        }
        public double LONG
        {
            set { l_LONG = value; }
            get { return l_LONG; }
        }
        public double LAT
        {
            set { l_LAT = value; }
            get { return l_LAT; }
        }
        public double Sector_AZ
        {
            set { l_Sector_AZ = value; }
            get { return l_Sector_AZ; }
        }
        public double Sector_Range
        {
            set { l_Sector_Range = value; }
            get { return l_Sector_Range; }
        }
        public double Sector_HBW
        {
            set { l_Sector_HBW = value; }
            get { return l_Sector_HBW; }
        }
        public double Sector_ABH
        {
            set { l_Sector_ABH = value; }
            get { return l_Sector_ABH; }
        }
        public double Sector_MTilt
        {
            set { l_Sector_MTilt = value; }
            get { return l_Sector_MTilt; }
        }
        public double Sector_ETilt
        {
            set { l_Sector_ETilt = value; }
            get { return l_Sector_ETilt; }
        }
        public double Sector_dlRsBoost
        {
            set { l_Sector_dlRsBoost = value; }
            get { return l_Sector_dlRsBoost; }
        }
        public double Sector_PMax
        {
            set { l_Sector_PMax = value; }
            get { return l_Sector_PMax; }
        }
        //l_Sector_R1
        public double Sector_R1
        {
            set { l_Sector_R1 = value; }
            get { return l_Sector_R1; }
        }
        //l_Sector_R2
        public double Sector_R2
        {
            set { l_Sector_R2 = value; }
            get { return l_Sector_R2; }
        }
        //l_Sector_R3
        public double Sector_R3
        {
            set { l_Sector_R3 = value; }
            get { return l_Sector_R3; }
        }

        public string VENDOR
        {
            set { l_VENDOR = value; }
            get { return l_VENDOR; }
        }

        public double Availability
        {
            set { l_Availability = value; }
            get { return l_Availability; }
        }
        public double Volume
        {
            set { l_volume = value; }
            get { return l_volume; }
        }
        public double Speed
        {
            set { l_speed = value; }
            get { return l_speed; }
        }
        public double Drop
        {
            set { l_drop = value; }
            get { return l_drop; }
        }
        public double Trafficpermhz
        {
            set { l_trafficpermhz = value; }
            get { return l_trafficpermhz; }
        }
        public double speed_num
        {
            set { l_speed_num = value; }
            get { return l_speed_num; }
        }
        public int cell_cnt
        {
            set { l_cell_cnt = value; }
            get { return l_cell_cnt; }
        }

        public double speed_avg() {
            if (l_cell_cnt > 0)
            {
                return (l_speed_num / l_cell_cnt);
            }
            else {
                return l_speed_num;
            }
        }

        public string getdescription() {
            string desc="";
            desc += "<br/><i>l_CellID:  " + l_CellID+"</i>";
            desc += "<br/>SiteID:  " + l_SiteID;
            desc += "<br/>WCell:  " + l_WCell;
            desc += "<br/>SITE_NAME:  " + l_SITE_NAME;
            desc += "<br/>FOE:  " + l_FOE;
            desc += "<br/>TAC:  " + l_TAC;
            desc += "<br/>CI:  " + l_CI;
            desc += "<br/>xTxR:  " + l_xTxR;
            desc += "<br/>Site_Prefence:  " + l_Site_Prefence;
            desc += "<br/>REGION:  " + l_REGION;
            desc += "<br/>Carrier_Count:  " + l_Carrier_Count;
            desc += "<br/>Macro_IBS:  " + l_Macro_IBS;
            desc += "<br/>Configuration:  " + l_Configuration;
            desc += "<br/>ONAIR_DATE:  " + l_ONAIR_DATE;
            desc += "<br/>SITE_STATUS:  " + l_SITE_STATUS;
            desc += "<br/>Spectrum:  " + l_Spectrum;
            desc += "<br/>Bandwidth:  " + l_Bandwidth;
            desc += "<br/>vendor  " + VENDOR;
            desc += "<br/>RNA:  " + l_Availability.ToString();
            desc += "<br/>Data Volume (MB):  " + l_volume.ToString();
            if (l_cell_cnt > 0)
            {
                desc += "<br/>Speed-avg (Mbps) :  " + (l_speed_num / l_cell_cnt).ToString(); // l_speed
            }
            else {
                desc += "<br/>Speed (Mbps) :  " + (l_speed).ToString(); // l_speed
            }
            desc += "<br/>PS_Drop :  " + l_drop.ToString();
            desc += "<br/>Trafficpermhz: " + l_trafficpermhz.ToString();
            return desc;
        }

        public string getsectordesc()
        {
            string desc = "";
            desc += "<br/><i>l_CellID:  " + l_CellID + "</i>";
            desc += "<br/>SiteID:  " + l_SiteID;
            desc += "<br/>WCell:  " + l_WCell;
            desc += "<br/>SITE_NAME:  " + l_SITE_NAME;
            desc += "<br/>";
            desc += "<br/>Spectrum:  " + l_Spectrum;
            desc += "<br/>Bandwidth:  " + l_Bandwidth;
            desc += "<br/>Sec-Azmuth:  " + l_Sector_AZ;
            desc += "<br/>Sec-range:  " + l_Sector_Range;
            desc += "<br/>ABH:  " + l_Sector_ABH;
            desc += "<br/>M Tilt:  " + l_Sector_MTilt;
            desc += "<br/>E Tilt:  " + l_Sector_ETilt;
            desc += "<br/>Hor BeamWidth:  " + l_Sector_HBW;
            desc += "<br/>dlRsBoost:  " + l_Sector_dlRsBoost;
            desc += "<br/>PMax(W):  " + l_Sector_PMax;
            desc += "<br/>0-1.64KM(%):  " + l_Sector_R1;
            desc += "<br/>1.64-3.36KM(%):  " + l_Sector_R2;
            desc += "<br/>gt 3.36KM(%):  " + l_Sector_R3;
            desc += "<br/>speed(Mbps):  " + l_speed;
            
            desc += "<br/>";
            desc += "<br/>ONAIR_DATE:  " + l_ONAIR_DATE;
            desc += "<br/>SITE_STATUS:  " + l_SITE_STATUS;
            return desc;
        }
    }
}





public class KmlSectorGenerator
{
    XmlElement XmlLTE_Sector;
    /// <summary>
    /// constructor
    /// </summary>
    public KmlSectorGenerator() {
        
    }

    /// <summary>
    /// Generates a KML Polygon string for a circular sector.
    /// </summary>
    /// <param name="LteDocument">Document reference to append the sector</param>
    /// <param name="centerLat">Latitude of the center point (in degrees).</param>
    /// <param name="centerLon">Longitude of the center point (in degrees).</param>
    /// <param name="radius">Radius of the sector (in meters).</param>
    /// <param name="startAzimuth">The starting angle of the sector from North, clockwise (in degrees).</param>
    /// <param name="endAzimuth">The ending angle of the sector from North, clockwise (in degrees).</param>
    /// <param name="placemarkName">The name for the KML Placemark.</param>
    /// <param name="steps">The number of points to calculate for the arc, affecting smoothness.</param>
    /// <returns>A string containing the KML for the sector.</returns>
    public XmlElement CreateKmlSector(XmlDocument LteDocument, double centerLat, double centerLon, double radius, double startAzimuth, double endAzimuth, LTESite celldata, string placemarkName = "KML Sector", int steps = 64)
    {
        var sb = new StringBuilder();
        // Use InvariantCulture for consistent number formatting (e.g., using '.' as decimal separator)
        var culture = CultureInfo.InvariantCulture;



        // ----------------------------
        // Build the Cordinates first
        // ----------------------------
        // 1. Add the center point
        sb.AppendFormat(culture, "{0},{1},0 \n", centerLon, centerLat);

        // Ensure azimuths are in the range [0, 360]
        startAzimuth = startAzimuth % 360;
        endAzimuth = endAzimuth % 360;

        // Handle cases where the sector crosses the 360-degree line
        if (endAzimuth < startAzimuth)
        {
            endAzimuth += 360;
        }

        double angleStep = (endAzimuth - startAzimuth) / steps;

        // 2. Calculate and add points along the arc
        for (int i = 0; i <= steps; i++)
        {
            double currentAngle = startAzimuth + (i * angleStep);
            var point = GetDestinationPoint(centerLat, centerLon, radius, currentAngle);
            sb.AppendFormat(culture, "{0},{1},0 \n", point.lon, point.lat);
        }

        // 3. Add the center point again to close the polygon
        sb.AppendFormat(culture, "{0},{1},0 \n", centerLon, centerLat);




        // -----------------------------------
        // Next, Create the placemark element
        // -----------------------------------
        XmlLTE_Sector = LteDocument.CreateElement("Placemark");
        //--name
        XmlElement secname = LteDocument.CreateElement("name");
        secname.InnerText = placemarkName;       //elementname=SiteID
        XmlLTE_Sector.AppendChild(secname);

        //celldata.description
        XmlElement desc = LteDocument.CreateElement("description");
        desc.InnerText = "description <br/>" + celldata.getsectordesc() + "";
        XmlLTE_Sector.AppendChild(desc);


        XmlElement secplacemarkStyle = LteDocument.CreateElement("styleUrl");
        switch (celldata.Spectrum) {
            case 800: {
                    secplacemarkStyle.InnerText = "#SectorplacemarkStyle800";
                    break;
                }
            case 900:
                {
                    secplacemarkStyle.InnerText = "#SectorplacemarkStyle900";
                    break;
                }
            case 1800:
                {
                    secplacemarkStyle.InnerText = "#SectorplacemarkStyle1800";
                    break;
                }
            case 2100:
                {
                    secplacemarkStyle.InnerText = "#SectorplacemarkStyle2100";
                    break;
                }
            case 2300:
                {
                    secplacemarkStyle.InnerText = "#SectorplacemarkStyle2300";
                    break;
                }
            case 2600:
                {
                    secplacemarkStyle.InnerText = "#SectorplacemarkStyle2600";
                    break;
                }
            default:
                {
                    secplacemarkStyle.InnerText = "#SectorplacemarkStyledefault";
                    break;
                }
        }
        if (celldata.Speed < 3.00) {
            //speed is less than 3Mbps
            secplacemarkStyle.InnerText = "SectorplacemarkStylelow";
        }
        XmlLTE_Sector.AppendChild(secplacemarkStyle);


        //----------Polygon--------------------
        XmlElement secPolygon = LteDocument.CreateElement("Polygon");
        //--extrude
        XmlElement secextrude = LteDocument.CreateElement("extrude");
        secextrude.InnerText = "1";
        secPolygon.AppendChild(secextrude);
        //--extrude
        XmlElement secaltitudeMode = LteDocument.CreateElement("altitudeMode");
        secaltitudeMode.InnerText = "relativeToGround";
        secPolygon.AppendChild(secaltitudeMode);
        
        //--outerBoundaryIs
        XmlElement secouterBoundaryIs = LteDocument.CreateElement("outerBoundaryIs");
        XmlElement secLinearRing = LteDocument.CreateElement("LinearRing");
        XmlElement seccoordinates = LteDocument.CreateElement("coordinates");
        seccoordinates.InnerText = sb.ToString();
        secLinearRing.AppendChild(seccoordinates);
        secouterBoundaryIs.AppendChild(secLinearRing);
        secPolygon.AppendChild(secouterBoundaryIs);
        XmlLTE_Sector.AppendChild(secPolygon);
        //----------------------------------

        return XmlLTE_Sector;
    }

    /// <summary>
    /// Calculates a destination point given a starting point, distance, and bearing.
    /// This uses the Haversine formula for spherical geometry.
    /// </summary>
    /// <param name="lat">Start latitude in degrees.</param>
    /// <param name="lon">Start longitude in degrees.</param>
    /// <param name="distanceMeters">Distance in meters.</param>
    /// <param name="bearingDegrees">Bearing from North, clockwise, in degrees.</param>
    /// <returns>A tuple containing the destination latitude and longitude.</returns>
    private static (double lat, double lon) GetDestinationPoint(double lat, double lon, double distanceMeters, double bearingDegrees)
    {
        const double EarthRadius = 6371000; // Earth radius in meters

        double latRad = ToRadians(lat);
        double lonRad = ToRadians(lon);
        double bearingRad = ToRadians(bearingDegrees);
        double angularDistance = distanceMeters / EarthRadius;

        double destLatRad = Math.Asin(Math.Sin(latRad) * Math.Cos(angularDistance) +
                                       Math.Cos(latRad) * Math.Sin(angularDistance) * Math.Cos(bearingRad));

        double destLonRad = lonRad + Math.Atan2(Math.Sin(bearingRad) * Math.Sin(angularDistance) * Math.Cos(latRad),
                                                Math.Cos(angularDistance) - Math.Sin(latRad) * Math.Sin(destLatRad));

        return (ToDegrees(destLatRad), ToDegrees(destLonRad));
    }

    private static double ToRadians(double degrees) => degrees * Math.PI / 180.0;
    private static double ToDegrees(double radians) => radians * 180.0 / Math.PI;
}
