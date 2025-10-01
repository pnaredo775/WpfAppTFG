using System.Collections.ObjectModel;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using ClosedXML.Excel;
using Microsoft.Win32;


namespace WpfAppTFG
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        #region CAMPOS
        public XLWorkbook datosSolares { get; set; }
        public string ruta { get; set; }
        private bool PrecioCTE { get; set; }
        public string rutaCopiaTrabajo { get; set; }


        #endregion

        public MainWindow()
        {
            InitializeComponent();
            this.Width = 784;
            this.Height = 450;

            groupBoxFV.IsEnabled = false;
            groupBoxBC.IsEnabled = false;
            groupBoxCP.IsEnabled = false;
            groupBoxTV.IsEnabled = false;
            groupBoxCCP.IsEnabled = false;
            groupBoxCF.IsEnabled = false;

            dataGridResultados.ItemsSource = new ObservableCollection<Resultados>();

            textBoxExcel.IsReadOnly = true;

            comboBoxTsalida.ItemsSource = new List<double> { 50, 120, 180, 250 };
        }

        private void btnAceptar_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                double T_trabajo = (double)comboBoxTsalida.SelectedItem;


                double Superficie = double.Parse(textBoxSuperficie.Text, CultureInfo.InvariantCulture);
                double COP = double.Parse(textBoxCop.Text, CultureInfo.InvariantCulture);
                double inversionInicialAlm = double.Parse(txtAlmInversion.Text, CultureInfo.InvariantCulture);
                double costeMantenimientoAlm = double.Parse(txtAlmCosteMantenimiento.Text, CultureInfo.InvariantCulture);


                int intEFV = 13;
                int intEGENCP = 14;
                int intEGENTV = 15;
                int intEGENCF = 16;
                int intEGENCCP = 17;

                List<Resultados> resultadosTotales = new List<Resultados>();

                string rutaOriginal = ruta;

                var tmpDir = Path.GetTempPath();
                var tmpName = Path.GetFileNameWithoutExtension(rutaOriginal) + "_work_" + Guid.NewGuid().ToString("N") + ".xlsx";
                rutaCopiaTrabajo = Path.Combine(tmpDir, tmpName);
                File.Copy(rutaOriginal, rutaCopiaTrabajo, overwrite: true);

                XLWorkbook wbeExcel = new XLWorkbook(rutaCopiaTrabajo);

                List<Resultados> resultadosAnteriores = dataGridResultados.ItemsSource as List<Resultados>;

                double? capacidadFVBC = resultadosAnteriores?.FirstOrDefault(r => r.Tecnologia == "FV + BC")?.Almacenamiento;
                double? capacidadFVR = resultadosAnteriores?.FirstOrDefault(r => r.Tecnologia == "FV + Resistencia")?.Almacenamiento;
                double? capacidadCP = resultadosAnteriores?.FirstOrDefault(r => r.Tecnologia == "Captadores Planos")?.Almacenamiento;
                double? capacidadTV = resultadosAnteriores?.FirstOrDefault(r => r.Tecnologia == "Tubo de vacio")?.Almacenamiento;
                double? capacidadCF = resultadosAnteriores?.FirstOrDefault(r => r.Tecnologia == "Colector Fresnel")?.Almacenamiento;
                double? capacidadCCP = resultadosAnteriores?.FirstOrDefault(r => r.Tecnologia == "Cilindro Parabolico")?.Almacenamiento;
                double? capacidadFVBCR = resultadosAnteriores?.FirstOrDefault(r => r.Tecnologia == "FV + BC & R")?.Almacenamiento;


                //FV BOMBA DE CALOR
                if (checkBoxFVBC.IsChecked == true)
                {
                    double inversionInicialFV = double.Parse(txtFVInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoFV = double.Parse(txtFVCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double vidaUtilFV = double.Parse(txtFVidaUtil.Text, CultureInfo.InvariantCulture);
                    double valorResiudalFV = double.Parse(txtFValorResidual.Text, CultureInfo.InvariantCulture);

                    ParametrosEconomicos economiaFV = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialFV,
                        CosteMantenimiento = costeMantenimientoFV,
                        VidaUtil = vidaUtilFV,
                        ValorResidual = valorResiudalFV,
                    };

                    double inversionInicialBC = double.Parse(txtBCInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoBC = double.Parse(txtBCCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double valorResiudalBC = double.Parse(txtBCValorResidual.Text, CultureInfo.InvariantCulture);

                    ParametrosEconomicos economiaBC = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialBC,
                        CosteMantenimiento = costeMantenimientoBC,
                        ValorResidual = valorResiudalBC,

                    };

                    Resultados FVBomba = Class1.CalculoFVTermico("FV + BC", COP, Superficie, capacidadFVBC, economiaFV, economiaBC, inversionInicialAlm, costeMantenimientoAlm, wbeExcel, intEFV, 2, 27);
                    resultadosTotales.Add(FVBomba);
                }

                //FV RESISTENCIA
                if (checkBoxFVR.IsChecked == true)
                {
                    double inversionInicialFV = double.Parse(txtFVInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoFV = double.Parse(txtFVCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double vidaUtilFV = double.Parse(txtFVidaUtil.Text, CultureInfo.InvariantCulture);
                    double valorResiudalFV = double.Parse(txtFValorResidual.Text, CultureInfo.InvariantCulture);


                    ParametrosEconomicos economiaFV = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialFV,
                        CosteMantenimiento = costeMantenimientoFV,
                        VidaUtil = vidaUtilFV,
                        ValorResidual = valorResiudalFV,
                    };

                    double inversionInicialR = 0;
                    double costeMantenimientoR = 0;
                    double valorResiudalR = 0;

                    ParametrosEconomicos economiaR = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialR,
                        CosteMantenimiento = costeMantenimientoR,
                        ValorResidual = valorResiudalR,
                    };

                    Resultados FVResistencia = Class1.CalculoFVTermico("FV + Resistencia", 1, Superficie, capacidadFVR, economiaFV, economiaR, inversionInicialAlm, costeMantenimientoAlm, wbeExcel, intEFV, 3, 28);
                    resultadosTotales.Add(FVResistencia);

                }

                // FV + Bomba de Calor y Resistencia
                if (checkBoxFVBCR.IsChecked == true)
                {
                    double inversionInicialFV = double.Parse(txtFVInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoFV = double.Parse(txtFVCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double vidaUtilFV = double.Parse(txtFVidaUtil.Text, CultureInfo.InvariantCulture);
                    double valorResiudalFV = double.Parse(txtFValorResidual.Text, CultureInfo.InvariantCulture);

                    ParametrosEconomicos economiaFV = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialFV,
                        CosteMantenimiento = costeMantenimientoFV,
                        VidaUtil = vidaUtilFV,
                        ValorResidual = valorResiudalFV,
                    };

                    double inversionInicialR = 0;
                    double costeMantenimientoR = 0;
                    double valorResiudalR = 0;

                    ParametrosEconomicos economiaR = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialR,
                        CosteMantenimiento = costeMantenimientoR,
                        ValorResidual = valorResiudalR,
                    };

                    double inversionInicialBC = double.Parse(txtBCInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoBC = double.Parse(txtBCCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double valorResiudalBC = double.Parse(txtBCValorResidual.Text, CultureInfo.InvariantCulture);

                    ParametrosEconomicos economiaBC = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialBC,
                        CosteMantenimiento = costeMantenimientoBC,
                        ValorResidual = valorResiudalBC,

                    };

                    Resultados FVBCR = Class1.CalculoFVTermicoMixto("FV + BC & R", COP, 1, T_trabajo, Superficie, capacidadFVBCR, economiaFV, economiaBC, economiaR, inversionInicialAlm, costeMantenimientoAlm, wbeExcel, intEFV, 4, 32);
                    resultadosTotales.Add(FVBCR);

                }

                // Captadores Planos (CP)
                if (checkBoxCP.IsChecked == true)
                {
                    double inversionInicialCP = double.Parse(txtCPInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoCP = double.Parse(txtCPCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double vidaUtilCP = double.Parse(txtCPVidaUtil.Text, CultureInfo.InvariantCulture);
                    double valorResiudalCP = double.Parse(txtCPValorResidual.Text, CultureInfo.InvariantCulture);

                    ParametrosEconomicos economiaCP = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialCP,
                        CosteMantenimiento = costeMantenimientoCP,
                        VidaUtil = vidaUtilCP,
                        ValorResidual = valorResiudalCP,
                    };

                    Resultados RCP = Class1.CalculoTermico("Captadores Planos", Superficie, capacidadCP, economiaCP, inversionInicialAlm, costeMantenimientoAlm, wbeExcel, intEGENCP, 5, 30);
                    resultadosTotales.Add(RCP);

                }

                // Captadores Tubo de Vacío (TV)
                if (checkBoxTV.IsChecked == true)
                {
                    double inversionInicialTV = double.Parse(txtTVInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoTV = double.Parse(txtTVCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double vidaUtilTV = double.Parse(txtTVVidaUtil.Text, CultureInfo.InvariantCulture);
                    double valorResiudalTV = double.Parse(txtTVValorResidual.Text, CultureInfo.InvariantCulture);

                    ParametrosEconomicos economiaTV = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialTV,
                        CosteMantenimiento = costeMantenimientoTV,
                        VidaUtil = vidaUtilTV,
                        ValorResidual = valorResiudalTV,
                    };

                    Resultados RTV = Class1.CalculoTermico("Tubo de vacio", Superficie, capacidadTV, economiaTV, inversionInicialAlm, costeMantenimientoAlm, wbeExcel, intEGENTV, 6, 31);
                    resultadosTotales.Add(RTV);
                }

                // Colector Fresnel (CF)
                if (checkBoxCF.IsChecked == true)
                {
                    double inversionInicialCF = double.Parse(txtCFInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoCF = double.Parse(txtCFCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double vidaUtilCF = double.Parse(txtCFVidaUtil.Text, CultureInfo.InvariantCulture);
                    double valorResiudalCF = double.Parse(txtCFValorResidual.Text, CultureInfo.InvariantCulture);

                    ParametrosEconomicos economiaCF = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialCF,
                        CosteMantenimiento = costeMantenimientoCF,
                        VidaUtil = vidaUtilCF,
                        ValorResidual = valorResiudalCF,
                    };


                    Resultados FVResistencia = Class1.CalculoTermico("Colector Fresnel", Superficie, capacidadCF, economiaCF, inversionInicialAlm, costeMantenimientoAlm, wbeExcel, intEGENCF, 7, 33);
                    resultadosTotales.Add(FVResistencia);
                }

                // Colectores Cilindro Parabólicos (CCP)
                if (checkBoxCCP.IsChecked == true)
                {
                    double inversionInicialCCP = double.Parse(txtCCPInversion.Text, CultureInfo.InvariantCulture);
                    double costeMantenimientoCCP = double.Parse(txtCCPCosteMantenimiento.Text, CultureInfo.InvariantCulture);
                    double vidaUtilCCP = double.Parse(txtCCPVidaUtil.Text, CultureInfo.InvariantCulture);
                    double valorResiudalCCP = double.Parse(txtCCPValorResidual.Text, CultureInfo.InvariantCulture);

                    ParametrosEconomicos economiaCCP = new ParametrosEconomicos
                    {
                        InversionInicial = inversionInicialCCP,
                        CosteMantenimiento = costeMantenimientoCCP,
                        VidaUtil = vidaUtilCCP,
                        ValorResidual = valorResiudalCCP,
                    };


                    Resultados RCCP = Class1.CalculoTermico("Cilindro Parabolico", Superficie, capacidadCCP, economiaCCP, inversionInicialAlm, costeMantenimientoAlm, wbeExcel, intEGENCCP, 8, 34);
                    resultadosTotales.Add(RCCP);
                }

                dataGridResultados.ItemsSource = resultadosTotales;

                foreach (var column in dataGridResultados.Columns.OfType<DataGridTextColumn>())
                {
                    if (column.Binding is Binding binding)
                    {
                        binding.StringFormat = "F2"; // o "N2" si quieres separador de miles
                    }
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
        }
        private void ButtonExportar_Click(object sender, RoutedEventArgs e)
        {

            var result = OpenExcel("Seleccione el archivo Excel");

            if (result != null)   // o: if (result.HasValue)
            {
                var (workbook, filePath) = result.Value;   // <-- aquí ya NO es nullable
                datosSolares = workbook;
                ruta = filePath;
                textBoxExcel.Text = filePath;
            }
            else
            {
                textBoxExcel.Text = "";
            }

        }
        public (XLWorkbook workbook, string filePath)? OpenExcel(string title)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Libro Excel (*.xlsx)|*.xlsx",
                Title = title
            };

            if (openFileDialog.ShowDialog() == true)  // en WPF devuelve bool? no DialogResult
            {
                string filePath = openFileDialog.FileName;

                try
                {
                    XLWorkbook workbook = new XLWorkbook(filePath);
                    return (workbook, filePath);
                }
                catch (System.Exception ex)
                {
                    MessageBox.Show("Error al abrir o procesar el archivo Excel:\n" + ex.Message,
                                    "Error",
                                    MessageBoxButton.OK,
                                    MessageBoxImage.Error);
                }
            }

            return null; // si se cancela o falla
        }
        private void CheckBoxes_CheckedChanged(object sender, EventArgs e)
        {
            bool fvbc = checkBoxFVBC.IsChecked == true;
            bool fvr = checkBoxFVR.IsChecked == true;
            bool fvbcr = checkBoxFVBCR.IsChecked == true;

            groupBoxFV.IsEnabled = fvbc || fvr || fvbcr;
            groupBoxBC.IsEnabled = fvbc || fvbcr;

            groupBoxCP.IsEnabled = checkBoxCP.IsChecked == true;
            groupBoxTV.IsEnabled = checkBoxTV.IsChecked == true;
            groupBoxCCP.IsEnabled = checkBoxCCP.IsChecked == true;
            groupBoxCF.IsEnabled = checkBoxCF.IsChecked == true;
        }
        private void comboBoxTsalida_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!IsLoaded) return;

            // Desmarcar todo
            checkBoxFVBC.IsChecked = false;
            checkBoxFVR.IsChecked = false;
            checkBoxCP.IsChecked = false;
            checkBoxTV.IsChecked = false;
            checkBoxCCP.IsChecked = false;
            checkBoxCF.IsChecked = false;
            checkBoxFVBCR.IsChecked = false;

            // Obtener valor seleccionado (los items son ComboBoxItem)
            double seleccion = (double)comboBoxTsalida.SelectedItem;

            // Deshabilitar/habilitar según temperatura
            if (seleccion == 50)
            {
                checkBoxCCP.IsEnabled = false;
                checkBoxCF.IsEnabled = false;
                checkBoxFVBCR.IsEnabled = false;

                checkBoxCP.IsEnabled = true;
                checkBoxTV.IsEnabled = true;
                checkBoxFVBC.IsEnabled = true;
                checkBoxFVR.IsEnabled = true;
            }
            else if (seleccion == 120)
            {
                checkBoxFVBC.IsEnabled = false;
                checkBoxCP.IsEnabled = false;
                checkBoxCCP.IsEnabled = false;

                checkBoxTV.IsEnabled = true;
                checkBoxCF.IsEnabled = true;
                checkBoxFVR.IsEnabled = true;
                checkBoxFVBCR.IsEnabled = true;
            }
            else if (seleccion == 180 || seleccion == 250)
            {
                checkBoxFVBC.IsEnabled = false;
                checkBoxCP.IsEnabled = false;
                checkBoxTV.IsEnabled = false;

                checkBoxFVR.IsEnabled = true;
                checkBoxFVBCR.IsEnabled = true;
                checkBoxCCP.IsEnabled = true;
                checkBoxCF.IsEnabled = true;
            }
            else
            {
                // Por defecto, habilita todo
                checkBoxFVBC.IsEnabled = true;
                checkBoxFVR.IsEnabled = true;
                checkBoxCP.IsEnabled = true;
                checkBoxTV.IsEnabled = true;
                checkBoxCCP.IsEnabled = true;
                checkBoxCF.IsEnabled = true;
            }
        }
        private void buttonCancelar_Click(object sender, EventArgs e)
        {
            dataGridResultados.ItemsSource = null;
            dataGridResultados.Items.Refresh();
            // Si quieres dejarlo listo para recibir datos:
            dataGridResultados.ItemsSource = new ObservableCollection<Resultados>();

            // Habilitar/Deshabilitar controles (Enabled -> IsEnabled)
            //Importar.IsEnabled = true;          // si es un Button u otro control
            comboBoxTsalida.IsEnabled = true;

            // ReadOnly en TextBox (ReadOnly -> IsReadOnly)
            textBoxExcel.IsReadOnly = true;
        }
        private void buttonExxportar_Click(object sender, EventArgs e)
        {

            string rutaTemporal = rutaCopiaTrabajo;

            using (var wb = new XLWorkbook(rutaTemporal))
            {
                wb.Save();

                var saveFileDialog = new SaveFileDialog
                {
                    Title = "Guardar archivo Excel",
                    Filter = "Archivo Excel (*.xlsx)|*.xlsx",
                    FileName = "Resultados.xlsx"
                };

                if (saveFileDialog.ShowDialog() == true) // en WPF devuelve bool?
                {
                    try
                    {
                        File.Copy(rutaTemporal, saveFileDialog.FileName, overwrite: true);
                        MessageBox.Show(
                            "Archivo exportado correctamente.",
                            "Éxito",
                            MessageBoxButton.OK,
                            MessageBoxImage.Information
                        );
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(
                            "Error al exportar el archivo: " + ex.Message,
                            "Error",
                            MessageBoxButton.OK,
                            MessageBoxImage.Error
                        );
                    }
                }
            }
        }
        private void CheckBox_CheckedChanged(object sender, RoutedEventArgs e)
        {
            var check = sender as CheckBox;
            PrecioCTE = check.IsChecked == true;

            if (PrecioCTE) // marcado
            {
                txtPrecioKWh.IsEnabled = true;
            }
            else // desmarcado
            {
                txtPrecioKWh.Text = string.Empty;
                txtPrecioKWh.IsEnabled = false;
            }
        }
        private void dataGridResultados_AutoGeneratingColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            var prop = typeof(Resultados).GetProperty(e.PropertyName, BindingFlags.Public | BindingFlags.Instance);
            if (prop == null) return;

            // [DisplayName("...")]
            var dn = prop.GetCustomAttributes(typeof(DisplayNameAttribute), true)
                         .OfType<DisplayNameAttribute>()
                         .FirstOrDefault();
            if (dn != null && !string.IsNullOrWhiteSpace(dn.DisplayName))
            {
                e.Column.Header = dn.DisplayName;
                return;
            }

            // [Display(Name="...")] (por si usas DataAnnotations)
            var disp = prop.GetCustomAttributes(typeof(DisplayAttribute), true)
                           .OfType<DisplayAttribute>()
                           .FirstOrDefault();
            if (disp != null && !string.IsNullOrWhiteSpace(disp.Name))
            {
                e.Column.Header = disp.Name;
            }
        }
    }
}