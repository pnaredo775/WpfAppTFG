using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using ClosedXML.Excel;

namespace WpfAppTFG
{
    public class Class1
    {

        #region FV
        public static Resultados CalculoFVTermico(string tecnologia, double eficienciaTermica, double superficieCaptadora, double? capacidadUsuario, ParametrosEconomicos parametrosEconomicosFV, ParametrosEconomicos parametrosEconomicosConversor, double inversioInicialAlm, double costeMantenimientoAlm , XLWorkbook wb, int EFV, int EGEN, int DEMANDA)
        {
            double capacidad = CalculosFVTermicoAlmacenamientoIlimitado(eficienciaTermica, superficieCaptadora, wb, EFV);

            if (capacidadUsuario.HasValue) { capacidad = capacidadUsuario.Value; }

            Resultados resultados = CalcularFVTermicoAlmacenamiento(tecnologia, eficienciaTermica, parametrosEconomicosFV, parametrosEconomicosConversor, inversioInicialAlm, costeMantenimientoAlm, wb, superficieCaptadora, capacidad, EFV, EGEN, DEMANDA);

            return resultados;
        }

        public static double CalculosFVTermicoAlmacenamientoIlimitado(double eficienciaTermica, double superficieCaptadora, XLWorkbook wb, int EFV)
        {
            try
            {


                var hojaSolares = wb.Worksheet(1);

                double DemandaTotal_kWh = 0.0;
                double EgeneradaTotal_kWh = 0.0;
                double EgeneradaDirectaTotal_kWh = 0.0;
                double EgeneradaDepositoTotal_kWh = 0.0;
                double EnergiaAlmacenada_kWh = 0.0;
                double DemandacubiertaDepositoTotal_kWh = 0.0;
                double ExcedentesTotal_kWh = 0.0;

                for (int i = 0; i <= 8759; i++)
                {
                    var fila = hojaSolares.Row(i + 23);

                    if (!double.TryParse(fila.Cell(18).GetValue<string>(), NumberStyles.Any, CultureInfo.InvariantCulture, out double Demanda_kWh))
                        continue;

                    double Egenerada_kWhm2 = fila.Cell(EFV).GetValue<double>();

                    double Egenerada_kWh = Egenerada_kWhm2 * eficienciaTermica * superficieCaptadora;

                    double EgeneradaDirecta_kWh = Math.Min(Egenerada_kWh, Demanda_kWh);

                    double EgeneradaDeposito_kWh = Egenerada_kWh - EgeneradaDirecta_kWh;

                    EnergiaAlmacenada_kWh += EgeneradaDeposito_kWh;

                    double DemandaDeposito_kWh = Demanda_kWh - EgeneradaDirecta_kWh;

                    double DemandacubiertaDeposito_kWh = Math.Min(DemandaDeposito_kWh, EnergiaAlmacenada_kWh);
                    //EnergiaAlmacenada_kWh -= DemandacubiertaDeposito_kWh;

                    double Excedente_kWh = Egenerada_kWh - EgeneradaDirecta_kWh - EgeneradaDeposito_kWh;

                    EgeneradaTotal_kWh += Egenerada_kWh;
                    EgeneradaDirectaTotal_kWh += EgeneradaDirecta_kWh;
                    EgeneradaDepositoTotal_kWh += EgeneradaDeposito_kWh;
                    DemandaTotal_kWh += Demanda_kWh;
                    DemandacubiertaDepositoTotal_kWh += DemandacubiertaDeposito_kWh;
                    ExcedentesTotal_kWh += Excedente_kWh;
                }


                double DemandacubiertaDirectaTotal_kWh = EgeneradaDirectaTotal_kWh;

                double EgeneradaporM2_kWh = EgeneradaTotal_kWh / superficieCaptadora;
                double Cobertura = DemandaTotal_kWh == 0 ? 0 : (DemandacubiertaDirectaTotal_kWh + DemandacubiertaDepositoTotal_kWh) / DemandaTotal_kWh;
                double Rendimiento = EgeneradaTotal_kWh == 0 ? 0 : (EgeneradaDirectaTotal_kWh + EgeneradaDepositoTotal_kWh) / EgeneradaTotal_kWh;

                return EnergiaAlmacenada_kWh;
            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
                return 0;
            }

        }

        public static Resultados CalcularFVTermicoAlmacenamiento(string tecnologia, double eficienciaTermica, ParametrosEconomicos parametrosEconomicosFV, ParametrosEconomicos parametrosEconomicosConversor, double inversioInicialAlm, double costeMantenimientoAlm, XLWorkbook wb, double superficieCaptadora, double capacidad, int EFV, int EGEN, int DEMANDA)
        {
            try
            {
                var hojaSolares = wb.Worksheet(1);
                var hojaSolucion = wb.Worksheet(2);

                double DemandaTotal_kWh = 0.0;
                double EgeneradaTotal_kWh = 0.0;

                double EgeneradaDirectaTotal_kWh = 0.0;

                double EgeneradaDepositoTotal_kWh = 0.0;
                double DemandacubiertaDepositoTotal_kWh = 0.0;

                double CapacidadMaxima_kWh = capacidad;
                double EnergiaAlmacenada_kWh = capacidad * 0.1;

                double ExcedentesTotal_kWh = 0.0;

                double maxEgenerada_Wm2 = double.MinValue;

                for (int i = 0; i <= 8759; i++)
                {
                    var fila = hojaSolares.Row(i + 23);

                    var filaSolucion = hojaSolucion.Row(i + 23);

                    if (!double.TryParse(fila.Cell(18).GetValue<string>(), NumberStyles.Any, CultureInfo.InvariantCulture, out double Demanda_kWh))
                        continue;

                    double Egenerada_kWm2 = fila.Cell(EFV).GetValue<double>();

                    if (Egenerada_kWm2 > maxEgenerada_Wm2)
                    {
                        maxEgenerada_Wm2 = Egenerada_kWm2;
                    }

                    double Egenerada_kWh = Egenerada_kWm2 * eficienciaTermica * superficieCaptadora;

                    double EgeneradaDirecta_kWh = Math.Min(Egenerada_kWh, Demanda_kWh);

                    double EgeneradaDeposito_kWh = Math.Min(Egenerada_kWh - EgeneradaDirecta_kWh, CapacidadMaxima_kWh - EnergiaAlmacenada_kWh);
                    EnergiaAlmacenada_kWh += EgeneradaDeposito_kWh;

                    double Excedente_kWh = Egenerada_kWh - EgeneradaDirecta_kWh - EgeneradaDeposito_kWh;

                    double DemandaDeposito_kWh = Demanda_kWh - EgeneradaDirecta_kWh;

                    double DemandacubiertaDeposito_kWh = Math.Min(DemandaDeposito_kWh, EnergiaAlmacenada_kWh);
                    EnergiaAlmacenada_kWh -= DemandacubiertaDeposito_kWh;

                    filaSolucion.Cell(EGEN).Value = Egenerada_kWh;

                    EgeneradaTotal_kWh += Egenerada_kWh;
                    EgeneradaDirectaTotal_kWh += EgeneradaDirecta_kWh;
                    EgeneradaDepositoTotal_kWh += EgeneradaDeposito_kWh;
                    DemandacubiertaDepositoTotal_kWh += DemandacubiertaDeposito_kWh;
                    DemandaTotal_kWh += Demanda_kWh;
                    ExcedentesTotal_kWh += Excedente_kWh;

                }

                wb.Save();

                double DemandacubiertaDirectaTotal_kWh = EgeneradaDirectaTotal_kWh;

                double EgeneradaporM2_kWh = EgeneradaTotal_kWh / superficieCaptadora;
                double Cobertura = DemandaTotal_kWh == 0 ? 0 : (DemandacubiertaDirectaTotal_kWh + DemandacubiertaDepositoTotal_kWh) / DemandaTotal_kWh;
                double Rendimiento = EgeneradaTotal_kWh == 0 ? 0 : (EgeneradaDirectaTotal_kWh + EgeneradaDepositoTotal_kWh) / EgeneradaTotal_kWh;

                Resultados resultado = new Resultados
                {
                    Tecnologia = tecnologia,
                    EnergiaGenerada = EgeneradaporM2_kWh,
                    Demanda = DemandaTotal_kWh,
                    CubiertaDirecta = DemandacubiertaDirectaTotal_kWh,
                    CubiertaDeposito = DemandacubiertaDepositoTotal_kWh,
                    Cobertura = Cobertura * 100,
                    Rendimiento = Rendimiento * 100,
                    Almacenamiento = CapacidadMaxima_kWh,
                    Excedentes = ExcedentesTotal_kWh
                };

                double inversionInicialFV = parametrosEconomicosFV.InversionInicial * superficieCaptadora;
                double costeMantenimientoFV = parametrosEconomicosFV.CosteMantenimiento * superficieCaptadora;
                double valorResidualFV = parametrosEconomicosFV.ValorResidual * superficieCaptadora;

                double inversionInicialConversor = parametrosEconomicosConversor.InversionInicial * maxEgenerada_Wm2 * superficieCaptadora / 1000;
                double costeMantenimientoConversor = parametrosEconomicosConversor.CosteMantenimiento * maxEgenerada_Wm2 * superficieCaptadora / 1000;
                double valorResidualConversor = parametrosEconomicosConversor.ValorResidual * maxEgenerada_Wm2 * superficieCaptadora / 1000;

                double inversionInicialDep = inversioInicialAlm * CapacidadMaxima_kWh;
                double costeMantenimientoDep = costeMantenimientoAlm * CapacidadMaxima_kWh;

                double inversionInicial = inversionInicialFV + inversionInicialConversor + inversionInicialDep;
                double costeMantenimiento = costeMantenimientoFV + costeMantenimientoConversor + costeMantenimientoAlm;
                double valorResidual = valorResidualFV + valorResidualConversor;

                double tasaDescuento = 0.05;
                double precioKWh = 0.12;
                double vidaUtilFV = parametrosEconomicosFV.VidaUtil;

                BalanceEconomico(ref resultado, inversionInicial, valorResidual, costeMantenimiento, vidaUtilFV, tasaDescuento, precioKWh, superficieCaptadora);

                return resultado;
            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
                return new Resultados(); 
            }

        }
        #endregion


        #region termosolar
        public static Resultados CalculoTermico(string tecnologia, double superficieCaptadora, double? capacidadUsuario, ParametrosEconomicos parametrosEconomicos, double inversioInicialAlm, double costeMantenimientoAlm, XLWorkbook wb, int EGENM2, int EGEN, int DEMANDA)
        {
            double capacidad = CalculosTermicoAlmacenamientoIlimitado(superficieCaptadora, wb, EGENM2);

            if (capacidadUsuario.HasValue) { capacidad = capacidadUsuario.Value; }

            Resultados resultado = CalcularTermicoAlmacenamiento(tecnologia, parametrosEconomicos, inversioInicialAlm, costeMantenimientoAlm, wb, superficieCaptadora, capacidad, EGENM2, EGEN, DEMANDA);

            return resultado;
        }

        public static double CalculosTermicoAlmacenamientoIlimitado(double superficieCaptadora, XLWorkbook wb, int EGENM2)
        {
            try
            {
                var hojaSolares = wb.Worksheet(1);

                double DemandaTotal_kWh = 0.0;
                double EgeneradaTotal_kWh = 0.0;
                double EgeneradaDirectaTotal_kWh = 0.0;
                double EgeneradaDepositoTotal_kWh = 0.0;
                double EnergiaAlmacenada_kWh = 0.0;

                for (int i = 0; i <= 8759; i++)
                {
                    var fila = hojaSolares.Row(i + 23);


                    if (!double.TryParse(fila.Cell(18).GetValue<string>(), NumberStyles.Any, CultureInfo.InvariantCulture, out double Demanda_kWh))
                        continue;

                    double Egenerada_Whm2 = fila.Cell(EGENM2).GetValue<double>();

                    double Egenerada_kWh = Egenerada_Whm2 * superficieCaptadora;

                    double EgeneradaDirecta_kWh = Math.Min(Egenerada_kWh, Demanda_kWh);

                    double EgeneradaDeposito_kWh = Egenerada_kWh - EgeneradaDirecta_kWh;

                    EnergiaAlmacenada_kWh += EgeneradaDeposito_kWh;

                    double DemandaDeposito_kWh = Demanda_kWh - EgeneradaDirecta_kWh;

                    double EcubiertaDeposito_kWh = Math.Min(DemandaDeposito_kWh, EnergiaAlmacenada_kWh);
                    //EnergiaAlmacenada_kWh -= EcubiertaDeposito_kWh;

                    EgeneradaTotal_kWh += Egenerada_kWh;
                    EgeneradaDirectaTotal_kWh += EgeneradaDirecta_kWh;
                    EgeneradaDepositoTotal_kWh += EgeneradaDeposito_kWh;
                    DemandaTotal_kWh += Demanda_kWh;
                }

                return EnergiaAlmacenada_kWh;
            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
                return 0;
            }
        }

        public static Resultados CalcularTermicoAlmacenamiento(string tecnologia, ParametrosEconomicos parametrosEconomicos, double inversioInicialAlm, double costeMantenimientoAlm, XLWorkbook wb, double superficieCaptadora, double capacidad, int EGENM2, int EGEN, int DEMANDA)
        {
            try
            {
                var hojaSolares = wb.Worksheet(1);
                var hojaSolucion = wb.Worksheet(2);

                double DemandaTotal_kWh = 0.0;
                double EgeneradaTotal_kWh = 0.0;

                double EgeneradaDirectaTotal_kWh = 0.0;

                double EgeneradaDepositoTotal_kWh = 0.0;
                double DemandacubiertaDepositoTotal_kWh = 0.0;

                double CapacidadMaxima_kWh = capacidad;
                double EnergiaAlmacenada_kWh = 0.0;

                double ExcedentesTotal_kWh = 0.0;

                for (int i = 0; i <= 8759; i++)
                {
                    var fila = hojaSolares.Row(i + 23);
                    var filaSolucion = hojaSolucion.Row(i + 23);

                    if (!double.TryParse(fila.Cell(18).GetValue<string>(), NumberStyles.Any, CultureInfo.InvariantCulture, out double Demanda_kWh))
                        continue;

                    double Egenerada_Whm2 = fila.Cell(EGENM2).GetValue<double>();

                    double Egenerada_kWh = Egenerada_Whm2 * superficieCaptadora;

                    double EgeneradaDirecta_kWh = Math.Min(Egenerada_kWh, Demanda_kWh);

                    double EgeneradaDeposito_kWh = Math.Min(Egenerada_kWh - EgeneradaDirecta_kWh, CapacidadMaxima_kWh - EnergiaAlmacenada_kWh);
                    EnergiaAlmacenada_kWh += EgeneradaDeposito_kWh;

                    double Excedente_kWh = Egenerada_kWh - EgeneradaDirecta_kWh - EgeneradaDeposito_kWh;

                    double DemandaDeposito_kWh = Demanda_kWh - EgeneradaDirecta_kWh;

                    double DemandacubiertaDeposito_kWh = Math.Min(DemandaDeposito_kWh, EnergiaAlmacenada_kWh);
                    EnergiaAlmacenada_kWh -= DemandacubiertaDeposito_kWh;

                    filaSolucion.Cell(EGEN).Value = Egenerada_kWh;


                    EgeneradaTotal_kWh += Egenerada_kWh;
                    EgeneradaDirectaTotal_kWh += EgeneradaDirecta_kWh;
                    EgeneradaDepositoTotal_kWh += EgeneradaDeposito_kWh;
                    DemandacubiertaDepositoTotal_kWh += DemandacubiertaDeposito_kWh;
                    DemandaTotal_kWh += Demanda_kWh;
                    ExcedentesTotal_kWh += Excedente_kWh;
                }

                wb.Save();

                double DemandacubiertaDirectaTotal_kWh = EgeneradaDirectaTotal_kWh;

                double EgeneradaporM2_kWh = EgeneradaTotal_kWh / superficieCaptadora;
                double Cobertura = DemandaTotal_kWh == 0 ? 0 : (DemandacubiertaDirectaTotal_kWh + DemandacubiertaDepositoTotal_kWh) / DemandaTotal_kWh;
                double Rendimiento = EgeneradaTotal_kWh == 0 ? 0 : (EgeneradaDirectaTotal_kWh + EgeneradaDepositoTotal_kWh) / EgeneradaTotal_kWh;

                Resultados resultado = new Resultados
                {
                    Tecnologia = tecnologia,
                    EnergiaGenerada = EgeneradaporM2_kWh,
                    Demanda = DemandaTotal_kWh,
                    CubiertaDirecta = DemandacubiertaDirectaTotal_kWh,
                    CubiertaDeposito = DemandacubiertaDepositoTotal_kWh,
                    Cobertura = Cobertura * 100,
                    Rendimiento = Rendimiento * 100,
                    Almacenamiento = CapacidadMaxima_kWh,
                    Excedentes = ExcedentesTotal_kWh
                };

                double inversionInicialDep = inversioInicialAlm * CapacidadMaxima_kWh;
                double costeMantenimientoDep = costeMantenimientoAlm * CapacidadMaxima_kWh;

                double inversionInicial = parametrosEconomicos.InversionInicial * superficieCaptadora + inversionInicialDep;
                double costeMantenimiento = parametrosEconomicos.CosteMantenimiento * superficieCaptadora + costeMantenimientoDep;
                double valorResidual = parametrosEconomicos.ValorResidual;

                double tasaDescuento = 0.05;
                double precioKWh = 0.12;
                double vidaUtil = parametrosEconomicos.VidaUtil;

                BalanceEconomico(ref resultado, inversionInicial, valorResidual, costeMantenimiento, vidaUtil, tasaDescuento, precioKWh, superficieCaptadora);

                return resultado;
            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
                return new Resultados();
            }
        }
        #endregion


        #region MIXTA
        public static Resultados CalculoFVTermicoMixto(string tecnologia, double COP, double ef_res, double Ttrabajo, double superficieCaptadora, double? capacidadUsuario, ParametrosEconomicos parametrosEconomicosFV, ParametrosEconomicos parametrosEconomicosBC, ParametrosEconomicos parametrosEconomicosR, double inversioInicialAlm, double costeMantenimientoAlm, XLWorkbook wb, int EFV, int EGEN, int DEMANDA)

        {
            double capacidad = CalcularFVTermicoMixtoVolumen(COP, ef_res, superficieCaptadora, wb, Ttrabajo, EFV);

            if (capacidadUsuario.HasValue) { capacidad = capacidadUsuario.Value; }

            Resultados resultados = CalcularFVTermicoMixtoAlmacenamiento(tecnologia, Ttrabajo, COP, ef_res, parametrosEconomicosFV, parametrosEconomicosBC, parametrosEconomicosR, inversioInicialAlm, costeMantenimientoAlm, wb, superficieCaptadora, capacidad, EFV, EGEN, DEMANDA);

            return resultados;
        }

        public static double CalcularFVTermicoMixtoVolumen(double COP, double ef_res, double superficieCaptadora, XLWorkbook wb, double Ttrabajo, int EFV)
        {
            try
            {
                double T_retorno = 80;

                double T_maxBC = 95;

                double dTproc = Ttrabajo - T_retorno;

                double alpha = (T_maxBC - T_retorno) / dTproc;

                double r_ef = alpha * COP + (1 - alpha) * ef_res;

                var hojaSolares = wb.Worksheet(1);

                double DemandaTotal_kWh = 0.0;
                double EgeneradaTotal_kWh = 0.0;
                double EgeneradaDirectaTotal_kWh = 0.0;
                double EgeneradaDepositoTotal_kWh = 0.0;
                double EnergiaAlmacenada_kWh = 0.0;

                for (int i = 0; i <= 8759; i++)
                {
                    var fila = hojaSolares.Row(i + 23);

                    if (!double.TryParse(fila.Cell(18).GetValue<string>(), NumberStyles.Any, CultureInfo.InvariantCulture, out double Demanda_kWh))
                        continue;

                    double Egenerada_Whm2 = fila.Cell(EFV).GetValue<double>();

                    double Egenerada_kWh = Egenerada_Whm2 * r_ef * superficieCaptadora;

                    double EgeneradaDirecta_kWh = Math.Min(Egenerada_kWh, Demanda_kWh);

                    double EgeneradaDeposito_kWh = Egenerada_kWh - EgeneradaDirecta_kWh;

                    EnergiaAlmacenada_kWh += EgeneradaDeposito_kWh;

                    double DemandaDeposito_kWh = Demanda_kWh - EgeneradaDirecta_kWh;

                    double EcubiertaDeposito_kWh = Math.Min(DemandaDeposito_kWh, EnergiaAlmacenada_kWh);
                    //EnergiaAlmacenada_kWh -= EcubiertaDeposito_kWh;

                    EgeneradaTotal_kWh += Egenerada_kWh;
                    EgeneradaDirectaTotal_kWh += EgeneradaDirecta_kWh;
                    EgeneradaDepositoTotal_kWh += EgeneradaDeposito_kWh;
                    DemandaTotal_kWh += Demanda_kWh;
                }

                return EnergiaAlmacenada_kWh;
            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
                return 0;
            }
        }

        public static Resultados CalcularFVTermicoMixtoAlmacenamiento(string tecnologia, double Ttrabajo, double COP, double ef_res, ParametrosEconomicos parametrosEconomicosFV, ParametrosEconomicos parametrosEconomicosBC, ParametrosEconomicos parametrosEconomicosR, double inversioInicialAlm, double costeMantenimientoAlm, XLWorkbook wb, double superficieCaptadora, double capacidad, int EFV, int EGEN, int DEMANDA)
        {
            try
            {
                var hoja = wb.Worksheet(1);
                var hojaSolucion = wb.Worksheet(2);

                double Qdeposito_kWh = 0.0;

                double T_retorno = 80;

                double T_maxBC = 95;

                double dTproc = Ttrabajo - T_retorno;

                double alpha = (T_maxBC - T_retorno) / dTproc;

                double r_ef = alpha * COP + (1 - alpha) * ef_res;

                double DemandaTotal_kWh = 0.0;
                double EgeneradaTotal_kWh = 0.0;

                double EgeneradaDirectaTotal_kWh = 0.0;

                double EgeneradaDepositoTotal_kWh = 0.0;
                double DemandacubiertaDepositoTotal_kWh = 0.0;

                double CapacidadMaxima_kWh = capacidad;
                double EnergiaAlmacenada_kWh = 0.0;

                double ExcedentesTotal_kWh = 0.0;

                for (int i = 0; i <= 8759; i++)
                {
                    var fila = hoja.Row(i + 23);
                    var filaSolucion = hojaSolucion.Row(i + 23);

                    if (!double.TryParse(fila.Cell(18).GetValue<string>(), NumberStyles.Any, CultureInfo.InvariantCulture, out double Demanda_kWh))
                        continue;

                    double Egenerada_kWhm2 = fila.Cell(EFV).GetValue<double>();

                    double Egenerada_kWh = Egenerada_kWhm2 * r_ef * superficieCaptadora;

                    double EgeneradaDirecta_kWh = Math.Min(Egenerada_kWh, Demanda_kWh);

                    double EgeneradaDeposito_kWh = Math.Min(Egenerada_kWh - EgeneradaDirecta_kWh, CapacidadMaxima_kWh - EnergiaAlmacenada_kWh);
                    EnergiaAlmacenada_kWh += EgeneradaDeposito_kWh;

                    double Excedente_kWh = Egenerada_kWh - EgeneradaDirecta_kWh - EgeneradaDeposito_kWh;

                    double DemandaDeposito_kWh = Demanda_kWh - EgeneradaDirecta_kWh;

                    double DemandacubiertaDeposito_kWh = Math.Min(DemandaDeposito_kWh, EnergiaAlmacenada_kWh);
                    EnergiaAlmacenada_kWh -= DemandacubiertaDeposito_kWh;

                    filaSolucion.Cell(EGEN).Value = Egenerada_kWh;

                    EgeneradaTotal_kWh += Egenerada_kWh;
                    EgeneradaDirectaTotal_kWh += EgeneradaDirecta_kWh;
                    EgeneradaDepositoTotal_kWh += EgeneradaDeposito_kWh;
                    DemandacubiertaDepositoTotal_kWh += DemandacubiertaDeposito_kWh;
                    DemandaTotal_kWh += Demanda_kWh;
                    ExcedentesTotal_kWh += Excedente_kWh;
                }

                wb.Save();

                double DemandacubiertaDirectaTotal_kWh = EgeneradaDirectaTotal_kWh;

                double EgeneradaporM2_kWh = EgeneradaTotal_kWh / superficieCaptadora;
                double Cobertura = DemandaTotal_kWh == 0 ? 0 : (DemandacubiertaDirectaTotal_kWh + DemandacubiertaDepositoTotal_kWh) / DemandaTotal_kWh;
                double Rendimiento = EgeneradaTotal_kWh == 0 ? 0 : (EgeneradaDirectaTotal_kWh + EgeneradaDepositoTotal_kWh) / EgeneradaTotal_kWh;

                Resultados resultado = new Resultados
                {
                    Tecnologia = tecnologia,
                    EnergiaGenerada = EgeneradaporM2_kWh,
                    Demanda = DemandaTotal_kWh,
                    CubiertaDirecta = DemandacubiertaDirectaTotal_kWh,
                    CubiertaDeposito = DemandacubiertaDepositoTotal_kWh,
                    Cobertura = Cobertura * 100,
                    Rendimiento = Rendimiento * 100,
                    Almacenamiento = CapacidadMaxima_kWh,
                    Excedentes = ExcedentesTotal_kWh
                };

                double inversionInicialFV = parametrosEconomicosFV.InversionInicial * superficieCaptadora;
                double costeMantenimientoFV = parametrosEconomicosFV.CosteMantenimiento * superficieCaptadora;
                double vidaUtilFV = parametrosEconomicosFV.VidaUtil;
                double valorResidualFV = parametrosEconomicosFV.ValorResidual * superficieCaptadora;

                double inversionInicialBC = parametrosEconomicosBC.InversionInicial;
                double costeMantenimientoBC = parametrosEconomicosBC.CosteMantenimiento;
                double valorResidualBC = parametrosEconomicosBC.ValorResidual;

                double inversionInicialR = parametrosEconomicosR.InversionInicial;
                double costeMantenimientoR = parametrosEconomicosR.CosteMantenimiento;
                double valorResidualR = parametrosEconomicosR.ValorResidual;

                double inversionInicialDep = inversioInicialAlm * CapacidadMaxima_kWh;
                double costeMantenimientoDep = costeMantenimientoAlm * CapacidadMaxima_kWh;

                double inversionInicial = inversionInicialFV + inversionInicialBC + inversionInicialR + inversionInicialDep;
                double costeMantenimiento = costeMantenimientoFV + costeMantenimientoBC + costeMantenimientoBC + costeMantenimientoAlm;
                double VvalorResidual = valorResidualFV + valorResidualBC + valorResidualR;

                double tasaDescuento = 0.05;
                double precioKWh = 0.12;

                BalanceEconomico(ref resultado, inversionInicial, VvalorResidual, costeMantenimiento, vidaUtilFV, tasaDescuento, precioKWh, superficieCaptadora);

                return resultado;

            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
                return new Resultados();
            }
        }
        #endregion


        public static void BalanceEconomico(ref Resultados resultado, double inversionInicial, double valorResidual, double costeMantenimiento, double vidaUtil, double tasaDescuento, double preciokWh, double superficieCaptadora)
        {
            try
            {
                double energiaAnual_kWh = resultado.EnergiaGenerada * superficieCaptadora;

                // Ahorro anual monetario (para VAN/TIR)
                double ahorroAnual = energiaAnual_kWh * preciokWh;
                double flujoNetoAnual = ahorroAnual - costeMantenimiento;

                // Vida útil como entero
                int N = Math.Max(1, (int)Math.Round(vidaUtil));
                double r = tasaDescuento;

                // ===== Flujos para VAN/TIR =====
                var flujos = new List<double> { -inversionInicial };
                flujos.AddRange(Enumerable.Repeat(flujoNetoAnual, N));

                double VAN = CalcularVAN(flujos, r, valorResidual);
                double TIR = CalcularTIR(flujos, valorResidual) * 100.0;

                // ===== LCOE correcto (coste nivelado) =====
                const double degradacionAnual = 0.0;

                double costeActualizado = inversionInicial;

                double energiaActualizada = 0.0;

                for (int t = 1; t <= N; t++)
                {
                    double factorDesc = Math.Pow(1.0 + r, t);

                    double energia_t = energiaAnual_kWh * Math.Pow(1.0 - degradacionAnual, t - 1);
                    energiaActualizada += energia_t / factorDesc;

                    costeActualizado += (costeMantenimiento) / factorDesc;
                }

                if (valorResidual != 0.0)
                {
                    costeActualizado -= valorResidual / Math.Pow(1.0 + r, N);
                }

                double LCOE = energiaActualizada > 0.0 ? (costeActualizado / energiaActualizada) : double.NaN;

                // ===== Salidas =====
                resultado.VAN = VAN;
                resultado.TIR = TIR;
                resultado.LCOE = LCOE;
            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        public static double CalcularVAN(List<double> flujos, double d, double valorResidual)
        {
            try
            {
                double van = 0.0;

                // VAN de los flujos (incluye CAPEX en t=0 si viene en la lista)
                for (int t = 0; t < flujos.Count; t++)
                    van += flujos[t] / Math.Pow(1.0 + d, t);

                // Añadir VR al final de vida (t = N)
                int N = Math.Max(0, flujos.Count - 1);
                van += valorResidual / Math.Pow(1.0 + d, N);

                return van;
            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
                return 0;
            }
        }
        public static double CalcularTIR(List<double> flujos, double VR, double rMin = -0.9, double rMax = 5.0, double tol = 1e-7, int maxIt = 1000000)
        {
            try
            {
                double fMin = CalcularVAN(flujos, rMin, VR);
                double fMax = CalcularVAN(flujos, rMax, VR);

                if (double.IsNaN(fMin) || double.IsNaN(fMax))
                    return double.NaN;

                // Debe haber cambio de signo para garantizar raíz
                if (fMin * fMax > 0)
                    return double.NaN; // No hay TIR única en este intervalo

                for (int i = 0; i < maxIt; i++)
                {
                    double mid = 0.5 * (rMin + rMax);
                    double fMid = CalcularVAN(flujos, mid, VR);

                    if (Math.Abs(fMid) < tol || Math.Abs(rMax - rMin) < tol)
                        return mid; // r en fracción

                    // Mantener el intervalo con cambio de signo
                    if (fMin * fMid <= 0)
                    {
                        rMax = mid;
                        fMax = fMid;
                    }
                    else
                    {
                        rMin = mid;
                        fMin = fMid;
                    }
                }
                return double.NaN; // No convergió
            }
            catch (Exception ex)
            {
                // Qué hacer si ocurre un error
                Console.WriteLine($"Error: {ex.Message}");
                return 0;
            }
        }




    }

    public class Resultados
    {
        public Resultados() { }
        public Resultados(Resultados resultado)
        {
            this.Tecnologia = resultado.Tecnologia;
            this.EnergiaGenerada = resultado.EnergiaGenerada;
            this.Demanda = resultado.Demanda;
            this.Cobertura = resultado.Demanda;
            this.Rendimiento = resultado.Rendimiento;
            this.VAN = resultado.VAN;
            this.TIR = resultado.TIR;
            this.LCOE = resultado.LCOE;

        }

        [DisplayName("Tecnología")]
        public string Tecnologia { get; set; }

        [DisplayName("Energia Generada (kWh/m2)")]
        public double EnergiaGenerada { get; set; }

        [DisplayName("Demanda (kWh)")]
        public double Demanda { get; set; }

        [DisplayName("Demanda Cubierta Directa (kWh)")]
        public double CubiertaDirecta { get; set; }

        [DisplayName("Demanda Cubierta Deposito (kWh)")]
        public double CubiertaDeposito { get; set; }

        [DisplayName("Cobertura (%)")]
        public double Cobertura { get; set; }

        [DisplayName("Rendimiento (%)")]
        public double Rendimiento { get; set; }

        [DisplayName("Almacenamiento (kWh)")]
        public double Almacenamiento { get; set; }

        [DisplayName("Excedentes (kWh)")]
        public double Excedentes { get; set; }

        [DisplayName("VAN (€)")]
        public double VAN { get; set; }

        [DisplayName("TIR (%)")]
        public double TIR { get; set; }

        [DisplayName("LCOE (€/kWh)")]
        public double LCOE { get; set; }

    }
    public class ParametrosEconomicos
    {
        public ParametrosEconomicos() { }
        public ParametrosEconomicos(ParametrosEconomicos otro)
        {
            this.InversionInicial = otro.InversionInicial;
            this.CosteMantenimiento = otro.CosteMantenimiento;
            this.VidaUtil = otro.VidaUtil;
            this.ValorResidual = otro.ValorResidual;
        }

        public double InversionInicial { get; set; }
        public double CosteMantenimiento { get; set; }
        public double VidaUtil { get; set; }
        public double ValorResidual { get; set; }
    }

}
