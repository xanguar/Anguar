using Anguar.Entidades;
using System;
using System.Collections.Generic;
using System.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Office.Interop.Excel;
/*
 * Este programa es software libre: usted puede redistribuirlo y/o modificarlo
 * bajo los términos de la Licencia Pública General de GNU publicada por
 * la Free Software Foundation, ya sea la versión 3 de la Licencia, o
 * (a su elección) cualquier versión posterior.
 *
 * Este programa se distribuye con la esperanza de que sea útil,
 * pero SIN NINGUNA GARANTÍA; incluso sin la garantía implícita de
 * COMERCIALIZACIÓN o IDONEIDAD PARA UN PROPÓSITO PARTICULAR.
 * Consulte la Licencia Pública General de GNU para más detalles.
 *
 * Debería haber recibido una copia de la Licencia Pública General de GNU
 * junto con este programa. En caso contrario, consulte <https://www.gnu.org/licenses/>.
 */

namespace Anguar.Negocio
{
    public class NEstadisticas
    {
        string archivoBase = AppDomain.CurrentDomain.BaseDirectory + @"Estadisticas\Estadisticas.xlsx";
        EEstadisticasPersonales EEpersonales;
        EEstadisiticasGlobales EEglobales;
        public void CrearNuevasEstadisticas(int anio) 
        {
            string _archivoNuevo = AppDomain.CurrentDomain.BaseDirectory + $@"Estadisticas\Estadisticas{anio}.xlsx";
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(archivoBase);
            workbook.Save();
            workbook.SaveCopyAs(_archivoNuevo);
            workbook.Close();
            excelApp.Quit();
        }
        public EEstadisticasPersonales ListarPersonalesPorPeriodoAnual(double CUIL, int periodoAnual) 
        {
            string _archivo = AppDomain.CurrentDomain.BaseDirectory + $@"Estadisticas\Estadisticas{periodoAnual}.xlsx";
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[2];
            worksheet.Unprotect(123456);
            EEpersonales = null;    
            int i = 3;
            while (worksheet.Cells[i, 1].Value != null) 
            {
                if (Convert.ToDouble(worksheet.Cells[i,1].Value)==CUIL) 
                {
                    EEpersonales = new EEstadisticasPersonales();
                    EEpersonales.HsIdeales = new List<int>();
                    EEpersonales.HsReales = new List<int>();
                    EEpersonales.AccSTP = new List<int>();
                    EEpersonales.AccCTP = new List<int>();
                    EEpersonales.AICI = new List<int>();
                    EEpersonales.DiasPerd = new List<int>();
                    EEpersonales.CUIL = CUIL;
                    for (int j = 3; j <15; j++) 
                    {
                        EEpersonales.HsIdeales.Add(Convert.ToInt32(worksheet.Cells[i, j].Value)); 
                    }
                    for (int j = 3; j < 15; j++)
                    {
                        EEpersonales.HsReales.Add(Convert.ToInt32(worksheet.Cells[i+1,j].Value)); 
                    }
                    for (int j = 3; j < 15; j++)
                    {
                        EEpersonales.AccSTP.Add(Convert.ToInt32(worksheet.Cells[i + 2, j].Value));   
                    }
                    for (int j = 3; j < 15; j++)
                    {
                        EEpersonales.AccCTP.Add(Convert.ToInt32(worksheet.Cells[i + 3, j].Value));   
                    }
                    for (int j = 3; j < 15; j++)
                    {
                        EEpersonales.AICI.Add(Convert.ToInt32(worksheet.Cells[i + 4, j].Value));   
                    }
                    for (int j = 3; j < 15; j++)
                    {
                        EEpersonales.DiasPerd.Add(Convert.ToInt32(worksheet.Cells[i + 5, j].Value));   
                    }
                }
                i += 6;
                if (i == 33 || i == 65 || i == 97 || i == 129 || i == 161 || i == 193 || i == 225 || i == 257 || i == 289 || i == 321 || i == 353 || i == 385) { i += 2; }
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            return EEpersonales;
        }
        public List<EEstadisiticasGlobales> ListarTodasGlobales(int anio) 
        {
            List<EEstadisiticasGlobales> listaGlobal = new List<EEstadisiticasGlobales>();
            string _archivo = AppDomain.CurrentDomain.BaseDirectory + $@"Estadisticas\Estadisticas{anio}.xlsx";
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 8;
            while (i < 20) 
            {
                int j = 1;
                EEglobales = new EEstadisiticasGlobales();
                EEglobales.Mes = Convert.ToString(worksheet.Cells[i, j].Value);
                EEglobales.DotMes = Convert.ToInt32(worksheet.Cells[i, j + 1].value);
                EEglobales.DotAcum = Convert.ToInt32(worksheet.Cells[i, j + 2].value);
                EEglobales.HHTTM = Convert.ToInt32(worksheet.Cells[i, j + 3].value);
                EEglobales.HHTTA = Convert.ToInt32(worksheet.Cells[i, j + 4].value);
                EEglobales.AICI = Convert.ToInt32(worksheet.Cells[i, j + 5].value);
                EEglobales.PA = Convert.ToInt32(worksheet.Cells[i, j + 6].value);
                EEglobales.AM = Convert.ToInt32(worksheet.Cells[i, j + 7].value);
                EEglobales.DP = Convert.ToInt32(worksheet.Cells[i, j + 8].value);
                EEglobales.TR = Convert.ToInt32(worksheet.Cells[i, j + 9].value);
                EEglobales.TP = Convert.ToInt32(worksheet.Cells[i, j + 10].value);
                EEglobales.F = Convert.ToInt32(worksheet.Cells[i, j + 11].value);
                EEglobales.AccTPMens = Convert.ToInt32(worksheet.Cells[i, j + 12].value);
                EEglobales.AccTPAcum = Convert.ToInt32(worksheet.Cells[i, j + 13].value);
                EEglobales.AccidentadosMens = Convert.ToInt32(worksheet.Cells[i, j + 14].value);
                EEglobales.AccidentadosAcum = Convert.ToInt32(worksheet.Cells[i, j + 15].value);
                EEglobales.DiasPerMes = Convert.ToInt32(worksheet.Cells[i, j + 16].value);
                EEglobales.DiasPerAcum = Convert.ToInt32(worksheet.Cells[i, j + 17].value);
                if (EEglobales.DotMes == 0) { EEglobales.TIM = 0.00m; } else { EEglobales.TIM = Convert.ToDecimal(worksheet.Cells[i, j + 18].value); }
                if (EEglobales.DotAcum == 0) { EEglobales.TIA = 0.00m; } else { EEglobales.TIA = Convert.ToDecimal(worksheet.Cells[i, j + 19].value); }
                if (EEglobales.HHTTM == 0) { EEglobales.TFM = 0.00m; } else { EEglobales.TFM = Convert.ToDecimal(worksheet.Cells[i, j + 20].value); }
                if (EEglobales.HHTTA == 0) { EEglobales.TFA = 0.00m; } else { EEglobales.TFA = Convert.ToDecimal(worksheet.Cells[i, j + 21].value); }
                if (EEglobales.HHTTM == 0) { EEglobales.TGM = 0.00m; } else { EEglobales.TGM = Convert.ToDecimal(worksheet.Cells[i, j + 22].value); }
                if (EEglobales.HHTTA == 0) { EEglobales.TGA = 0.00m; } else { EEglobales.TGA = Convert.ToDecimal(worksheet.Cells[i, j + 23].value); }
                if (EEglobales.AccidentadosMens == 0) { EEglobales.DBM = 0.00m; } else { EEglobales.DBM = Convert.ToDecimal(worksheet.Cells[i, j + 24].value); }
                if (EEglobales.AccidentadosAcum == 0) { EEglobales.DBA = 0.00m; } else { EEglobales.DBA = Convert.ToDecimal(worksheet.Cells[i, j + 25].value); }
                if (EEglobales.DotMes == 0) { EEglobales.IPM = 0.00m; } else { EEglobales.IPM = Convert.ToDecimal(worksheet.Cells[i, j + 26].value); }
                if (EEglobales.DotAcum == 0) { EEglobales.IPA = 0.00m; } else { EEglobales.IPA = Convert.ToDecimal(worksheet.Cells[i, j + 27].value); }
                listaGlobal.Add(EEglobales);
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            return listaGlobal;
        }
        public void GuardarEstadisticas(EEstadisticasPersonales _EPersonales,int anio) 
        {
            string _archivo = AppDomain.CurrentDomain.BaseDirectory + $@"Estadisticas\Estadisticas{anio}.xlsx";
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[2];
            worksheet.Unprotect(123456);
            int i = 3;
            bool nuevo = true;
            while (worksheet.Cells[i,1].Value != null) 
            {
                if (Convert.ToDouble(worksheet.Cells[i,1].Value) == _EPersonales.CUIL) 
                {
                    int k = 0;
                    for (int j = 3; j < 15; j++){worksheet.Cells[i, j].Value = _EPersonales.HsIdeales.ElementAt(k);k++;}k = 0;
                    for (int j = 3; j < 15; j++){worksheet.Cells[i + 1, j].Value = _EPersonales.HsReales.ElementAt(k);k++;}k = 0;
                    for (int j = 3; j < 15; j++){worksheet.Cells[i + 2, j].Value = _EPersonales.AccSTP.ElementAt(k);k++;}k = 0;
                    for (int j = 3; j < 15; j++){worksheet.Cells[i + 3, j].Value = _EPersonales.AccCTP.ElementAt(k);k++;}k = 0;
                    for (int j = 3; j < 15; j++){worksheet.Cells[i + 4, j].Value = _EPersonales.AICI.ElementAt(k);k++;}k = 0;
                    for (int j = 3; j < 15; j++){worksheet.Cells[i + 5, j].Value = _EPersonales.DiasPerd.ElementAt(k);k++;}k = 0;
                    nuevo = false;
                }
                i += 6;
                if (i == 33 || i == 65 || i == 97 || i == 129 || i == 161 || i == 193 || i == 225 || i == 257 || i == 289 || i == 321 || i == 353 || i == 385) { i += 2; }
            }
            if (nuevo) 
            {
                worksheet.Cells[i, 1].Value = _EPersonales.CUIL;
                int k = 0;
                for (int j = 3; j < 15; j++){worksheet.Cells[i, j].Value = _EPersonales.HsIdeales.ElementAt(k);k++;}k = 0;
                for (int j = 3; j < 15; j++){worksheet.Cells[i + 1, j].Value = _EPersonales.HsReales.ElementAt(k);k++;}k = 0;
                for (int j = 3; j < 15; j++){worksheet.Cells[i + 2, j].Value = _EPersonales.AccSTP.ElementAt(k);k++;}k = 0;
                for (int j = 3; j < 15; j++){worksheet.Cells[i + 3, j].Value = _EPersonales.AccCTP.ElementAt(k);k++;}k = 0;
                for (int j = 3; j < 15; j++){worksheet.Cells[i + 4, j].Value = _EPersonales.AICI.ElementAt(k);k++;}k = 0;
                for (int j = 3; j < 15; j++){worksheet.Cells[i + 5, j].Value = _EPersonales.DiasPerd.ElementAt(k);k++;}
            }
            i = 3;
            List<EEstadisticasPersonales> listaPersonales = new List<EEstadisticasPersonales>();
            while (worksheet.Cells[i, 1].Value != null)
            {
                EEpersonales = new EEstadisticasPersonales();
                EEpersonales.HsIdeales = new List<int>();EEpersonales.HsReales = new List<int>();EEpersonales.AccSTP = new List<int>();
                EEpersonales.AccCTP = new List<int>();EEpersonales.AICI = new List<int>();EEpersonales.DiasPerd = new List<int>();
                EEpersonales.CUIL = Convert.ToDouble(worksheet.Cells[i, 1].Value);
                for (int j = 3; j < 15; j++){EEpersonales.HsIdeales.Add(Convert.ToInt32(worksheet.Cells[i, j].Value));}
                for (int j = 3; j < 15; j++){EEpersonales.HsReales.Add(Convert.ToInt32(worksheet.Cells[i + 1, j].Value));}
                for (int j = 3; j < 15; j++){EEpersonales.AccSTP.Add(Convert.ToInt32(worksheet.Cells[i + 2, j].Value));}
                for (int j = 3; j < 15; j++){EEpersonales.AccCTP.Add(Convert.ToInt32(worksheet.Cells[i + 3, j].Value));}
                for (int j = 3; j < 15; j++){EEpersonales.AICI.Add(Convert.ToInt32(worksheet.Cells[i + 4, j].Value));}
                for (int j = 3; j < 15; j++){EEpersonales.DiasPerd.Add(Convert.ToInt32(worksheet.Cells[i + 5, j].Value));}
                listaPersonales.Add(EEpersonales);
                i += 6;
                if (i == 33 || i == 65 || i == 97 || i == 129 || i == 161 || i == 193 || i == 225 || i == 257 || i == 289 || i == 321 || i == 353 || i == 385) { i += 2; }
            }
            worksheet.Protect(123456);
            List<EEstadisiticasGlobales> listaGlobales = new List<EEstadisiticasGlobales>();
            int aux = 0;
            while (aux < 12) 
            {
                EEglobales = new EEstadisiticasGlobales();
                foreach (EEstadisticasPersonales personales in listaPersonales) 
                {
                    if (personales.HsIdeales.ElementAt(aux) != 0) {EEglobales.DotMes++;}
                    if (personales.HsReales.ElementAt(aux) != 0) {EEglobales.HHTTM += personales.HsReales.ElementAt(aux);}
                    if (personales.AICI.ElementAt(aux) != 0) {EEglobales.AICI += personales.AICI.ElementAt(aux);}
                    if (personales.AccSTP.ElementAt(aux) != 0) {EEglobales.AM += personales.AccSTP.ElementAt(aux);}
                    if (personales.AccCTP.ElementAt(aux) != 0) {EEglobales.AccTPMens += personales.AccCTP.ElementAt(aux);}
                    if (personales.DiasPerd.ElementAt(aux) != 0) {EEglobales.DiasPerMes += personales.DiasPerd.ElementAt(aux);EEglobales.AccidentadosMens++;}
                }
                listaGlobales.Add(EEglobales);
                aux++;
            }
            worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int fila = 8;
            aux = 0;
            while (fila < 20) 
            {
                worksheet.Cells[fila,2].value = listaGlobales.ElementAt(aux).DotMes;
                worksheet.Cells[fila,4].value = listaGlobales.ElementAt(aux).HHTTM;
                worksheet.Cells[fila,6].value = listaGlobales.ElementAt(aux).AICI;
                worksheet.Cells[fila,8].value = listaGlobales.ElementAt(aux).AM;
                worksheet.Cells[fila,11].value = listaGlobales.ElementAt(aux).AccTPMens;
                worksheet.Cells[fila,15].value = listaGlobales.ElementAt(aux).AccidentadosMens;
                worksheet.Cells[fila,17].value = listaGlobales.ElementAt(aux).DiasPerMes;
                aux++;
                fila++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
    }
}
