using Anguar.Entidades;
using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using Excel = Microsoft.Office.Interop.Excel;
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
    public class NTrabajo
    {
        ETrabajo _ETrabajo;
        NEstablecimiento _NEstablecimiento = new NEstablecimiento();
        public bool GuardarExcel(ETrabajo _PETrabajo, bool modificacion)
        {
            bool grabar = true;
            string _archivo = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{_PETrabajo.NombreEstablecimiento}.xlsx";
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 17;
            while (worksheet.Cells[i, 1].value != null)
            {
                i+=6;
                if (i == 101) { i+=2; }
                if (i == 157 || i == 212 || i == 267) { i+=1; }
                if (i == 322) { grabar = false; break; }
            }
            if (grabar)
            {
                worksheet.Cells[i, 1] = _PETrabajo.RegistroTrabajo();
                worksheet.Cells[i, 47] = _PETrabajo.FactorPeligrosidad;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            if (grabar && modificacion) { _NEstablecimiento.SumarTrabajo(_PETrabajo); }
            return grabar;
        }
        public void GuardarRiesgosPorTrabajoExcelMatriz(string nombreEstablecimiento,string nombreTrabajo, List<EPeligro> listaPeligros)
        {
            string _archivoTrabajo = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{nombreEstablecimiento}.xlsx";
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivoTrabajo);
            Worksheet worksheet1 = (Worksheet)workbook.Sheets[1];
            worksheet1.Unprotect(123456);
            int i = 17;
            int k = 0;
            int factor = 0;
            while (worksheet1.Cells[i, 1].value != null)
            {
                string[] trabajo = Convert.ToString(worksheet1.Cells[i, 1].Value).Split(',');
                if (trabajo[0] == nombreTrabajo)
                {
                    for (int j = 46; j > 2; j--)
                    {
                        worksheet1.Cells[i, j] = listaPeligros.ElementAt(k).Evento;
                        if (listaPeligros.ElementAt(k).Evento > 3) { factor++; }
                        worksheet1.Cells[i + 1, j] = listaPeligros.ElementAt(k).Probabilidad;
                        worksheet1.Cells[i + 2, j] = listaPeligros.ElementAt(k).ValorRiesgo;
                        if (listaPeligros.ElementAt(k).MedIng.Length != 0) { worksheet1.Cells[i + 3, j] = 1; } else { worksheet1.Cells[i + 3, j] = 0; }
                        if (listaPeligros.ElementAt(k).MedAdm.Length != 0) { worksheet1.Cells[i + 4, j] = 1; } else { worksheet1.Cells[i + 4, j] = 0; }
                        if (listaPeligros.ElementAt(k).MedEPP.Length != 0) { worksheet1.Cells[i + 5, j] = 1; } else { worksheet1.Cells[i + 5, j] = 0; }
                        k++;
                    }
                    worksheet1.Cells[i, 47] = factor;
                    break;
                }
                i += 6;
                if (i == 101) { i += 2; }
                if (i == 157 || i == 212 || i == 267) { i += 1; }
            }
            worksheet1.Protect(123456);
            if (i < 322) 
            {
                bool nuevo = true;
                string medIng = "";
                string medAdm = "";
                string medEPP = "";
                Worksheet worksheet2 = (Worksheet)workbook.Sheets[2];
                worksheet2.Unprotect(123456);
                int l = 2;
                while (worksheet2.Cells[l, 1].value != null)
                {
                    if (Convert.ToString(worksheet2.Cells[l, 1].value) == nombreTrabajo ) 
                    {
                        nuevo = false;
                        for (int p = 0; p < listaPeligros.Count; p++)
                        {
                            if (listaPeligros.ElementAt(p).MedIng != "") { medIng += listaPeligros.ElementAt(p).MedIng.Replace(',',' ') + ","; }
                            if (listaPeligros.ElementAt(p).MedAdm != "") { medAdm += listaPeligros.ElementAt(p).MedAdm.Replace(',',' ') + ","; }
                            if (listaPeligros.ElementAt(p).MedEPP != "") { medEPP += listaPeligros.ElementAt(p).MedEPP.Replace(',',' ') + ","; }
                        }
                        worksheet2.Cells[l + 1, 2] = medIng.Remove(medIng.Length - 1,1);
                        worksheet2.Cells[l + 4, 2] = medAdm.Remove(medAdm.Length - 1,1);
                        worksheet2.Cells[l + 7, 2] = medEPP.Remove(medEPP.Length - 1,1);
                        break;
                    }
                    l += 10;
                }
                if (nuevo) 
                {
                    worksheet2.Cells[l, 1] = nombreTrabajo;
                    for (int p = 0; p < listaPeligros.Count; p++)
                    {
                        if (listaPeligros.ElementAt(p).MedIng != "") { medIng += listaPeligros.ElementAt(p).MedIng.Replace(',',' ') + ","; }
                        if (listaPeligros.ElementAt(p).MedAdm != "") { medAdm += listaPeligros.ElementAt(p).MedAdm.Replace(',',' ') + ","; }
                        if (listaPeligros.ElementAt(p).MedEPP != "") { medEPP += listaPeligros.ElementAt(p).MedEPP.Replace(',',' ') + ","; }
                    }
                    worksheet2.Cells[l + 1, 2] = medIng.Remove(medIng.Length - 1,1);
                    worksheet2.Cells[l + 4, 2] = medAdm.Remove(medAdm.Length - 1,1);
                    worksheet2.Cells[l + 7, 2] = medEPP.Remove(medEPP.Length - 1,1);
                } 
                worksheet2.Protect(123456);
            }
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public List<EPeligro> ListarAnalisisCompletoExcel(string nombreTrabajo, string nombreEstablecimiento)
        {
            List<EPeligro> listaPeligros = new List<EPeligro>();
            string[] ing = new string[] { };
            string[] adm = new string[] { };
            string[] epp = new string[] { };
            string _archivoTrabajo = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{nombreEstablecimiento}.xlsx";
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivoTrabajo);
            Worksheet worksheet2 = (Worksheet)workbook.Sheets[2];
            worksheet2.Unprotect(123456);
            int a = 2;
            bool cargar = false;
            while (worksheet2.Cells[a,1].value != null) 
            {
                if (Convert.ToString(worksheet2.Cells[a, 1].Value) == nombreTrabajo)
                {
                    ing = Convert.ToString(worksheet2.Cells[a + 1, 2].Value).Split(',');
                    adm = Convert.ToString(worksheet2.Cells[a + 4, 2].Value).Split(',');
                    epp = Convert.ToString(worksheet2.Cells[a + 7, 2].Value).Split(',');
                    cargar = true;
                    break;
                }
                a += 10;
            }
            worksheet2.Protect(123456);
            Worksheet worksheet1 = (Worksheet)workbook.Sheets[1];
            worksheet1.Unprotect(123456);
            int i = 17;
            while (worksheet1.Cells[i,1].value != null) 
            {
                string[] trabajo = Convert.ToString(worksheet1.Cells[i, 1].Value).Split(',');
                
                if (trabajo[0] == nombreTrabajo)
                {
                    cargar = true;
                    int ingL = 0;
                    int admL = 0;
                    int eppL = 0;
                    EPeligro ePeligro;
                    for (int j = 46; j > 2; j--) 
                    {
                        ePeligro = new EPeligro();
                        ePeligro.Evento = Convert.ToInt32(worksheet1.Cells[i, j].Value);
                        ePeligro.Probabilidad = Convert.ToInt32(worksheet1.Cells[i + 1, j].Value);
                        ePeligro.ValorRiesgo = Convert.ToInt32(worksheet1.Cells[i + 2, j].Value);
                        if (Convert.ToInt32(worksheet1.Cells[i + 3, j].value) > 0) { ePeligro.MedIng = ing[ingL]; ingL++; } else { ePeligro.MedIng = ""; }
                        if (Convert.ToInt32(worksheet1.Cells[i + 4, j].value) > 0) { ePeligro.MedAdm = adm[admL]; admL++; } else { ePeligro.MedAdm = ""; }
                        if (Convert.ToInt32(worksheet1.Cells[i + 5, j].value) > 0) { ePeligro.MedEPP = epp[eppL]; eppL++; } else { ePeligro.MedEPP = ""; }
                        listaPeligros.Add(ePeligro);
                    }
                    break;
                }
                i += 6;
                if (i == 101) { i += 2; }
                if (i == 157 || i == 212 || i == 267) { i += 1; }
            }
            worksheet1.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            if (!cargar) { listaPeligros = null; }
            return listaPeligros;
        }
        public List<ETrabajo> listaTrabajos(List<EEstablecimiento> listaEstablecimientos) 
        {
            List<ETrabajo> listaTrabajos = new List<ETrabajo>();
            if (listaEstablecimientos.Count > 0) 
            {
                for (int i = 0; i < listaEstablecimientos.Count; i++ ) 
                {
                    string _archivo = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{listaEstablecimientos.ElementAt(i).Nombre_Establecimiento}.xlsx";
                    Excel.Application excelApp = new Excel.Application();
                    Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
                    Worksheet worksheet = (Worksheet)workbook.Sheets[1];
                    worksheet.Unprotect(123456);
                    int j = 17;
                    while (worksheet.Cells[j,1].value != null) 
                    {
                        _ETrabajo = new ETrabajo();
                        string[] trabajo = worksheet.Cells[j,1].Value.ToString().Split(',');
                        _ETrabajo.NombreTrabajo = trabajo[0];
                        _ETrabajo.FactorPeligrosidad = Convert.ToInt32(worksheet.Cells[j, 47].Value);
                        _ETrabajo.NombreEstablecimiento = listaEstablecimientos.ElementAt(i).Nombre_Establecimiento;
                        _ETrabajo.NumEstablecimiento = listaEstablecimientos.ElementAt(i).Num_Establecimiento;
                        _ETrabajo.TrabajoActivo = Convert.ToBoolean(trabajo[1]);
                        listaTrabajos.Add(_ETrabajo);
                        j +=6;
                        if (j == 101) { j += 2; }
                        if (j == 157 || j == 212 || j == 267) { j += 1; }
                    }
                    worksheet.Protect(123456);
                    workbook.Save();
                    workbook.Close();
                    excelApp.Quit();
                }
            }
            return listaTrabajos;
        }
        public void ModificacionEstadoExcel(ETrabajo _ETrabajo)
        {
            string _archivo = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{_ETrabajo.NombreEstablecimiento}.xlsx";
            bool estado = false;
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 17;
            while (worksheet.Cells[i, 1].value != null)
            {
                string[] trabajo = worksheet.Cells[i, 1].Value.ToString().Split(',');
                if (trabajo[0] == _ETrabajo.NombreTrabajo)
                {
                    if (Convert.ToBoolean(trabajo[1]) == true)
                    {
                        _ETrabajo.TrabajoActivo = estado;
                        worksheet.Cells[i, 1].value = _ETrabajo.RegistroTrabajo();
                    }
                    else
                    {
                        estado = true;
                        _ETrabajo.TrabajoActivo = estado;
                        worksheet.Cells[i, 1].value = _ETrabajo.RegistroTrabajo();
                    }
                    break;
                }
                i += 6;
                if (i == 101) { i += 2; }
                if (i == 157 || i == 212 || i == 267) { i += 1; }
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            
            _NEstablecimiento.ModificacionContadoresPorEstadoTrabajo(estado,_ETrabajo.NumEstablecimiento);
        }
        public void ModificarTrabajoPorNombre(ETrabajo trabajo, string nombreNuevo) 
        {
            string _archivo = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{trabajo.NombreEstablecimiento}.xlsx";
            string ax = trabajo.NombreTrabajo;
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 17;
            string[] registro;
            while (worksheet.Cells[i,1].value != null) 
            {
                registro = worksheet.Cells[i, 1].Value.ToString().Split(',');
                if (registro[0] == trabajo.NombreTrabajo) 
                {
                    trabajo.NombreTrabajo = nombreNuevo;
                    worksheet.Cells[i, 1].value = trabajo.RegistroTrabajo();
                }
                i += 6;
                if (i == 101) { i += 2; }
                if (i == 157 || i == 212 || i == 267) { i += 1; }
            }
            worksheet.Protect(123456);
            Worksheet worksheet2 = (Worksheet)workbook.Sheets[2];
            worksheet2.Unprotect(123456);
            int a = 2;
            while (worksheet2.Cells[a, 1] != null)
            {
                if (Convert.ToString(worksheet2.Cells[a, 1].Value) == ax)
                {
                    worksheet2.Cells[a, 1].Value = nombreNuevo;
                    break;
                }
                a += 10;
            }
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public bool ModificarTrabajoCompleto(ETrabajo trabajo, string nombreTrabajo, string nombreEstablecimiento, int numero)
        {
            bool guardar = false;
            _ETrabajo = new ETrabajo();
            _ETrabajo.NombreTrabajo = nombreTrabajo;
            _ETrabajo.NombreEstablecimiento = nombreEstablecimiento;
            _ETrabajo.NumEstablecimiento = numero;
            _ETrabajo.TrabajoActivo = true;
            _ETrabajo.FactorPeligrosidad = trabajo.FactorPeligrosidad;
            guardar = GuardarExcel(_ETrabajo, false);
            if (guardar)
            {
                string anteriorEstablecimiento = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{trabajo.NombreEstablecimiento}.xlsx";
                Excel.Application excelApp = new Excel.Application();
                Workbook workbook = excelApp.Application.Workbooks.Open(anteriorEstablecimiento);
                Worksheet worksheet = (Worksheet)workbook.Sheets[1];
                worksheet.Unprotect(123456);
                int i = 17;
                bool estado = false;
                while (worksheet.Cells[i, 1].value != null)
                {
                    string[] registro = worksheet.Cells[i, 1].Value.ToString().Split(',');
                    if (registro[0] == trabajo.NombreTrabajo)
                    {
                        trabajo.TrabajoActivo = false;
                        worksheet.Cells[i, 1].value = trabajo.RegistroTrabajo();
                        if (worksheet.Cells[i, 3].value != null) { estado = true; }
                        break;
                    }
                    i += 6;
                    if (i == 101) { i += 2; }
                    if (i == 157 || i == 212 || i == 267) { i += 1; }
                }
                worksheet.Protect(123456);
                workbook.Save();
                workbook.Close();
                excelApp.Quit();
                if (estado)
                {
                    List<EPeligro> listaPeligros = ListarAnalisisCompletoExcel(trabajo.NombreTrabajo, trabajo.NombreEstablecimiento);
                    GuardarRiesgosPorTrabajoExcelMatriz(_ETrabajo.NombreEstablecimiento, _ETrabajo.NombreTrabajo, listaPeligros);
                    _NEstablecimiento.ModificacionContadorTrabajoPorCambioEstablecimiento(trabajo.NumEstablecimiento,_ETrabajo.NumEstablecimiento);
                }
            }
            return guardar;
        }   
    }
}
