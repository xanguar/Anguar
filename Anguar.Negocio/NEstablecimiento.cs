using Anguar.Entidades;
using System;
using System.IO;
using System.Collections.Generic;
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
    public class NEstablecimiento
    {
        EEstablecimiento _EEstablecimiento;
        List<EEstablecimiento> _listaEstablecimientos;
        string _archivo = AppDomain.CurrentDomain.BaseDirectory + @"Establecimiento\Establecimiento.xlsx";
        string _archivoBase = AppDomain.CurrentDomain.BaseDirectory + @"MatrizDeRiesgo\MatrizRyP.xlsx";
        //-------------------------------------------------------------------------
        //Metodos Excel
        //-------------------------------------------------------------------------
        public void GuardarExcel(EEstablecimiento _eEstablecimiento)
        {
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                i++;
            }
            worksheet.Cells[i, 1] = _eEstablecimiento.Nombre_Establecimiento;
            worksheet.Cells[i, 2] = _eEstablecimiento.Num_Establecimiento;
            worksheet.Cells[i, 3] = _eEstablecimiento.Direccion;
            worksheet.Cells[i, 4] = _eEstablecimiento.Actividad_Principal;
            worksheet.Cells[i, 5] = _eEstablecimiento.Activo;
            worksheet.Cells[i, 6] = _eEstablecimiento.VigenciaRGRL;
            worksheet.Cells[i, 7] = _eEstablecimiento.VigenciaRAR;
            worksheet.Cells[i, 8] = _eEstablecimiento.VigenciaPAT;
            worksheet.Cells[i, 9] = _eEstablecimiento.VigenciaErgonomia;
            worksheet.Cells[i, 10] = _eEstablecimiento.VigenciaIluminacion;
            worksheet.Cells[i, 11] = _eEstablecimiento.VigenciaRuido;
            worksheet.Cells[i, 12] = _eEstablecimiento.VigenciaCargaFuego;
            worksheet.Cells[i, 13] = _eEstablecimiento.CantTrabajadores;
            worksheet.Cells[i, 14] = _eEstablecimiento.CantTrabajos;
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            NuevoExcelMatrizPorEstablecimiento(_eEstablecimiento);
        }
        public List<EEstablecimiento> ListarTodosExcel()
        {
            _listaEstablecimientos = new List<EEstablecimiento>();
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                _EEstablecimiento = new EEstablecimiento();
                _EEstablecimiento.Nombre_Establecimiento = Convert.ToString(worksheet.Cells[i, 1].Value);
                _EEstablecimiento.Num_Establecimiento = Convert.ToInt32(worksheet.Cells[i, 2].Value);
                _EEstablecimiento.Direccion = Convert.ToString(worksheet.Cells[i, 3].Value);
                _EEstablecimiento.Actividad_Principal = Convert.ToString(worksheet.Cells[i, 4].Value);
                _EEstablecimiento.Activo = Convert.ToBoolean(worksheet.Cells[i, 5].Value);
                _EEstablecimiento.VigenciaRGRL = Convert.ToDateTime(worksheet.Cells[i, 6].Value);
                _EEstablecimiento.VigenciaRAR  = Convert.ToDateTime(worksheet.Cells[i, 7].Value);
                _EEstablecimiento.VigenciaPAT = Convert.ToDateTime(worksheet.Cells[i, 8].Value);
                _EEstablecimiento.VigenciaErgonomia = Convert.ToDateTime(worksheet.Cells[i, 9].Value);
                _EEstablecimiento.VigenciaIluminacion = Convert.ToDateTime(worksheet.Cells[i, 10].Value);
                _EEstablecimiento.VigenciaRuido = Convert.ToDateTime(worksheet.Cells[i, 11].Value);
                _EEstablecimiento.VigenciaCargaFuego = Convert.ToDateTime(worksheet.Cells[i, 12].Value);
                _EEstablecimiento.CantTrabajadores = Convert.ToInt16(worksheet.Cells[i, 13].Value);
                _EEstablecimiento.CantTrabajos = Convert.ToInt16(worksheet.Cells[i, 14].Value);
                _listaEstablecimientos.Add(_EEstablecimiento);
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            return _listaEstablecimientos;
        }
        public void ModificacionEstadoExcel(EEstablecimiento _Est)
        {
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i,2].value) == _Est.Num_Establecimiento)
                {
                    if (_Est.Activo == true)
                    {
                        worksheet.Cells[i, 5].Clear();
                        worksheet.Cells[i, 5].value = false;
                    }
                    else
                    {
                        worksheet.Cells[i, 5].Clear();
                        worksheet.Cells[i, 5].value = true;
                    }
                    break;
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public void ModificacionDatosExcel(int numEst,EEstablecimiento est, string nombreEst)
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            //workbook
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 2].value) == numEst)
                {
                    worksheet.Cells[i, 1].value = est.Nombre_Establecimiento;
                    worksheet.Cells[i, 2].value = est.Num_Establecimiento;
                    worksheet.Cells[i, 3].value = est.Direccion;
                    worksheet.Cells[i, 4].value = est.Actividad_Principal;
                    //worksheet.Cells[i, 5].value = est.Activo;
                    worksheet.Cells[i, 6].value = est.VigenciaRGRL;
                    worksheet.Cells[i, 7].value = est.VigenciaRAR;
                    worksheet.Cells[i, 8].value = est.VigenciaPAT;
                    worksheet.Cells[i, 9].value = est.VigenciaErgonomia;
                    worksheet.Cells[i, 10].value = est.VigenciaIluminacion;
                    worksheet.Cells[i, 11].value = est.VigenciaRuido;
                    worksheet.Cells[i, 12].value = est.VigenciaCargaFuego;
                    break;
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();

            if (est.Nombre_Establecimiento != nombreEst) 
            {
                string _archivoNuevoPorGenerar = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{est.Nombre_Establecimiento}.xlsx";
                Workbook workbook1 = excelApp.Application.Workbooks.Open(AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{nombreEst}.xlsx");
                workbook1.Save();
                workbook1.SaveCopyAs(_archivoNuevoPorGenerar);
                workbook1.Close();
                File.Delete(AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{nombreEst}.xlsx");
                Workbook workbook2 = excelApp.Application.Workbooks.Open(_archivoNuevoPorGenerar);
                Worksheet worksheet1 = (Worksheet)workbook2.Sheets[1];
                worksheet1.Unprotect(123456);
                worksheet1.Cells[1, 1].Value = est.Nombre_Establecimiento;
                worksheet1.Protect(123456);
                workbook2.Save();
                workbook2.Close();
            }
            excelApp.Quit();
        }
        public void NuevoExcelMatrizPorEstablecimiento(EEstablecimiento _EEstablecimiento)
        {
            string _archivoNuevo = AppDomain.CurrentDomain.BaseDirectory + $@"MatrizDeRiesgo\MatrizRyP{_EEstablecimiento.Nombre_Establecimiento}.xlsx";
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivoBase);
            //Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            workbook.Save();
            workbook.SaveCopyAs(_archivoNuevo);
            workbook.Close();
            workbook = excelApp.Application.Workbooks.Open(_archivoNuevo);
            Worksheet worksheet1 = (Worksheet)workbook.Sheets[1];
            worksheet1.Unprotect(123456);
            worksheet1.Cells[1, 1].Value = _EEstablecimiento.Nombre_Establecimiento;
            worksheet1.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public void SumarTrabajador(ETrabajador trabajador) 
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null) 
            {
                if (Convert.ToInt32(worksheet.Cells[i,2].value) == trabajador.NumEstablecimiento) 
                {
                    int aux = Convert.ToInt32(worksheet.Cells[i, 13].value);
                    aux += 1;
                    worksheet.Cells[i, 13] = aux;
                    aux = Convert.ToInt32(worksheet.Cells[i, 15].value);
                    aux += 1;
                    worksheet.Cells[i, 15] = aux;
                    break;
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public void ModificacionContadoresPorEstadoTrabajador(bool estado, ETrabajador trabajador) 
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 2].value) == trabajador.NumEstablecimiento)
                {
                    int aux = Convert.ToInt32(worksheet.Cells[i, 13].value);
                    if (estado) { aux += 1; } else { aux -= 1; }
                    worksheet.Cells[i, 13] = aux;
                    break;
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public void ModificacionContadorTrabajadorPorCambioEstablecimiento(int anterior, int nuevo)
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 2].value) == anterior)
                {
                    int aux = Convert.ToInt32(worksheet.Cells[i, 13].value);
                    aux -= 1; 
                    worksheet.Cells[i, 13] = aux;
                    break;
                }
                i++;
            }
            i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 2].value) == nuevo)
                {
                    int aux = Convert.ToInt32(worksheet.Cells[i, 13].value);
                    aux += 1;
                    worksheet.Cells[i, 13] = aux;
                    break;
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public void SumarTrabajo(ETrabajo trabajo)
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 2].value) == trabajo.NumEstablecimiento)
                {
                    int aux = Convert.ToInt32(worksheet.Cells[i, 14].value);
                    aux += 1;
                    worksheet.Cells[i, 14] = aux;
                    aux = Convert.ToInt32(worksheet.Cells[i, 16].value);
                    aux += 1;
                    worksheet.Cells[i, 16] = aux;
                    break;
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public void ModificacionContadoresPorEstadoTrabajo(bool estado, int establecimiento) 
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 2].value) == establecimiento)
                {
                    int aux = Convert.ToInt32(worksheet.Cells[i, 14].value);
                    if (estado) { aux += 1; } else { aux -= 1; }
                    worksheet.Cells[i, 14] = aux;
                    break;
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public void ModificacionContadorTrabajoPorCambioEstablecimiento(int anterior, int nuevo) 
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 2].value) == anterior)
                {
                    int aux = Convert.ToInt32(worksheet.Cells[i, 14].value);
                    aux -= 1;
                    worksheet.Cells[i, 14] = aux;
                    break;
                }
                i++;
            }
            i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 2].value) == nuevo)
                {
                    int aux = Convert.ToInt32(worksheet.Cells[i, 14].value);
                    aux += 1;
                    worksheet.Cells[i, 14] = aux;
                    break;
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
    }
}
