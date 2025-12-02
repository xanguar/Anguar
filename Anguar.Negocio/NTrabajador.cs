using Anguar.Entidades;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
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
    public class NTrabajador
    {
        NEstablecimiento _NEstablecimiento;
        ETrabajador _ETrabajador;
        List<ETrabajador> _listaTrabajador;
        string _archivo = AppDomain.CurrentDomain.BaseDirectory + @"Trabajador\Trabajador.xlsx";
        public NTrabajador()
        {

        }

        //-------------------------------------------------------------------------
        //SQL
        //-------------------------------------------------------------------------

        //-------------------------------------------------------------------------
        //Excel
        //-------------------------------------------------------------------------
        public void GuardarExcel(ETrabajador _ETrabajador)
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                i++;
                if (i == 32 || i == 65 || i == 98 || i == 131 || i == 164 || i == 197 || i == 230 || i == 263 || i == 296) { i++; }
                if (i == 329) { break; }
            }
            worksheet.Cells[i, 1] = _ETrabajador.Nombre;
            worksheet.Cells[i, 2] = _ETrabajador.Apellido;
            worksheet.Cells[i, 3] = _ETrabajador.CUIL;
            worksheet.Cells[i, 4] = _ETrabajador.FechaIngreso.Date;
            worksheet.Cells[i, 5] = _ETrabajador.FechaNacimiento.Date;
            worksheet.Cells[i, 6] = _ETrabajador.NombrePuesto;
            worksheet.Cells[i, 7] = _ETrabajador.Activo;
            worksheet.Cells[i, 8] = _ETrabajador.TipoPuesto;
            worksheet.Cells[i, 9] = _ETrabajador.NumEstablecimiento;
            worksheet.Cells[i, 10] = _ETrabajador.CredencialART;
            worksheet.Cells[i, 11] = _ETrabajador.InduccionIngreso;
            worksheet.Cells[i, 12] = _ETrabajador.EntregaDeEPP;
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        public List<ETrabajador> ListarTodosExcel()
        {
            _listaTrabajador = new List<ETrabajador>();
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                _ETrabajador = new ETrabajador();
                _ETrabajador.Nombre = Convert.ToString(worksheet.Cells[i, 1].Value);
                _ETrabajador.Apellido = Convert.ToString(worksheet.Cells[i, 2].Value);
                _ETrabajador.CUIL = Convert.ToDouble(worksheet.Cells[i, 3].Value);
                _ETrabajador.FechaIngreso = Convert.ToDateTime(worksheet.Cells[i, 4].Value);
                _ETrabajador.FechaNacimiento = Convert.ToDateTime(worksheet.Cells[i, 5].Value);
                _ETrabajador.NombrePuesto = Convert.ToString(worksheet.Cells[i, 6].Value);
                _ETrabajador.Activo = Convert.ToBoolean(worksheet.Cells[i, 7].Value);
                _ETrabajador.TipoPuesto = Convert.ToString(worksheet.Cells[i, 8].Value);
                _ETrabajador.NumEstablecimiento = Convert.ToInt32(worksheet.Cells[i, 9].Value);
                _ETrabajador.CredencialART = Convert.ToBoolean(worksheet.Cells[i, 10].Value);
                _ETrabajador.InduccionIngreso = Convert.ToBoolean(worksheet.Cells[i, 11].Value);
                _ETrabajador.EntregaDeEPP = Convert.ToBoolean(worksheet.Cells[i, 12].Value);
                _listaTrabajador.Add(_ETrabajador);
                i++;
                if (i == 32 || i == 65 || i == 98 || i == 131 || i == 164 || i == 197 || i == 230 || i == 263 || i == 296) { i++; }
                if (i == 329) { break; }
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            return _listaTrabajador;
        }
        public void ModificacionEstadoExcel(ETrabajador _ETrabajador)
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            bool estado = false;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToDouble(worksheet.Cells[i, 3].Value) == _ETrabajador.CUIL)
                {
                    if (_ETrabajador.Activo == true)
                    {
                        worksheet.Cells[i, 7].Clear();
                        worksheet.Cells[i, 7].value = estado;
                    }
                    else
                    {
                        worksheet.Cells[i, 7].Clear();
                        estado = true;
                        worksheet.Cells[i, 7].value = estado;
                    }
                    break;
                }
                i++;
                if (i == 32 || i == 65 || i == 98 || i == 131 || i == 164 || i == 197 || i == 230 || i == 263 || i == 296) { i++; }
                if (i == 329) { break; }
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            _NEstablecimiento = new NEstablecimiento();
            _NEstablecimiento.ModificacionContadoresPorEstadoTrabajador(estado, _ETrabajador);
        }
        public void ModificacionDatosExcel(double cuil, ETrabajador trab)
        {
            int num = 0;
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToDouble(worksheet.Cells[i, 3].Value) == cuil)
                {
                    worksheet.Cells[i, 1].value = trab.Nombre;
                    worksheet.Cells[i, 2].value = trab.Apellido;
                    worksheet.Cells[i, 3].value = trab.CUIL;
                    worksheet.Cells[i, 4].value = trab.FechaIngreso.Date;
                    worksheet.Cells[i, 5].value = trab.FechaNacimiento.Date;
                    worksheet.Cells[i, 6].value = trab.NombrePuesto;
                    worksheet.Cells[i, 7].value = trab.Activo;
                    worksheet.Cells[i, 8].value = trab.TipoPuesto;
                    num = Convert.ToInt32(worksheet.Cells[i, 9].value);
                    worksheet.Cells[i, 9].value = trab.NumEstablecimiento;
                    worksheet.Cells[i, 10].value = trab.CredencialART;
                    worksheet.Cells[i, 11].value = trab.InduccionIngreso;
                    worksheet.Cells[i, 12].value = trab.EntregaDeEPP;
                    break;
                }
                i++;
                if (i == 32 || i == 65 || i == 98 || i == 131 || i == 164 || i == 197 || i == 230 || i == 263 || i == 296) { i++; }
                if (i == 329) { break; }
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            if (num != trab.NumEstablecimiento)
            {
                _NEstablecimiento = new NEstablecimiento();
                _NEstablecimiento.ModificacionContadorTrabajadorPorCambioEstablecimiento(num, trab.NumEstablecimiento);
            }
        }
        public void ModificacionDatosExcelNumEst(int numEst, int numEstAx)
        {
            Excel.Application excelApp = new Excel.Application();
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToInt32(worksheet.Cells[i, 9].Value) == numEst)
                {
                    worksheet.Cells[i, 9].value = numEstAx;
                }
                i++;
                if (i == 32 || i == 65 || i == 98 || i == 131 || i == 164 || i == 197 || i == 230 || i == 263 || i == 296) { i++; }
                if (i == 329) { break; }
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
    }
}
