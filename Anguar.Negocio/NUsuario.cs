using Anguar.Entidades;
using System;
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
    public class NUsuario 
    {
        public EUsuario _EUsuario;
        private string _archivo = AppDomain.CurrentDomain.BaseDirectory + @"Usuario\Usuario.xlsx";
        
        public NUsuario() 
        {
            
        }

        //-------------------------------------------------------------------------
        //Metodos SQL
        //-------------------------------------------------------------------------

        //-------------------------------------------------------------------------
        //Metodos Excel
        //-------------------------------------------------------------------------

        public void GuardarExcel(EUsuario objeto)
        {
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i,1].value != null )
            {
                i++;
            }
            worksheet.Cells[i, 1] = objeto.Usuario;
            worksheet.Cells[i, 2] = objeto.Clave;
            worksheet.Cells[i, 3] = objeto.CodigoUnicoRecuperacion;
            worksheet.Cells[i, 4] = objeto.AltaUsuario;
            worksheet.Cells[i, 5] = objeto.UltimaActualizacion;
            worksheet.Cells[i, 6] = DateTime.Now;
            worksheet.Cells[i, 7] = objeto.Rol;
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
        }
        //ListarObjetoExcel revision DDMMAAAA:26062025 DDMMAAAA:29062025
        public EUsuario ListarObjetoExcel(string usuario, string contraseña)
        {
            _EUsuario = new EUsuario();
            _EUsuario.Usuario = "";
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToString(worksheet.Cells[i, 1].value) == usuario)
                {
                    if (Convert.ToString(worksheet.Cells[i, 2].value) == contraseña)
                    {
                        _EUsuario.Usuario = usuario;
                        _EUsuario.Rol = Convert.ToString(worksheet.Cells[i,7].Value);
                        worksheet.Cells[i, 6] = DateTime.Now;
                        break;
                    }
                    else {break;}
                }
                i++;
            }
            workbook.Protect(123456);
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            return _EUsuario;
        }

        public List<string> ListarTodosExcel()
        {
            
            List<string> listaUsuarios = new List<string>();
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                
                string usuario = Convert.ToString(worksheet.Cells[i, 1].value);
                listaUsuarios.Add(usuario);
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            return listaUsuarios;
        }
        public bool ActualizarClaveUsuarioExcel(string usuario, string curc, string clave)
        {
            bool guardar = false;
            Excel.Application excelApp = new Excel.Application();
            //excelApp.Visible = true;
            Workbook workbook = excelApp.Application.Workbooks.Open(_archivo);
            Worksheet worksheet = (Worksheet)workbook.Sheets[1];
            worksheet.Unprotect(123456);
            int i = 2;
            while (worksheet.Cells[i, 1].value != null)
            {
                if (Convert.ToString(worksheet.Cells[i, 1].value) == usuario)
                {
                    if (Convert.ToString(worksheet.Cells[i, 3].value) == curc)
                    {
                        worksheet.Cells[i, 2] = clave;
                        worksheet.Cells[i, 5] = DateTime.Now;
                        guardar = true;
                        break;
                    }
                    else { break; }
                }
                i++;
            }
            worksheet.Protect(123456);
            workbook.Save();
            workbook.Close();
            excelApp.Quit();
            return guardar;
        }
    }
}
