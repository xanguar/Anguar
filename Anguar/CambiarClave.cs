using System;
using System.Text.RegularExpressions;
using Anguar.Entidades;
using System.Windows.Forms;
using Anguar.Negocio;
using Anguar.Servicios;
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

namespace Anguar
{
    public partial class CambiarClave : Form
    {
        bool _resp;
        EUsuario usuario;
        NUsuario _NUsuario;
        public CambiarClave(EUsuario _EUsuario)
        {
            InitializeComponent();
            usuario = _EUsuario;
            _NUsuario = new NUsuario();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                _resp = Regex.IsMatch(textBox6.Text, "^([0-9])+$");
                if (_resp == false)
                { throw new Exception("Error: El CURC Ingresado No Cumple con el formato requerido"); }

                _resp = Regex.IsMatch(textBox7.Text, "^([a-zA-Z0-9]+$)");
                if (_resp == false)
                { throw new Exception("Error: La Contraseña Ingresada No Cumple con el formato requerido"); }

                _resp = Regex.IsMatch(textBox8.Text, "^([a-zA-Z0-9]+$)");
                if (_resp == false)
                { throw new Exception("Error: La Contraseña Ingresada No Cumple con el formato requerido"); }

                if (textBox7.Text != textBox8.Text) { throw new Exception("Error: las claves ingresadas no son iguales"); }
                if (MessageBox.Show($"Atencion: esta por cambiar clave para el usuario:{Environment.NewLine}{Environment.NewLine}" +
                    $"Nombre Usuario: {usuario.Usuario}{Environment.NewLine}" +
                    $"Nueva Clave: {textBox8.Text}{Environment.NewLine}{Environment.NewLine}" +
                    $"Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes) 
                {
                    _resp = _NUsuario.ActualizarClaveUsuarioExcel(usuario.Usuario,Seguridad.Encriptar1(textBox6.Text),Seguridad.Encriptar1(textBox8.Text));
                    if (_resp) { MessageBox.Show($"Cambio de Clave realizado con exito!!!{Environment.NewLine}{Environment.NewLine}" +
                        $"Su Nueva Clave es : {textBox8.Text}{Environment.NewLine}{Environment.NewLine}","Anguar"); this.Close(); }
                    else { MessageBox.Show($"Error: El CURC ingresado no corresponde con el usuario {usuario.Usuario}{Environment.NewLine}{Environment.NewLine}","Anguar"); }
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
    }
}
