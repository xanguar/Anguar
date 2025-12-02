using Anguar.Entidades;
using Anguar.Negocio;
using Anguar.Servicios;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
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
    
    public partial class FormIngreso : Form
    {
        
        public NUsuario _NUsuario;
        List<string> _listaUsuarios;
        public EUsuario _EUsuario;
        bool _resp;
        public FormIngreso()
        {
            InitializeComponent();
            _NUsuario = new NUsuario();
            _listaUsuarios = _NUsuario.ListarTodosExcel();
            _EUsuario = new EUsuario();
        }
        //button1_Click=Ingresar y ListarObjetoExcel (ultima revision DDMMAAAA03062025:DDMMAAAA26062025:DDMMAAAA29062025:DDMMAAAA01072025)
        private void button1_Click(object sender, EventArgs e)
        {
            try{
                //**************************************************************************************************************
                if (textBox1.Text.Length == 0 || textBox2.Text.Length == 0)
                {throw new Exception("Error al ingresar: Se deben completar todos los campos");}
                //**************************************************************************************************************
                _resp = Regex.IsMatch(textBox1.Text, "^([0-9])+$");
                if (_resp == false){throw new Exception("Error: El Usuario Ingresado No Cumple con el formato requerido");}
                //**************************************************************************************************************
                _resp = Regex.IsMatch(textBox2.Text, "^([a-zA-Z0-9]+$)");
                if (_resp == false){throw new Exception("Error: La Clave Ingresada No Cumple con el formato requerido");}
                //**************************************************************************************************************
                string aux = _listaUsuarios.FirstOrDefault((x) => x == textBox1.Text);
                if (aux != textBox1.Text) { throw new Exception("Error: el usuario ingresado no existe!!"); }
                //**************************************************************************************************************
                _EUsuario = _NUsuario.ListarObjetoExcel(textBox1.Text, Seguridad.Encriptar1(textBox2.Text));
                if (_EUsuario.Usuario == textBox1.Text)
                {
                    MessageBox.Show($"{Environment.NewLine}{Environment.NewLine}{Environment.NewLine}{Environment.NewLine}{Environment.NewLine}{Environment.NewLine}" +
                        $"                                      Bienvenido Usuario {_EUsuario.Usuario}                                                  " +
                        $"{Environment.NewLine}{Environment.NewLine}{Environment.NewLine}{Environment.NewLine}{Environment.NewLine}{Environment.NewLine}", 
                        "Anguar");
                    MenuPrincipal _menu = new MenuPrincipal(_EUsuario);
                    textBox1.Clear(); textBox2.Clear();
                    _menu.ShowDialog();
                }
                else
                {
                    throw new Exception("Clave Incorrecta");
                }
                    
                
            }catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }
        //button2_Click=Registrar Nuevo Usuario y GuardarExcel (ultima revision ok DDMMAAAA03062025//ultima revision ok DDMMAAAA29062025:DDMMAAAA01072025)
        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                //**************************************************************************************************************
                if (textBox3.Text.Length == 0 || textBox4.Text.Length == 0 || textBox5.Text.Length == 0)
                {throw new Exception("Error: Se deben completar todos los campos");}
                //**************************************************************************************************************
                _resp = Regex.IsMatch(textBox3.Text, "^([0-9])+$");
                if (_resp == false)
                {throw new Exception("Error: El Usuario Ingresado No Cumple con el formato requerido");}
                //**************************************************************************************************************
                foreach (string usuario in _listaUsuarios)
                {
                    if (usuario == textBox3.Text){throw new Exception("Error: El Usuario que intenta ingresar SE ENCUENTRA REGISTRADO!!!!");}
                }
                //**************************************************************************************************************
                _resp = Regex.IsMatch(textBox4.Text, "^([a-zA-Z0-9]+$)");
                if(_resp == false)
                {throw new Exception("Error: La Clave Ingresada No Cumple con el formato requerido");}
                //**************************************************************************************************************
                _resp = Regex.IsMatch(textBox5.Text, "^([a-zA-Z0-9]+$)");
                if (_resp == false)
                {throw new Exception("Error: La Confirmación de Clave Ingresada No Cumple con el formato requerido");}
                //**************************************************************************************************************
                if (textBox4.Text != textBox5.Text)
                {throw new Exception("Error: La clave y la confirmación de clave no coinciden");}
                //**************************************************************************************************************
                if (radioButton1.Checked == false && radioButton2.Checked == false && radioButton3.Checked == false && radioButton4.Checked == false && radioButton5.Checked == false && radioButton6.Checked == false) 
                { throw new Exception("Error: se debe seleccionar algun Tipo de Rol de Usuario"); }
                //**************************************************************************************************************
                string rol = radioButton6.Text;
                if (radioButton1.Checked == true) { rol = radioButton1.Text; }
                if (radioButton2.Checked == true) { rol = radioButton2.Text; }
                if (radioButton3.Checked == true) { rol = radioButton3.Text; }
                if (radioButton4.Checked == true) { rol = radioButton4.Text; }
                if (radioButton5.Checked == true) { rol = radioButton5.Text; }
                //**************************************************************************************************************
                //Consulta para confirmación de Alta de Usuario
                if (MessageBox.Show($"Atencion: Está por dar de alta{Environment.NewLine}{Environment.NewLine}" +
                    $"Usuario:.........{textBox3.Text}{Environment.NewLine}" +
                    $"Rol:.............{rol}{Environment.NewLine}" +
                    $"Clave:...........{textBox4.Text}{Environment.NewLine}{Environment.NewLine}" +
                    $"IMPORTANTE: después del alta,se mostrará en pantalla (CURC) Código  Único de Recuperación de Clave asociado a su usuario.{Environment.NewLine}" +
                    $"Se recomienda guardar en lugar seguro, es la única formar de cambiar y/o recuperar clave en caso de olvido" +
                    $"{Environment.NewLine}{Environment.NewLine}¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)==DialogResult.Yes)
                {   //Si se confirma la acción, se genera Usuario y CURC asociado
                    int curc = new Random().Next(100000, 9999999);
                    _EUsuario.Usuario = textBox3.Text;
                    _EUsuario.Clave = Seguridad.Encriptar1(textBox4.Text);
                    _EUsuario.CodigoUnicoRecuperacion = Seguridad.Encriptar1(curc.ToString());
                    _EUsuario.AltaUsuario = DateTime.Now.Date;
                    _EUsuario.UltimaActualizacion = DateTime.Now;
                    _EUsuario.Rol = rol;
                    _NUsuario.GuardarExcel(_EUsuario);
                    textBox3.Clear();textBox4.Clear();textBox5.Clear();
                    //Visualización de aviso por confirmación de Alta y CURC
                    MessageBox.Show($"¡¡¡Exitoso Registro de Usuario!!!{Environment.NewLine}{Environment.NewLine}" +
                    $"Su Código Único de Recuperación de Clave (CURC) es: {curc}","Anguar");
                    this.Close();
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message,"Anguar"); }
        }
        //button3_Click=Actualizar Clave(ultima revision ok DDMMAAAA29062025:DDMMAAAA01072025)
        private void button3_Click(object sender, EventArgs e)
        {
            try
            {
                //**************************************************************************************************************
                _resp = Regex.IsMatch(textBox7.Text, "^([0-9])+$");
                if (_resp == false)
                { throw new Exception("Error: El Usuario Ingresado No Cumple con el formato requerido"); }
                //**************************************************************************************************************
                _resp = Regex.IsMatch(textBox6.Text, "^([0-9])+$");
                if (_resp == false)
                { throw new Exception("Error: El CURC Ingresado No Cumple con el formato requerido"); }
                //**************************************************************************************************************
                _resp = Regex.IsMatch(textBox8.Text, "^([a-zA-Z0-9]+$)");
                if (_resp == false)
                { throw new Exception("Error: La Clave Ingresada No Cumple con el formato requerido"); }
                //**************************************************************************************************************
                string aux = _listaUsuarios.FirstOrDefault((x)=> x == textBox7.Text);
                if (aux != textBox7.Text) { throw new Exception("Error: el usuario ingresado no existe!!"); }
                //**************************************************************************************************************
                if (MessageBox.Show($"Atencion: esta intentando actualizar la clave del siguiente usuario{Environment.NewLine}" +
                    $"Usuario: {textBox7.Text}{Environment.NewLine}" +
                    $"¿¿Desea Continuar??{Environment.NewLine}{Environment.NewLine}","Anguar",MessageBoxButtons.YesNo)== DialogResult.Yes) 
                {
                    bool guardar = _NUsuario.ActualizarClaveUsuarioExcel(textBox7.Text, Seguridad.Encriptar1(textBox6.Text),Seguridad.Encriptar1(textBox8.Text));
                    if (guardar) { MessageBox.Show($"Clave actualizada con exito ", "Anguar"); textBox6.Clear(); textBox7.Clear(); textBox8.Clear(); }
                    else { MessageBox.Show("Fallo la actualizacion de Clave ==> CURC Incorrecto, vuelva a intentar","Anguar"); }
                }
            }
            catch (Exception ex) { MessageBox.Show(ex.Message, "Anguar"); }
        }
    }
}
