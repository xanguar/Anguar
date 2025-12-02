using System;
using System.Security.Cryptography;
using System.Text;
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

namespace Anguar.Servicios
{
    public class Seguridad
    {
        public static string Encriptar1(string texto)
        {
            try
            {
                UnicodeEncoding enc = new UnicodeEncoding();
                SHA512 sha512 = SHA512.Create();
                byte[] resultado = sha512.ComputeHash(enc.GetBytes(texto));
                texto = Convert.ToBase64String(resultado);
                return texto;
            }
            catch (CryptographicException ex) { throw ex; }
            catch (Exception ex) { throw ex; }
        }
    }
}
