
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

namespace Anguar.Entidades
{
    public class EEstadisticasPersonales
    {
        public double CUIL { get; set; }
        public List<int> HsIdeales { get; set; }
        public List<int> HsReales { get; set; }
        public List<int> AccCTP { get; set; }
        public List<int> AccSTP { get; set; }
        public List<int> AICI { get; set; }
        public List<int> DiasPerd { get; set; }
    }
}
