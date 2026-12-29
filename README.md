# autoMdC · MdC Studio

App local para trabajar los 6 Modelos de Costos (MdC) de la licitación BBVA Perú 2027-2031 como **un solo libro**
(Independiente como maestro) y mantener al día el **Anexo 7** bloque por bloque.

La app está en [`proyecto_mdc/herramientas/mdc_studio/`](proyecto_mdc/herramientas/mdc_studio/) y su manual completo en
[`README.md`](proyecto_mdc/herramientas/mdc_studio/README.md).

**Para seguir el trabajo (otro equipo, otra persona o una IA): [`CONTINUAR_AQUI.md`](CONTINUAR_AQUI.md)**, que dice dónde
quedó cada fase, qué sigue y las reglas que no hay que romper. El estado de los archivos Ver2.0 está en
[`ESTADO_2026-12-02.md`](ESTADO_2026-12-02.md).

## Correrla en tu PC

1. **Python 3.10 o superior** ([python.org](https://www.python.org/downloads/); en Windows marca «Add python.exe to PATH»).
2. **LibreOffice** (recomendado, para recalcular los MdC). En Windows, si no está, la app usa Excel.
3. Descarga el código: botón verde **Code → Download ZIP** (en la rama `main`) y descomprímelo,
   o `git clone https://github.com/Bavila25/autoMdC.git`.
4. Abre `proyecto_mdc/herramientas/mdc_studio/` y haz doble clic en **`iniciar.bat`** (Windows) o corre
   `./iniciar.sh` (Mac/Linux). La primera vez instala las dependencias; luego abre `http://127.0.0.1:8765/`.
5. En la app, **Archivos → Subir**: los 6 MdC (.xlsx) y el Anexo 7. Los Excel **no están en el repositorio** (pesan y
   son confidenciales): quedan solo en tu PC, en `workspace/originales/`.
