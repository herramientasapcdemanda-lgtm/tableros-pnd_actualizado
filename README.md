# Tableros de alineación PND de cooperantes · APC-Colombia (DGDCI)

Este repositorio publica dos tableros con un enlace fijo:

| Tablero | Dirección |
|---|---|
| Alineación de los cooperantes con el PND 2026–2030 | `https://NOMBRE-DEL-PROYECTO.pages.dev/` |
| Misión Crecer | `https://NOMBRE-DEL-PROYECTO.pages.dev/mision-crecer/` |

Para actualizarlos solo se sube la matriz en Excel. Todo lo demás se hace solo.

---

## Uso diario: actualizar los tableros

1. Entre a este repositorio en github.com y abra la carpeta **`matriz`**.
2. Pulse **Add file → Upload files** y arrastre el Excel nuevo.
3. Abajo, en **Commit changes**, escriba un mensaje corto (por ejemplo «Matriz DNP_6») y pulse **Commit changes**.
4. Espere unos 2 minutos. El proceso:
   - revisa la matriz;
   - si todo está bien, actualiza los dos tableros en los mismos enlaces;
   - deja el HTML para otras áreas en la carpeta **`visor`**;
   - escribe en **`reportes/ultimo_reporte.md`** qué respuestas cambiaron frente a la versión anterior.
5. Borre de la carpeta `matriz` el Excel anterior (abra el archivo → icono de papelera → Commit changes). Si quedan varios, se usa el último que se subió. Si sube el archivo nuevo **con el mismo nombre** que el anterior, lo reemplaza y no hay que borrar nada.

Para ver cómo va: pestaña **Actions**. Un círculo verde significa que se publicó; una X roja, que no se publicó.

## Si algo está mal en la matriz

Si la revisión encuentra un error, **no publica nada** y los tableros siguen con la versión anterior. GitHub le envía un correo. En **Actions →** la ejecución con la X roja aparece la lista de lo que hay que corregir, con el cooperante, el ítem y la celda.

La revisión detiene la publicación si:

| Revisión | Ejemplo |
|---|---|
| Falta la hoja «Matriz» o «Parámetros» | Se subió otro archivo |
| No hay cooperantes en la fila de encabezados | El archivo se guardó con un programa que no calcula fórmulas: ábralo en Excel, guárdelo y súbalo de nuevo |
| Una respuesta de ítem no es «Nivel cero», «Nivel uno» o «Nivel dos» | «Nivel 2», texto escrito a mano |
| Un cooperante aparece dos veces | |
| Los pesos de la Misión Crecer no suman 100, o un ítem no tiene peso | |
| Cambió la estructura de ejes, temáticas o ítems | Se renombró, borró o agregó un ítem |
| Un cooperante que tenía respuestas quedó vacío o desapareció | Se borró una columna |

Las dos últimas pueden ser cambios intencionales. En ese caso suba otra vez el archivo y escriba **«cambio de estructura»** en el mensaje del paso 3.

También deja avisos que **no** impiden publicar: tendencia de operaciones no reconocida, cooperante sin modalidad o varios archivos en la carpeta `matriz`.

## HTML para otras áreas

En la carpeta **`visor`** quedan dos archivos con la fecha de publicación:

- `Tablero_alineacion_PND_AAAA-MM-DD.html`
- `Tablero_Mision_Crecer_AAAA-MM-DD.html`

Ábralos, pulse **Download raw file** (icono de descarga) y envíelos. Traen los datos incluidos y abren con doble clic, sin instalar nada.

## Quién puede hacer qué

- **Subir la matriz y descargar el HTML**: solo las personas con acceso a este repositorio privado (por defecto, solo usted). Para dar acceso a alguien: **Settings → Collaborators**.
- **Ver los tableros**: cualquiera que tenga el enlace. En los tableros publicados y en el HTML del visor no se puede cargar otra matriz ni descargar una copia con otros datos.
- Los tableros piden a los buscadores (Google y otros) que no los indexen. Solo los encuentra quien tiene el enlace.

## Qué hay en cada carpeta

| Carpeta | Contenido | ¿La edita usted? |
|---|---|---|
| `matriz/` | El Excel de la matriz | Sí, es lo único que se sube |
| `publicado/` | Los tableros que muestra Cloudflare | No, se genera solo |
| `visor/` | HTML para otras áreas | No, se genera solo |
| `reportes/` | Reporte de la última publicación y copia de los datos publicados (con ella se comparan los cambios) | No, se genera solo |
| `plantillas/` | Diseño de los tableros | Solo si se cambia el diseño |
| `scripts/` | Proceso de revisión y generación | No |
| `.github/workflows/` | Instrucción que ejecuta el proceso al subir la matriz | No |
| `extras/` | Redirección de los enlaces antiguos de Netlify (se usa una sola vez) | Una vez |

---

## Configuración inicial (se hace una sola vez)

### 1. Crear el repositorio en GitHub

1. Cree una cuenta gratuita en github.com, si no la tiene.
2. Pulse **New repository**. Nombre: `tableros-pnd`. Marque **Private**. Pulse **Create repository**.
3. En la página del repositorio vacío, pulse **uploading an existing file**. Arrastre **todo el contenido** de la carpeta descomprimida, no la carpeta misma. Pulse **Commit changes**.
4. Revise que exista la carpeta `.github/workflows` con el archivo `publicar.yml`. En algunos equipos las carpetas que empiezan por punto no se suben al arrastrar. Si falta, créela así: **Add file → Create new file**, escriba como nombre `.github/workflows/publicar.yml`, pegue el contenido de ese archivo y pulse **Commit changes**.
5. Vaya a **Actions**, elija **Publicar tableros** y pulse **Run workflow**. En 1 o 2 minutos debe aparecer el círculo verde.

### 2. Conectar Cloudflare Pages

1. Cree una cuenta gratuita en dash.cloudflare.com.
2. Vaya a **Workers & Pages → Create**. Si la pantalla ofrece crear un *Worker*, busque la pestaña o el enlace **Pages** y elija **Import an existing Git repository** (*Connect to Git*).
3. Conecte su cuenta de GitHub. Cuando pregunte a qué repositorios dar acceso, elija **Only select repositories → tableros-pnd**.
4. Configure:
   - **Project name**: el nombre que tendrá el enlace (por ejemplo `alineacion-pnd-apc` → `https://alineacion-pnd-apc.pages.dev`).
   - **Production branch**: `main`.
   - **Framework preset**: `None`.
   - **Build command**: vacío. Si no lo deja vacío, escriba `exit 0`.
   - **Build output directory**: `publicado`.
5. Pulse **Save and Deploy**. Al terminar aparece el enlace.
6. Recomendado: en el proyecto, **Settings → Build → Build watch paths → Include paths**: `publicado/*`. Así Cloudflare publica solo cuando el proceso termina bien, y no cada vez que se sube un Excel.
7. Opcional: en **Notifications** de Cloudflare se puede activar un correo cuando una publicación falle.

### 3. Actualizar este documento

Reemplace `NOMBRE-DEL-PROYECTO` al inicio de este archivo por el nombre del proyecto en Cloudflare.

### 4. Enlaces antiguos de Netlify (opcional)

Para que quien abra los enlaces antiguos llegue a los nuevos:

1. En los archivos de `extras/redireccion-netlify/` reemplace `NOMBRE-DEL-PROYECTO` por el nombre real.
2. Arrastre la carpeta `alineacion` al sitio de Netlify del tablero de alineación (**Deploys → arrastrar carpeta**), y la carpeta `mision-crecer` al de Misión Crecer.

Esa es la última publicación en Netlify. Consume créditos una sola vez.

## Límites del plan gratuito

- **Cloudflare Pages**: visitas y tráfico ilimitados; hasta 500 publicaciones al mes.
- **GitHub**: repositorios privados gratis; 2.000 minutos al mes de procesos automáticos. Cada actualización usa cerca de 1 minuto.
