# Sitio personal · Claudio Jesús Robles Alvarez

## Dónde subir cada cosa

| Carpeta | Qué subir | Nombre del archivo | Dónde aparece |
|---|---|---|---|
| `proyectos_bi/<proyecto>/` | Imágenes, `.pbix`, el reporte en `.pdf` y `proyecto.txt` | `1_resumen.jpg`, `Mi_tablero.pbix` | Proyectos BI |
| `automatizacion/` | Nada a mano: GitHub Actions actualiza `datos/` todos los días. Para sumar variables, ver su `LEEME.txt` | `datos/CER.csv` | Automatización |
| `informes_pdf/` | El informe en PDF | `AAAA-MM-DD_renta-fija.pdf` | Informe diario |
| `infografias/<eje>/<tema>/` | Las infografías en PNG o JPG + una línea por imagen en `titulos.txt` (`ipc.png : TÍTULO`) | `ipc.png` o `2026-12-18_ipc.png` | Infografías (filtros por eje y tema) y portada |
| `foto/` | Tu foto, en PNG o JPG (una sola) | `foto.png` | Círculo de la portada |
| `perfil/` | Tu CV en PDF | `CV_....pdf` | Botón «Descargar CV» |

Cada carpeta tiene un `LEEME.txt` con los pasos. Desde la web de GitHub se pueden subir archivos de hasta 25 MB. Títulos, temas y descripciones van en el `.txt` de cada carpeta; si no los ponés, el título sale del nombre del archivo.

**No hay que editar ningún código ni lista.** Cada vez que alguien abre el sitio, la página mira qué archivos hay en esas carpetas y los muestra. Subís el archivo y en uno o dos minutos (lo que tarda GitHub Pages en publicar) ya aparece.

### Cómo subir desde la web de GitHub

1. Entrá a la carpeta en el repositorio.
2. **Add file → Upload files**, arrastrá el archivo y tocá **Commit changes**.
3. Para un proyecto nuevo: **Add file → Create new file** y escribí `proyectos_bi/nombre_del_proyecto/proyecto.txt`. Al poner la barra `/`, GitHub crea la carpeta. Después subí las imágenes adentro.

Para borrar algo, abrí el archivo en GitHub y usá el ícono de la papelera.

## No tocar

| Carpeta / archivo | Qué es |
|---|---|
| `index.html` | La página |
| `assets/` | Tipografías y el lector de PDF |
| `.github/workflows/actualizar_series.yml` | La tarea diaria que descarga las series del BCRA |

## Publicarlo en GitHub Pages (una sola vez)

0. Para que la tarea diaria pueda guardar los datos: **Settings → Actions → General → Workflow permissions → Read and write permissions**.

1. Creá el repositorio **público** `jesusrobles824.github.io` y subí todo el contenido de esta carpeta (que `index.html` quede en la raíz).
2. **Settings → Pages**: *Deploy from a branch*, rama **main**, carpeta **/ (root)**.
3. El sitio queda en **https://jesusrobles824.github.io**.


> El sitio funciona publicado en GitHub Pages. Si abrís `index.html` directo desde tu computadora, las pestañas se ven vacías porque la lista de archivos se lee desde GitHub.
