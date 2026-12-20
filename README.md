# Estadísticas de progreso

Aplicación local para cargar archivos Excel o CSV, explorar cualquier columna y crear gráficos de barras o pastel.

## Requisitos

- Node.js 22.12 o superior
- npm, incluido con Node.js

## Instalar e iniciar

Abre PowerShell en la carpeta del proyecto y ejecuta:

    cd "C:\Users\ERNESTO JUAREZ\Documents\Estadisticas-de-Progresos"
    npm install
    npm run dev

Abre en el navegador la dirección local que muestre Vite en la terminal. Para iniciar con el comando corto también puedes ejecutar npm start.

## Compilar para producción

    npm run build
    npm run preview

## Cargar y analizar datos

1. Abre Cargar Excel y selecciona o arrastra un archivo .xlsx o .csv.
2. La primera fila debe contener los nombres de las columnas; cada fila siguiente se interpreta como un registro.
3. Confirma la importación. Cada archivo nuevo reemplaza por completo los datos cargados anteriormente.
4. En Visualizar datos, elige cualquier columna en Estadísticas por columna.
5. Consulta el total de filas, valores no vacíos y valores distintos. Si todos los valores de la columna son numéricos, también verás suma y promedio.
6. Cambia entre Barras y Pastel para comparar las categorías de esa columna. Los gráficos incluyen todas las categorías de la columna seleccionada; las leyendas y barras pueden desplazarse cuando hay muchos valores distintos.

No se requieren nombres de columnas específicos para cargar o explorar el archivo. Se pueden analizar campos de texto, numéricos, lugares, sitios, fechas u otras categorías. Las celdas vacías se omiten en el cálculo de distribución. Las estadísticas QC adicionales se muestran cuando el archivo incluye columnas como Estado QC, Cierre ISDP o Errores.

## Formatos y comportamiento

- Excel: .xlsx. Se lee la primera hoja del libro.
- CSV: .csv con encabezados en la primera fila.
- Las columnas y valores originales se conservan en la tabla de registros.
- Si existe una columna reconocida como ID, las filas repetidas por ese ID se consolidan y se conserva la última.
- Los datos se procesan en el navegador y no se guardan entre recargas. Después de recargar, vuelve a aparecer la base de ejemplo y hay que importar el archivo otra vez.
