const http = require('http');
const exceljs = require('exceljs');

// Crear el servidor HTTP
const server = http.createServer((req, res) => {
    // Ruta /reporte para generar y descargar el archivo Excel
    if (req.url === '/reporte') {
        // Crear un libro de Excel en memoria
        const workbook = new exceljs.Workbook();
        const worksheet = workbook.addWorksheet('Ventas');

        // Definir las cabeceras
        worksheet.columns = [
            { header: 'Producto', key: 'producto', width: 30 },
            { header: 'Cantidad', key: 'cantidad', width: 10 },
            { header: 'Precio', key: 'precio', width: 10 }
        ];

        // Añadir datos de ejemplo (20 filas)
        const data = [
            { producto: 'Producto 1', cantidad: 10, precio: 100 },
            { producto: 'Producto 2', cantidad: 15, precio: 200 },
            { producto: 'Producto 3', cantidad: 5, precio: 150 },
            { producto: 'Producto 4', cantidad: 8, precio: 80 },
            { producto: 'Producto 5', cantidad: 20, precio: 120 },
            { producto: 'Producto 6', cantidad: 12, precio: 50 },
            { producto: 'Producto 7', cantidad: 7, precio: 70 },
            { producto: 'Producto 8', cantidad: 18, precio: 90 },
            { producto: 'Producto 9', cantidad: 6, precio: 60 },
            { producto: 'Producto 10', cantidad: 11, precio: 110 },
            { producto: 'Producto 11', cantidad: 14, precio: 140 },
            { producto: 'Producto 12', cantidad: 9, precio: 180 },
            { producto: 'Producto 13', cantidad: 13, precio: 130 },
            { producto: 'Producto 14', cantidad: 16, precio: 160 },
            { producto: 'Producto 15', cantidad: 19, precio: 190 },
            { producto: 'Producto 16', cantidad: 4, precio: 40 },
            { producto: 'Producto 17', cantidad: 10, precio: 110 },
            { producto: 'Producto 18', cantidad: 14, precio: 140 },
            { producto: 'Producto 19', cantidad: 9, precio: 90 },
            { producto: 'Producto 20', cantidad: 5, precio: 50 },
        ];

        worksheet.addRows(data);

        // Configurar las cabeceras para la descarga del archivo
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        res.setHeader('Content-Disposition', 'attachment; filename=ventas.xlsx');

        // Enviar el archivo Excel como un stream de datos al cliente
        workbook.xlsx.write(res)
            .then(() => {
                res.end(); // Termina la respuesta HTTP
            })
            .catch((err) => {
                // Manejo de errores si ocurre un problema al generar el Excel
                res.statusCode = 500;
                res.setHeader('Content-Type', 'text/plain');
                res.end('Error generando el archivo Excel.');
            });

    } else {
        // Validación de rutas: si no es /reporte, devuelve el mensaje
        res.statusCode = 404;
        res.setHeader('Content-Type', 'text/plain');
        res.end('Visita /reporte para descargar el Excel');
    }
});

// Escuchar en el puerto 3000
server.listen(3000, () => {
    console.log('Servidor corriendo en http://localhost:3000');
});
