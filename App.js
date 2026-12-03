
document.addEventListener("DOMContentLoaded", function () {
    "use strict";

    // ==========================================
    // CONFIGURACIÓN Y ALMACENAMIENTO
    // ==========================================

    const CLAVES = {
        productos: "quesera_productos",
        contactos: "quesera_contactos",
        ventas: "quesera_ventas",
        usuarios: "quesera_usuarios",
        usuarioActual: "quesera_usuario_actual"
    };

    function leerDatos(clave) {
        try {
            const datos = JSON.parse(localStorage.getItem(clave) || "[]");
            return Array.isArray(datos) ? datos : [];
        } catch (error) {
            console.error("No se pudieron leer los datos:", clave, error);
            return [];
        }
    }

    function guardarDatos(clave, datos) {
        try {
            localStorage.setItem(clave, JSON.stringify(datos));
            return true;
        } catch (error) {
            console.error("No se pudieron guardar los datos:", error);
            alert("No fue posible guardar la información. Revisa el almacenamiento del navegador.");
            return false;
        }
    }

    function crearId() {
        return Date.now().toString(36) +
            Math.random().toString(36).slice(2, 8);
    }

    function normalizar(texto) {
        return String(texto || "")
            .trim()
            .toLocaleLowerCase("es");
    }

    function obtenerValor(id) {
        const elemento = document.getElementById(id);
        return elemento ? elemento.value.trim() : "";
    }

    function mostrarMensaje(id, mensaje, tipo) {
        const elemento = document.getElementById(id);
        if (!elemento) return;

        elemento.textContent = mensaje;
        elemento.classList.remove("mensaje-exito", "mensaje-error");

        if (elemento.classList.contains("ventas-mensaje")) {
            elemento.classList.remove("visible", "error", "exito");
        }

        if (tipo === "exito") {
            elemento.classList.add("mensaje-exito");
        } else if (tipo === "error") {
            elemento.classList.add("mensaje-error");
        }

        if (elemento.classList.contains("ventas-mensaje") && tipo) {
            elemento.classList.add("visible", tipo);
        }
    }

    function escaparHTML(valor) {
        return String(valor ?? "").replace(/[&<>"']/g, function (caracter) {
            const entidades = {
                "&": "&amp;",
                "<": "&lt;",
                ">": "&gt;",
                '"': "&quot;",
                "'": "&#39;"
            };

            return entidades[caracter];
        });
    }

    function formatoPesos(valor) {
        return new Intl.NumberFormat("es-CO", {
            style: "currency",
            currency: "COP",
            maximumFractionDigits: 0
        }).format(Number(valor) || 0);
    }

    function formatoFecha(fecha) {
        if (!fecha) return "—";

        const partes = String(fecha).split("-");
        if (partes.length === 3) {
            return `${partes[2]}/${partes[1]}/${partes[0]}`;
        }

        return fecha;
    }

    function fechaHoy() {
        const fecha = new Date();
        const anio = fecha.getFullYear();
        const mes = String(fecha.getMonth() + 1).padStart(2, "0");
        const dia = String(fecha.getDate()).padStart(2, "0");

        return `${anio}-${mes}-${dia}`;
    }

    function obtenerProductos() {
        return leerDatos(CLAVES.productos);
    }

    function guardarProductos(productos) {
        return guardarDatos(CLAVES.productos, productos);
    }

    // ==========================================
    // IMPORTAR PRODUCTOS DESDE EXCEL
    // ==========================================

    const botonImportarExcel = document.getElementById("btn-importar-excel");
    const archivoExcelProductos = document.getElementById("archivo-excel-precios");

    if (botonImportarExcel && archivoExcelProductos) {
        botonImportarExcel.addEventListener("click", function () {
            const archivo = archivoExcelProductos.files[0];

            if (!archivo) {
                mostrarMensaje(
                    "mensaje-importar-excel",
                    "Primero selecciona tu archivo Excel.",
                    "error"
                );
                return;
            }

            if (typeof XLSX === "undefined") {
                mostrarMensaje(
                    "mensaje-importar-excel",
                    "No se pudo cargar el lector de Excel. Revisa tu conexión a Internet.",
                    "error"
                );
                return;
            }

            const lector = new FileReader();

            lector.onload = function (evento) {
                try {
                    const datos = new Uint8Array(evento.target.result);
                    const libro = XLSX.read(datos, { type: "array" });
                    const hoja = libro.Sheets[libro.SheetNames[0]];
                    const filas = XLSX.utils.sheet_to_json(hoja, {
                        defval: ""
                    });

                    if (!filas.length) {
                        throw new Error("La hoja no contiene productos.");
                    }

                    function buscarColumna(fila, nombre) {
                        const clave = normalizar(nombre);
                        const encontrada = Object.keys(fila).find(function (columna) {
                            return normalizar(columna) === clave;
                        });
                        return encontrada ? fila[encontrada] : "";
                    }

                    const productos = obtenerProductos();
                    let importados = 0;

                    filas.forEach(function (fila) {
                        const nombre = String(
                            buscarColumna(fila, "Nombre del producto")
                        ).trim();

                        if (!nombre) return;

                        const activo = normalizar(
                            buscarColumna(fila, "Activo")
                        );

                        if (activo === "no") return;

                        const precioTexto = String(
                            buscarColumna(fila, "Precio COP")
                        ).trim();

                        const cantidadTexto = String(
                            buscarColumna(fila, "Cantidad disponible")
                        ).trim();

                        const precio = Number(precioTexto);
                        const cantidad = Number(cantidadTexto);

                        if (
                            precioTexto === "" ||
                            cantidadTexto === "" ||
                            !Number.isFinite(precio) ||
                            precio < 0 ||
                            !Number.isInteger(cantidad) ||
                            cantidad < 0
                        ) {
                            throw new Error(
                                'Revisa el precio y la cantidad del producto "' +
                                nombre + '". Deben ser números válidos.'
                            );
                        }

                        const categoria = String(
                            buscarColumna(fila, "Categoría") || "Otros derivados"
                        ).trim();

                        const descripcion = String(
                            buscarColumna(fila, "Descripción") || ""
                        ).trim();

                        const existente = productos.find(function (producto) {
                            return normalizar(producto.nombre) === normalizar(nombre);
                        });

                        if (existente) {
                            existente.categoria = categoria;
                            existente.precio = precio;
                            existente.cantidad = cantidad;
                            existente.descripcion = descripcion;
                        } else {
                            productos.push({
                                id: crearId(),
                                nombre: nombre,
                                categoria: categoria,
                                precio: precio,
                                cantidad: cantidad,
                                descripcion: descripcion,
                                creado: new Date().toISOString()
                            });
                        }

                        importados++;
                    });

                    if (importados === 0) {
                        throw new Error(
                            "No se encontraron productos activos con nombre válido."
                        );
                    }

                    if (!guardarProductos(productos)) return;

                    renderizarProductos();

                    mostrarMensaje(
                        "mensaje-importar-excel",
                        "Importación terminada. Productos procesados: " +
                        importados + ". Revisa el catálogo y el inventario.",
                        "exito"
                    );

                    archivoExcelProductos.value = "";
                } catch (error) {
                    mostrarMensaje(
                        "mensaje-importar-excel",
                        "No se pudo importar: " + error.message,
                        "error"
                    );
                }
            };

            lector.onerror = function () {
                mostrarMensaje(
                    "mensaje-importar-excel",
                    "No se pudo leer el archivo seleccionado.",
                    "error"
                );
            };

            lector.readAsArrayBuffer(archivo);
        });
    }

    function obtenerContactos() {
        return leerDatos(CLAVES.contactos);
    }

    function guardarContactos(contactos) {
        return guardarDatos(CLAVES.contactos, contactos);
    }

    function obtenerVentas() {
        return leerDatos(CLAVES.ventas);
    }

    function guardarVentas(ventas) {
        return guardarDatos(CLAVES.ventas, ventas);
    }

    // ==========================================
    // RESUMEN GENERAL DE LA APLICACIÓN
    // ==========================================

    function actualizarResumen() {
        const productos = obtenerProductos();
        const contactos = obtenerContactos();
        const ventas = obtenerVentas();

        const totalUnidades = productos.reduce(function (total, producto) {
            return total + (Number(producto.cantidad) || 0);
        }, 0);

        const totalVentas = ventas.reduce(function (total, venta) {
            return total + (Number(venta.total) || 0);
        }, 0);

        const totalClientes = contactos.filter(function (contacto) {
            return normalizar(contacto.tipo) === "cliente";
        }).length;

        const totalProveedores = contactos.filter(function (contacto) {
            return normalizar(contacto.tipo) === "proveedor";
        }).length;

        const valores = {
            "total-productos": productos.length,
            "total-unidades": totalUnidades,
            "total-contactos": contactos.length,
            "total-clientes": totalClientes,
            "total-proveedores": totalProveedores,
            "total-ventas": formatoPesos(totalVentas),
            "cantidad-ventas": ventas.length,
            "valor-inventario": formatoPesos(
                productos.reduce(function (total, producto) {
                    return total +
                        (Number(producto.cantidad) || 0) *
                        (Number(producto.precio) || 0);
                }, 0)
            )
        };

        Object.keys(valores).forEach(function (id) {
            const elemento = document.getElementById(id);
            if (elemento) {
                elemento.textContent = valores[id];
            }
        });
    }

    // ==========================================
    // MÓDULO DE PRODUCTOS
    // ==========================================

    const formularioProducto = document.getElementById("form-producto");
    const tablaProductos = document.getElementById("lista-productos");
    const botonNuevoProducto = document.getElementById("btn-nuevo-producto");
    const botonCancelarProducto = document.getElementById("btn-cancelar-producto");
if (botonNuevoProducto) {
    botonNuevoProducto.addEventListener("click", function () {
        limpiarFormularioProducto();
        mostrarFormularioProducto(true);
        mostrarMensaje("mensaje-productos", "", "");
    });
}
    let productoEditando = null;

    function limpiarFormularioProducto() {
        if (formularioProducto) {
            formularioProducto.reset();
        }

        productoEditando = null;

        const botonGuardar = formularioProducto
            ? formularioProducto.querySelector('button[type="submit"]')
            : null;

        if (botonGuardar) {
            botonGuardar.textContent = "Guardar producto";
        }

        const idEdicion = document.getElementById("id-producto-edicion");
        if (idEdicion) {
            idEdicion.value = "";
        }
    }

    function mostrarFormularioProducto(mostrar) {
        if (!formularioProducto) return;

        formularioProducto.hidden = !mostrar;

        if (mostrar) {
            const campo = document.getElementById("nombre-producto");
            if (campo) campo.focus();
        }
    }

    function renderizarProductos() {
        const productos = obtenerProductos();

        if (tablaProductos) {
            if (productos.length === 0) {
                tablaProductos.innerHTML =
                    '<tr><td colspan="6">Todavía no hay productos registrados.</td></tr>';
            } else {
                tablaProductos.innerHTML = productos.map(function (producto) {
                    return `
                        <tr>
                            <td>${escaparHTML(producto.nombre)}</td>
                            <td>${escaparHTML(producto.categoria || "Otros lácteos")}</td>
                            <td>${Number(producto.cantidad) || 0}</td>
                            <td>${formatoPesos(producto.precio)}</td>
                            <td>${escaparHTML(producto.descripcion || "—")}</td>
                            <td>
                                <button type="button" class="boton boton-secundario"
                                    data-editar-producto="${escaparHTML(producto.id)}">
                                    Editar
                                </button>
                                <button type="button" class="boton boton-peligro"
                                    data-eliminar-producto="${escaparHTML(producto.id)}">
                                    Eliminar
                                </button>
                            </td>
                        </tr>
                    `;
                }).join("");
            }
        }

        actualizarResumen();
        renderizarInventario();
        actualizarSelectProductosVenta();
        actualizarTarjetasCatalogo();
    }

    
    if (botonCancelarProducto) {
        botonCancelarProducto.addEventListener("click", function () {
            limpiarFormularioProducto();
            mostrarFormularioProducto(false);
            mostrarMensaje("mensaje-productos", "", "");
        });
    }

function actualizarTarjetasCatalogo() {
    const productos = obtenerProductos();

    function normalizarNombreCatalogo(nombre) {
        return normalizar(nombre)
            .normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "")
            .replace(/\s+/g, " ");
    }

    document.querySelectorAll(".queso-card").forEach(function (tarjeta) {
        const titulo = tarjeta.querySelector("h3");
        const precioElemento = tarjeta.querySelector(".precio-queso");
        const informacion = tarjeta.querySelector(".queso-info");

        if (!titulo || !informacion) return;

        const nombre = normalizarNombreCatalogo(titulo.textContent);

        const producto = productos.find(function (item) {
            return normalizarNombreCatalogo(item.nombre) === nombre;
        });

        if (precioElemento) {
            const precioBase = Number(precioElemento.dataset.precioBase);
            const precio = producto ? Number(producto.precio) : precioBase;
            precioElemento.textContent = Number.isFinite(precio) && precio >= 0
                ? "Precio: " + formatoPesos(precio) + " COP"
                : "Precio por consultar";
        }

        // Crear los controles de compra una sola vez.
        if (!informacion.querySelector(".acciones-compra")) {
            const controles = document.createElement("div");
            controles.className = "acciones-compra";

            controles.innerHTML = `
                <div class="selector-cantidad">
                    <button type="button"
                        class="cantidad-menos"
                        aria-label="Restar una unidad">−</button>

                    <input type="number"
                        class="cantidad-elegida"
                        value="1"
                        min="1"
                        step="1"
                        aria-label="Cantidad que desea comprar">

                    <button type="button"
                        class="cantidad-mas"
                        aria-label="Agregar una unidad">+</button>
                </div>

                <button type="button" class="boton-comprar">
                    Comprar
                </button>

                <button type="button" class="boton-detalles">
                    Ver detalles
                </button>

                <p class="estado-compra" aria-live="polite"></p>
            `;

            informacion.appendChild(controles);
        }

        const cantidadInput = informacion.querySelector(".cantidad-elegida");
        const botonMenos = informacion.querySelector(".cantidad-menos");
        const botonMas = informacion.querySelector(".cantidad-mas");
        const botonComprar = informacion.querySelector(".boton-comprar");
        const botonDetalles = informacion.querySelector(".boton-detalles");
        const estado = informacion.querySelector(".estado-compra");

        // Mostrar las unidades disponibles si el producto está registrado.
        if (producto) {
            const unidades = Number(producto.cantidad) || 0;
            estado.textContent = "Disponibles: " + unidades;

            botonComprar.disabled = unidades <= 0;
            botonComprar.textContent = unidades <= 0
                ? "Agotado"
                : "Comprar";
        } else {
            estado.textContent = "Producto pendiente de registrar";
            botonComprar.disabled = false;
            botonComprar.textContent = "Comprar";
        }

        // Evitar agregar eventos repetidos al actualizar el catálogo.
        if (tarjeta.dataset.compraConfigurada === "true") return;

        tarjeta.dataset.compraConfigurada = "true";

        botonMenos.addEventListener("click", function () {
            const cantidad = Math.max(
                1,
                Math.floor(Number(cantidadInput.value) || 1) - 1
            );

            cantidadInput.value = cantidad;
        });

        botonMas.addEventListener("click", function () {
            const cantidad = Math.max(
                1,
                Math.floor(Number(cantidadInput.value) || 1)
            );

            cantidadInput.value = cantidad + 1;
        });

        cantidadInput.addEventListener("change", function () {
            let cantidad = Number(cantidadInput.value);

            if (!Number.isInteger(cantidad) || cantidad < 1) {
                cantidad = 1;
            }

            cantidadInput.value = cantidad;
        });

        // Consultar los detalles del queso.
        botonDetalles.addEventListener("click", function () {
            const productoActual = obtenerProductos().find(function (item) {
                return normalizarNombreCatalogo(item.nombre) === normalizarNombreCatalogo(nombre);
            });

            if (!productoActual) {
                alert(
                    "Producto: " + nombre +
                    "\n\nPara consultar todos los detalles, registra primero " +
                    "este queso en el módulo Productos."
                );
                return;
            }

            alert(
                "DETALLES DEL PRODUCTO\n\n" +
                "Nombre: " + productoActual.nombre + "\n" +
                "Categoría: " + (productoActual.categoria || "Otros lácteos") + "\n" +
                "Precio: " + formatoPesos(productoActual.precio) + "\n" +
                "Unidades disponibles: " + (Number(productoActual.cantidad) || 0) + "\n" +
                "Descripción: " + (productoActual.descripcion || "Sin descripción")
            );
        });

        // Registrar la compra y descontar las unidades del inventario.
        botonComprar.addEventListener("click", function () {
            const productosActuales = obtenerProductos();

            const indice = productosActuales.findIndex(function (item) {
                return normalizarNombreCatalogo(item.nombre) === normalizarNombreCatalogo(nombre);
            });

            if (indice === -1) {
                alert(
                    "El queso " + nombre +
                    " todavía no está registrado.\n\n" +
                    "Ve al módulo Productos y registra su precio y cantidad " +
                    "antes de realizar la compra."
                );
                return;
            }

            const productoActual = productosActuales[indice];
            const cantidad = Number(cantidadInput.value);
            const disponibles = Number(productoActual.cantidad) || 0;
            const precio = Number(productoActual.precio) || 0;

            if (!Number.isInteger(cantidad) || cantidad < 1) {
                alert("Selecciona una cantidad válida.");
                cantidadInput.value = 1;
                return;
            }

            if (precio <= 0) {
                alert("Este producto no tiene un precio válido. Actualízalo en Productos.");
                return;
            }

            if (cantidad > disponibles) {
                alert(
                    "No hay suficientes unidades de " + nombre + ".\n" +
                    "Disponibles: " + disponibles
                );
                return;
            }

            const total = precio * cantidad;

            const confirmar = confirm(
                "CONFIRMAR COMPRA\n\n" +
                "Producto: " + productoActual.nombre + "\n" +
                "Cantidad: " + cantidad + "\n" +
                "Precio por unidad: " + formatoPesos(precio) + "\n" +
                "Total: " + formatoPesos(total) + "\n\n" +
                "¿Deseas registrar esta venta?"
            );

            if (!confirmar) return;

            // Descontar del inventario.
            productosActuales[indice].cantidad = disponibles - cantidad;

            // Preparar el registro de la venta.
            const ventasActuales = obtenerVentas();

            ventasActuales.push({
                id: crearId(),
                cliente: "Cliente general",
                fecha: fechaHoy(),
                productoId: productoActual.id,
                producto: productoActual.nombre,
                cantidad: cantidad,
                precio: precio,
                total: total,
                creada: new Date().toISOString()
            });

            // Guardar inventario y venta.
            if (!guardarProductos(productosActuales)) return;

            if (!guardarVentas(ventasActuales)) {
                alert(
                    "No se pudo guardar la venta. " +
                    "Revisa el almacenamiento del navegador."
                );
                return;
            }

            alert(
                "¡Compra registrada correctamente!\n\n" +
                "Producto: " + productoActual.nombre + "\n" +
                "Cantidad: " + cantidad + "\n" +
                "Total: " + formatoPesos(total) + "\n\n" +
                "El inventario se ha actualizado."
            );

            cantidadInput.value = 1;

            // Actualizar el catálogo, inventario, ventas y resúmenes.
            renderizarProductos();
            renderizarVentas();
            actualizarResumen();
        });
    });
}

    if (formularioProducto) {
        formularioProducto.addEventListener("submit", function (evento) {
            evento.preventDefault();

            const nombre = obtenerValor("nombre-producto");
            const categoria = obtenerValor("categoria-producto") || "Otros lácteos";
            const cantidad = Number(obtenerValor("cantidad-producto"));
            const precio = Number(obtenerValor("precio-producto"));
            const descripcion = obtenerValor("descripcion-producto");

            if (!nombre) {
                mostrarMensaje("mensaje-productos", "Escribe el nombre del producto.", "error");
                return;
            }

            if (!Number.isFinite(cantidad) || cantidad < 0 ||
                !Number.isInteger(cantidad)) {
                mostrarMensaje(
                    "mensaje-productos",
                    "La cantidad debe ser un número entero igual o mayor que cero.",
                    "error"
                );
                return;
            }

            if (!Number.isFinite(precio) || precio < 0) {
                mostrarMensaje(
                    "mensaje-productos",
                    "El precio debe ser igual o mayor que cero.",
                    "error"
                );
                return;
            }

            const productos = obtenerProductos();

            const repetido = productos.some(function (producto) {
                return normalizar(producto.nombre) === normalizar(nombre) &&
                    producto.id !== productoEditando;
            });

            if (repetido) {
                mostrarMensaje(
                    "mensaje-productos",
                    "Ya existe un producto con ese nombre.",
                    "error"
                );
                return;
            }

            if (productoEditando) {
                const indice = productos.findIndex(function (producto) {
                    return producto.id === productoEditando;
                });

                if (indice !== -1) {
                    productos[indice] = {
                        ...productos[indice],
                        nombre,
                        categoria,
                        cantidad,
                        precio,
                        descripcion
                    };
                }
            } else {
                productos.push({
                    id: crearId(),
                    nombre,
                    categoria,
                    cantidad,
                    precio,
                    descripcion,
                    creado: new Date().toISOString()
                });
            }

            if (!guardarProductos(productos)) return;

            limpiarFormularioProducto();
            mostrarFormularioProducto(false);
            mostrarMensaje(
                "mensaje-productos",
                "El producto se guardó correctamente.",
                "exito"
            );

            renderizarProductos();
        });
    }

    if (tablaProductos) {
        tablaProductos.addEventListener("click", function (evento) {
            const botonEditar = evento.target.closest("[data-editar-producto]");
            const botonEliminar = evento.target.closest("[data-eliminar-producto]");

            if (botonEditar) {
                const id = botonEditar.dataset.editarProducto;
                const producto = obtenerProductos().find(function (item) {
                    return item.id === id;
                });

                if (!producto) return;

                productoEditando = id;

                const campos = {
                    "nombre-producto": producto.nombre,
                    "categoria-producto": producto.categoria || "Otros lácteos",
                    "cantidad-producto": producto.cantidad,
                    "precio-producto": producto.precio,
                    "descripcion-producto": producto.descripcion || ""
                };

                Object.keys(campos).forEach(function (campoId) {
                    const campo = document.getElementById(campoId);
                    if (campo) campo.value = campos[campoId];
                });

                const botonGuardar = formularioProducto
                    ? formularioProducto.querySelector('button[type="submit"]')
                    : null;

                if (botonGuardar) {
                    botonGuardar.textContent = "Guardar cambios";
                }

                mostrarFormularioProducto(true);
                mostrarMensaje("mensaje-productos", "", "");
            }

            if (botonEliminar) {
                const id = botonEliminar.dataset.eliminarProducto;
                const producto = obtenerProductos().find(function (item) {
                    return item.id === id;
                });

                if (!producto) return;

                const confirmar = confirm(
                    '¿Deseas eliminar el producto "' + producto.nombre + '"?'
                );

                if (!confirmar) return;

                const productos = obtenerProductos().filter(function (item) {
                    return item.id !== id;
                });

                if (guardarProductos(productos)) {
                    mostrarMensaje(
                        "mensaje-productos",
                        "Producto eliminado correctamente.",
                        "exito"
                    );
                    renderizarProductos();
                }
            }
        });
    }

    // ==========================================
    // MÓDULO DE INVENTARIO
    // ==========================================

    function renderizarInventario() {
        const tabla = document.getElementById("lista-inventario");
        if (!tabla) return;

        const productos = obtenerProductos();

        if (productos.length === 0) {
            tabla.innerHTML =
                '<tr><td colspan="5">No hay productos en el inventario.</td></tr>';
            return;
        }

        tabla.innerHTML = productos.map(function (producto) {
            const cantidad = Number(producto.cantidad) || 0;
            let estado = "Disponible";

            if (cantidad === 0) {
                estado = "Agotado";
            } else if (cantidad <= 5) {
                estado = "Pocas unidades";
            }

            return `
                <tr>
                    <td>${escaparHTML(producto.nombre)}</td>
                    <td>${escaparHTML(producto.categoria || "Otros lácteos")}</td>
                    <td>${cantidad}</td>
                    <td>${formatoPesos(producto.precio)}</td>
                    <td>${estado}</td>
                </tr>
            `;
        }).join("");
    }

    // ==========================================
    // MÓDULO DE VENTAS
    // ==========================================

    const formularioVenta = document.getElementById("form-venta");
    const selectProductoVenta = document.getElementById("producto-venta");
    const campoCantidadVenta = document.getElementById("cantidad-venta");
    const campoPrecioVenta = document.getElementById("precio-venta");
    const campoTotalVenta = document.getElementById("total-venta");
    const tablaVentas = document.getElementById("lista-ventas");
    const TIPOS_PRODUCTO_VENTA = [
        { valor: "tipo:queso", nombre: "queso" },
        { valor: "tipo:suero", nombre: "suero" },
        { valor: "tipo:mantequilla", nombre: "mantequilla" },
        { valor: "tipo:yogur", nombre: "yogur" }
    ];

    function obtenerCoincidenciasTipo(productos, tipo) {
        return productos.filter(function (producto) {
            const nombre = normalizar(producto.nombre)
                .normalize("NFD")
                .replace(/[\u0300-\u036f]/g, "");
            const categoria = normalizar(producto.categoria)
                .normalize("NFD")
                .replace(/[\u0300-\u036f]/g, "");

            if (tipo === "queso") {
                return categoria === "quesos" || nombre.includes("queso");
            }

            if (tipo === "yogur") {
                return nombre.includes("yogur") || nombre.includes("yogurt");
            }

            return nombre.includes(tipo);
        });
    }

    function buscarProductoVenta(productos, valor) {
        const productoRegistrado = productos.find(function (producto) {
            return producto.id === valor;
        });

        if (productoRegistrado || !valor.startsWith("tipo:")) {
            return {
                producto: productoRegistrado || null,
                cantidadCoincidencias: productoRegistrado ? 1 : 0
            };
        }

        const tipo = valor.slice("tipo:".length);
        const coincidencias = obtenerCoincidenciasTipo(productos, tipo);

        return {
            producto: coincidencias.length === 1 ? coincidencias[0] : null,
            cantidadCoincidencias: coincidencias.length
        };
    }

    function actualizarSelectProductosVenta() {
        if (!selectProductoVenta) return;

        const valorAnterior = selectProductoVenta.value;
        const productos = obtenerProductos();

        selectProductoVenta.innerHTML = [
            '<option value="">Selecciona un producto</option>',
            TIPOS_PRODUCTO_VENTA.map(function (tipo) {
                return '<option value="' + tipo.valor + '">' +
                    tipo.nombre.charAt(0).toUpperCase() + tipo.nombre.slice(1) +
                    "</option>";
            }).join("")
        ].join("");

        if (productos.length > 0) {
            const grupoProductos = document.createElement("optgroup");
            grupoProductos.label = "Productos registrados";

            productos.forEach(function (producto) {
                const opcion = document.createElement("option");
                opcion.value = producto.id;
                opcion.textContent =
                    producto.nombre + " — " + formatoPesos(producto.precio) +
                    " (disponibles: " + (Number(producto.cantidad) || 0) + ")";
                grupoProductos.appendChild(opcion);
            });

            selectProductoVenta.appendChild(grupoProductos);
        }

        if (
            TIPOS_PRODUCTO_VENTA.some(function (tipo) {
                return tipo.valor === valorAnterior;
            }) ||
            productos.some(function (producto) {
                return producto.id === valorAnterior;
            })
        ) {
            selectProductoVenta.value = valorAnterior;
        }

        calcularTotalVenta();
    }

    function calcularTotalVenta() {
        const productos = obtenerProductos();
        const productoId = selectProductoVenta ? selectProductoVenta.value : "";
        const resultadoProducto = buscarProductoVenta(productos, productoId);
        const producto = resultadoProducto.producto;

        const cantidad = Number(campoCantidadVenta ? campoCantidadVenta.value : 0);
        const precio = producto ? Number(producto.precio) || 0 : 0;
        const total = producto && cantidad > 0 ? precio * cantidad : 0;

        if (campoPrecioVenta) {
            campoPrecioVenta.value = producto ? precio : "";
        }

        if (campoTotalVenta) {
            campoTotalVenta.value = producto ? total : "";
        }

        const textoPrecio = document.getElementById("precio-venta-texto");
        if (textoPrecio) {
            textoPrecio.textContent = formatoPesos(precio);
        }

        const textoTotal = document.getElementById("total-venta-texto");
        if (textoTotal) {
            textoTotal.textContent = formatoPesos(total);
        }

        return {
            producto,
            cantidad,
            precio,
            total,
            cantidadCoincidencias: resultadoProducto.cantidadCoincidencias,
            productoSeleccionado: productoId
        };
    }

    if (selectProductoVenta) {
        selectProductoVenta.addEventListener("change", calcularTotalVenta);
    }

    if (campoCantidadVenta) {
        campoCantidadVenta.addEventListener("input", calcularTotalVenta);
    }

    if (formularioVenta) {
        formularioVenta.addEventListener("submit", function (evento) {
            evento.preventDefault();

            const cliente = obtenerValor("cliente-venta") || "Cliente general";
            const fecha = obtenerValor("fecha-venta") || fechaHoy();
            const calculo = calcularTotalVenta();

            if (!calculo.producto) {
                let mensaje =
                    "Registra este producto con precio y existencias en Productos antes de venderlo.";

                if (calculo.cantidadCoincidencias > 1) {
                    mensaje =
                        "Hay varios productos de ese tipo. Selecciona el producto específico en Productos registrados.";
                } else if (!calculo.productoSeleccionado.startsWith("tipo:")) {
                    mensaje = "Selecciona un producto antes de registrar la venta.";
                }

                mostrarMensaje(
                    "mensaje-venta",
                    mensaje,
                    "error"
                );
                return;
            }

            if (!Number.isInteger(calculo.cantidad) || calculo.cantidad < 1) {
                mostrarMensaje(
                    "mensaje-venta",
                    "La cantidad debe ser un número entero mayor que cero.",
                    "error"
                );
                return;
            }

            if (calculo.cantidad > Number(calculo.producto.cantidad)) {
                mostrarMensaje(
                    "mensaje-venta",
                    "No hay suficientes unidades. Disponibles: " +
                    calculo.producto.cantidad + ".",
                    "error"
                );
                return;
            }

            const productos = obtenerProductos();
            const indiceProducto = productos.findIndex(function (item) {
                return item.id === calculo.producto.id;
            });

            if (indiceProducto === -1) {
                mostrarMensaje(
                    "mensaje-venta",
                    "No se encontró el producto seleccionado.",
                    "error"
                );
                return;
            }

            productos[indiceProducto].cantidad =
                Number(productos[indiceProducto].cantidad) - calculo.cantidad;

            const ventas = obtenerVentas();

            ventas.push({
                id: crearId(),
                cliente,
                fecha,
                productoId: calculo.producto.id,
                producto: calculo.producto.nombre,
                cantidad: calculo.cantidad,
                precio: calculo.precio,
                total: calculo.total,
                creada: new Date().toISOString()
            });

            // Guardar ambos conjuntos de datos. Si falla el guardado
            // del inventario, no se registra la venta.
            if (!guardarProductos(productos)) return;

            if (!guardarVentas(ventas)) {
                mostrarMensaje(
                    "mensaje-venta",
                    "No se pudo guardar la venta. Verifica el almacenamiento.",
                    "error"
                );
                return;
            }

            formularioVenta.reset();

            const campoFecha = document.getElementById("fecha-venta");
            if (campoFecha) campoFecha.value = fechaHoy();

            if (campoCantidadVenta) campoCantidadVenta.value = "1";

            actualizarSelectProductosVenta();
            renderizarProductos();
            renderizarVentas();

            mostrarMensaje(
                "mensaje-venta",
                "Venta registrada. El inventario se ha actualizado.",
                "exito"
            );
        });
    }

    function renderizarVentas() {
        if (!tablaVentas) return;

        const ventas = obtenerVentas().slice().reverse();

        if (ventas.length === 0) {
            tablaVentas.innerHTML =
                '<tr><td colspan="5">Todavía no hay ventas registradas.</td></tr>';
            return;
        }

        tablaVentas.innerHTML = ventas.map(function (venta) {
            return `
                <tr>
                    <td>${formatoFecha(venta.fecha)}</td>
                    <td>${escaparHTML(venta.cliente || "Cliente general")}</td>
                    <td>${escaparHTML(venta.producto)}</td>
                    <td>${Number(venta.cantidad) || 0}</td>
                    <td>${formatoPesos(venta.total)}</td>
                </tr>
            `;
        }).join("");

        actualizarResumen();
    }

    const campoFechaVenta = document.getElementById("fecha-venta");
    if (campoFechaVenta && !campoFechaVenta.value) {
        campoFechaVenta.value = fechaHoy();
    }

    // ==========================================
    // MÓDULO DE CONTACTOS
    // ==========================================

    const formularioContacto = document.getElementById("form-contacto");
    const tablaContactos = document.getElementById("lista-contactos");
    const busquedaContacto = document.getElementById("buscar-contacto");
    const filtroContacto = document.getElementById("filtro-tipo-contacto");
    const tituloFormularioContacto = document.getElementById("titulo-formulario-contacto");

    let contactoEditando = null;

    function mostrarMensajeContacto(mensaje, tipo) {
       const elemento = document.getElementById("mensaje-contactos");
        if (!elemento) return;

        elemento.textContent = mensaje;
        elemento.className = "contactos-mensaje";

        if (tipo) {
            elemento.classList.add("visible", tipo);
        }
    }

    function limpiarFormularioContacto() {
        if (formularioContacto) {
            formularioContacto.reset();
        }

        contactoEditando = null;

        if (tituloFormularioContacto) {
            tituloFormularioContacto.textContent = "Registrar contacto";
        }

        const botonGuardar = document.getElementById("boton-guardar-contacto");

        if (botonGuardar) {
            botonGuardar.textContent = "Guardar contacto";
        }

        mostrarMensajeContacto("", "");
    }

    function renderizarContactos() {
        if (!tablaContactos) {
            actualizarResumen();
            return;
        }

        const textoBusqueda = normalizar(
            busquedaContacto ? busquedaContacto.value : ""
        );

        const tipoFiltro = normalizar(
            filtroContacto ? filtroContacto.value : ""
        );

        const todosLosContactos = obtenerContactos();

        const contactos = todosLosContactos.filter(function (contacto) {
            const coincideTexto = [
                contacto.nombre,
                contacto.telefono,
                contacto.correo,
                contacto.tipo,
                contacto.direccion,
                contacto.observaciones
            ].some(function (valor) {
                return normalizar(valor).includes(textoBusqueda);
            });

            const coincideTipo = !tipoFiltro ||
                normalizar(contacto.tipo) === tipoFiltro;

            return coincideTexto && coincideTipo;
        });

        if (contactos.length === 0) {
            tablaContactos.innerHTML = `
                <tr>
                    <td colspan="6" style="text-align:center; padding:24px;">
                        ${todosLosContactos.length === 0
                            ? "Todavía no hay contactos registrados."
                            : "No se encontraron contactos con esos criterios."}
                    </td>
                </tr>
            `;
        } else {
            tablaContactos.innerHTML = contactos.map(function (contacto) {
                return `
                    <tr>
                        <td>${escaparHTML(contacto.tipo)}</td>
                        <td>${escaparHTML(contacto.nombre)}</td>
                        <td>${escaparHTML(contacto.telefono || "—")}</td>
                        <td>${escaparHTML(contacto.correo || "—")}</td>
                        <td>${escaparHTML(contacto.direccion || "—")}</td>
                        <td>
                            <button type="button"
                                data-editar-contacto="${escaparHTML(contacto.id)}">
                                Editar
                            </button>
                            <button type="button"
                                data-eliminar-contacto="${escaparHTML(contacto.id)}">
                                Eliminar
                            </button>
                        </td>
                    </tr>
                `;
            }).join("");
        }

        actualizarResumen();
    }

    if (formularioContacto) {
        formularioContacto.addEventListener("submit", function (evento) {
            evento.preventDefault();

            const tipo = obtenerValor("tipo-contacto");
            const nombre = obtenerValor("nombre-contacto");
            const telefono = obtenerValor("telefono-contacto");
            const correo = obtenerValor("correo-contacto");
            const direccion = obtenerValor("direccion-contacto");
            const observaciones = obtenerValor("observaciones-contacto");

            if (tipo !== "Cliente" && tipo !== "Proveedor") {
                mostrarMensajeContacto(
                    "Selecciona si el contacto es cliente o proveedor.",
                    "error"
                );
                return;
            }

            if (!nombre) {
                mostrarMensajeContacto(
                    "Escribe el nombre del cliente o proveedor.",
                    "error"
                );
                return;
            }

            if (!telefono) {
                mostrarMensajeContacto(
                    "Escribe el teléfono del contacto.",
                    "error"
                );
                return;
            }

            const contactos = obtenerContactos();

            if (contactoEditando) {
                const indice = contactos.findIndex(function (contacto) {
                    return contacto.id === contactoEditando;
                });

                if (indice === -1) {
                    mostrarMensajeContacto(
                        "No se encontró el contacto que deseas editar.",
                        "error"
                    );
                    return;
                }

                contactos[indice] = {
                    ...contactos[indice],
                    tipo: tipo,
                    nombre: nombre,
                    telefono: telefono,
                    correo: correo,
                    direccion: direccion,
                    observaciones: observaciones
                };
            } else {
                contactos.push({
                    id: crearId(),
                    tipo: tipo,
                    nombre: nombre,
                    telefono: telefono,
                    correo: correo,
                    direccion: direccion,
                    observaciones: observaciones,
                    creado: new Date().toISOString()
                });
            }

            if (!guardarContactos(contactos)) {
                mostrarMensajeContacto(
                    "No se pudo guardar el contacto. Revisa el almacenamiento del navegador.",
                    "error"
                );
                return;
            }

            limpiarFormularioContacto();
            renderizarContactos();

            mostrarMensajeContacto(
                "¡Contacto guardado correctamente!",
                "exito"
            );
        });

        formularioContacto.addEventListener("reset", function () {
            contactoEditando = null;

            if (tituloFormularioContacto) {
                tituloFormularioContacto.textContent = "Registrar contacto";
            }

            const botonGuardar = document.getElementById("boton-guardar-contacto");

            if (botonGuardar) {
                botonGuardar.textContent = "Guardar contacto";
            }

            mostrarMensajeContacto("", "");
        });
    }

    if (tablaContactos) {
        tablaContactos.addEventListener("click", function (evento) {
            const boton = evento.target.closest("button");

            if (!boton) return;

            const idEditar = boton.dataset.editarContacto;
            const idEliminar = boton.dataset.eliminarContacto;

            if (idEditar) {
                const contacto = obtenerContactos().find(function (item) {
                    return item.id === idEditar;
                });

                if (!contacto) {
                    mostrarMensajeContacto(
                        "No se encontró el contacto seleccionado.",
                        "error"
                    );
                    return;
                }

                contactoEditando = contacto.id;

                const campos = {
                    "tipo-contacto": contacto.tipo,
                    "nombre-contacto": contacto.nombre,
                    "telefono-contacto": contacto.telefono || "",
                    "correo-contacto": contacto.correo || "",
                    "direccion-contacto": contacto.direccion || "",
                    "observaciones-contacto": contacto.observaciones || ""
                };

                Object.keys(campos).forEach(function (campoId) {
                    const campo = document.getElementById(campoId);

                    if (campo) {
                        campo.value = campos[campoId];
                    }
                });

                if (tituloFormularioContacto) {
                    tituloFormularioContacto.textContent = "Editar contacto";
                }

                const botonGuardar = document.getElementById("boton-guardar-contacto");

                if (botonGuardar) {
                    botonGuardar.textContent = "Guardar cambios";
                }

                mostrarMensajeContacto(
                    "Estás editando un contacto. Guarda los cambios al terminar.",
                    "exito"
                );

                const campoNombre = document.getElementById("nombre-contacto");

                if (campoNombre) {
                    campoNombre.focus();
                }
            }

            if (idEliminar) {
                const contacto = obtenerContactos().find(function (item) {
                    return item.id === idEliminar;
                });

                if (!contacto) return;

                if (!confirm(
                    '¿Deseas eliminar el contacto "' + contacto.nombre + '"?'
                )) {
                    return;
                }

                const contactosActualizados = obtenerContactos().filter(
                    function (item) {
                        return item.id !== idEliminar;
                    }
                );

                if (!guardarContactos(contactosActualizados)) {
                    mostrarMensajeContacto(
                        "No se pudo eliminar el contacto.",
                        "error"
                    );
                    return;
                }

                renderizarContactos();

                mostrarMensajeContacto(
                    "Contacto eliminado correctamente.",
                    "exito"
                );
            }
        });
    }

    if (busquedaContacto) {
        busquedaContacto.addEventListener("input", renderizarContactos);
    }

    if (filtroContacto) {
        filtroContacto.addEventListener("change", renderizarContactos);
    }

    
    // ==========================================
    // REGISTRO DE USUARIOS
    // ==========================================

    const formularioRegistro = document.getElementById("form-registro");

    if (formularioRegistro) {
        formularioRegistro.addEventListener("submit", function (evento) {
            evento.preventDefault();

            const nombre = obtenerValor("nombre-registro");
            const correo = normalizar(obtenerValor("correo-registro"));
            const clave = obtenerValor("clave-registro");

            if (!nombre || !correo || clave.length < 4) {
                alert("Completa los campos correctamente. La contraseña debe tener al menos 4 caracteres.");
                return;
            }

            const usuarios = leerDatos(CLAVES.usuarios);

            const existe = usuarios.some(function (usuario) {
                return normalizar(usuario.correo) === correo;
            });

            if (existe) {
                alert("Ya existe una cuenta con ese correo. Puedes iniciar sesión.");
                return;
            }

            usuarios.push({
                id: crearId(),
                nombre,
                correo,
                clave,
                creado: new Date().toISOString()
            });

            if (!guardarDatos(CLAVES.usuarios, usuarios)) return;

            alert("Usuario registrado correctamente. Ahora puedes iniciar sesión.");
            window.location.href = "login.html";
        });
    }

    // ==========================================
    // INICIO DE SESIÓN
    // ==========================================

    const formularioLogin = document.getElementById("form-login");

    if (formularioLogin) {
        formularioLogin.addEventListener("submit", function (evento) {
            evento.preventDefault();

            const correo = normalizar(obtenerValor("correo-login"));
            const clave = obtenerValor("clave-login");
            const usuarios = leerDatos(CLAVES.usuarios);

            const usuario = usuarios.find(function (item) {
                return normalizar(item.correo) === correo &&
                    item.clave === clave;
            });

            if (!usuario) {
                mostrarMensaje(
                    "mensaje-login",
                    "El correo o la contraseña son incorrectos. Revisa los datos o crea una cuenta.",
                    "error"
                );
                return;
            }

            if (!guardarDatos(CLAVES.usuarioActual, [ {
                id: usuario.id,
                nombre: usuario.nombre,
                correo: usuario.correo
            } ])) {
                return;
            }

            window.location.href = "index.html";
        });
    }

    // ==========================================
    // CERRAR SESIÓN, SI EXISTE EL BOTÓN
    // ==========================================

    document.querySelectorAll("[data-cerrar-sesion]").forEach(function (boton) {
        boton.addEventListener("click", function () {
            if (!confirm("¿Deseas cerrar la sesión?")) return;

            localStorage.removeItem(CLAVES.usuarioActual);
            window.location.href = "login.html";
        });
    });

    // Mostrar el nombre del usuario si la página tiene ese elemento.
    const elementoUsuario = document.getElementById("nombre-usuario");
    if (elementoUsuario) {
        const sesion = leerDatos(CLAVES.usuarioActual);
        elementoUsuario.textContent = sesion[0] ? sesion[0].nombre : "Usuario";
    }

    
    // ==========================================
    // MÓDULO DE PRODUCCIÓN
    // ==========================================

    const formularioProduccion = document.getElementById("form-produccion");
    const selectorProductoProduccion = document.getElementById("producto-produccion");
    const mensajeProduccion = document.getElementById("mensaje-produccion");
    const tablaProducciones = document.getElementById("tabla-producciones");

    function obtenerProducciones() {
        return leerDatos("quesera_producciones");
    }

    function cargarProductosProduccion() {
        if (!selectorProductoProduccion) return;

        const valorAnterior = selectorProductoProduccion.value;
        const productos = obtenerProductos();

        selectorProductoProduccion.innerHTML =
            '<option value="">Selecciona un producto</option>';

        productos.forEach(function (producto) {
            const opcion = document.createElement("option");
            opcion.value = producto.nombre;
            opcion.textContent = producto.nombre;
            selectorProductoProduccion.appendChild(opcion);
        });

        if (productos.some(function (producto) {
            return producto.nombre === valorAnterior;
        })) {
            selectorProductoProduccion.value = valorAnterior;
        }
    }

    // Mostrar las producciones guardadas en la tabla.
    function renderizarProducciones() {
        if (!tablaProducciones) return;

        const producciones = obtenerProducciones().slice().reverse();

        if (producciones.length === 0) {
            tablaProducciones.innerHTML =
                '<tr><td colspan="8">Todavía no hay producciones registradas.</td></tr>';
            return;
        }

        tablaProducciones.innerHTML = producciones.map(function (produccion) {
            return `
                <tr>
                    <td>${escaparHTML(formatoFecha(produccion.fecha))}</td>
                    <td>${escaparHTML(produccion.producto || "—")}</td>
                    <td>${escaparHTML(produccion.responsable || "—")}</td>
                    <td>${escaparHTML(produccion.etapa || "—")}</td>
                    <td>${Number(produccion.cantidadPlanificada) || 0}</td>
                    <td>${Number(produccion.cantidadObtenida) || 0}</td>
                    <td>${escaparHTML(produccion.estado || "—")}</td>
                    <td>${escaparHTML(produccion.observaciones || "—")}</td>
                </tr>
            `;
        }).join("");
    }

    if (formularioProduccion) {
        cargarProductosProduccion();

        const fechaProduccion = document.getElementById("fecha-produccion");

        if (fechaProduccion && !fechaProduccion.value) {
            fechaProduccion.value = fechaHoy();
        }

        formularioProduccion.addEventListener("submit", function (evento) {
            evento.preventDefault();

            const producto = obtenerValor("producto-produccion");
            const fecha = obtenerValor("fecha-produccion");
            const responsable = obtenerValor("responsable-produccion");
            const etapa = obtenerValor("etapa-produccion");
            const planificada = Number(obtenerValor("cantidad-planificada"));
            const obtenida = Number(obtenerValor("cantidad-obtenida"));
            const estado = obtenerValor("estado-produccion");
            const observaciones = obtenerValor("observaciones-produccion");

            if (!producto || !fecha || !responsable || !etapa || !estado) {
                mostrarMensaje(
                    "mensaje-produccion",
                    "Completa todos los campos obligatorios.",
                    "error"
                );
                return;
            }

            if (!Number.isInteger(planificada) || planificada < 1) {
                mostrarMensaje(
                    "mensaje-produccion",
                    "La cantidad planificada debe ser un número entero mayor que cero.",
                    "error"
                );
                return;
            }

            if (!Number.isInteger(obtenida) || obtenida < 0) {
                mostrarMensaje(
                    "mensaje-produccion",
                    "La cantidad obtenida debe ser un número entero igual o mayor que cero.",
                    "error"
                );
                return;
            }

            const productos = obtenerProductos();

            const productoRegistrado = productos.find(function (item) {
                return normalizar(item.nombre) === normalizar(producto);
            });

            if (!productoRegistrado) {
                mostrarMensaje(
                    "mensaje-produccion",
                    "No se encontró el producto. Actualiza la lista e inténtalo de nuevo.",
                    "error"
                );
                cargarProductosProduccion();
                return;
            }

            const producciones = obtenerProducciones();

            producciones.push({
                id: crearId(),
                producto: producto,
                fecha: fecha,
                responsable: responsable,
                etapa: etapa,
                cantidadPlanificada: planificada,
                cantidadObtenida: obtenida,
                estado: estado,
                observaciones: observaciones,
                creado: new Date().toISOString()
            });

            if (!guardarDatos("quesera_producciones", producciones)) {
                mostrarMensaje(
                    "mensaje-produccion",
                    "No se pudo guardar la producción.",
                    "error"
                );
                return;
            }

            // Actualizar el historial inmediatamente.
            renderizarProducciones();

            mostrarMensaje(
                "mensaje-produccion",
                "¡Producción guardada correctamente!",
                "exito"
            );

            formularioProduccion.reset();

            if (fechaProduccion) {
                fechaProduccion.value = fechaHoy();
            }

            cargarProductosProduccion();
        });
    }

    // Cargar el historial al abrir la página.
    renderizarProducciones();


    // ==========================================
    // INICIALIZACIÓN DE LOS MÓDULOS
    // ==========================================

    renderizarProductos();
    renderizarInventario();
    renderizarVentas();
    renderizarContactos();
    actualizarSelectProductosVenta();
    actualizarTarjetasCatalogo();
    actualizarResumen();
});
