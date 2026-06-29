# Bot iConta: actualizar Cliente y Proveedor

Este proyecto actualiza datos reales dentro de iConta usando Playwright. El bot
abre el navegador, lee el Excel configurado, busca cada persona por nombre o
razon social en el listado de Personas, entra a la ficha editable, marca Cliente
y Proveedor al mismo tiempo, configura retenciones y presiona Guardar.

## Entrada

Usa el Excel actual configurado en `config.yaml`:

```yaml
archivo_excel: "usuarios_identificacion_no_encontrados.xlsx"
hoja_excel: "Hoja1"
columna_busqueda: "NOMBRE"
```

No pide un Excel nuevo. Para buscar acepta, segun exista en el archivo:

- `NOMBRE`
- `RAZON SOCIAL`
- `RAZON SOCIAL` con tilde
- `NOMBRES`
- `APELLIDOS`
- `NOMBRE COMPLETO`
- `CLIENTE`
- `PROVEEDOR`

Si existen `NOMBRES` y `APELLIDOS`, une ambas columnas. Si hay identificacion,
RUC o cedula, la conserva solo como referencia en el reporte.

## Reglas aplicadas en iConta

Para cada persona encontrada por nombre:

- marca Cliente;
- marca Proveedor;
- activa Es Sujeto de Retencion;
- desactiva Aplica Ret. IVA Bienes;
- desactiva Aplica Ret. IVA Servicios;
- activa Aplica Ret. Fuente;
- selecciona Retencion Renta que empiece con `314D`;
- desactiva Registra informacion bancaria;
- crea o actualiza en Datos Adicionales la fila `DATOS ADICIONALES` con valor
  `000` y Activo marcado, sin duplicarla;
- presiona Guardar.

Cliente y Proveedor no son excluyentes. El bot no borra un rol al marcar el
otro.

## No modifica

- identificacion/RUC;
- razon social;
- direccion;
- correo;
- telefono;
- datos personales;
- registros existentes fuera de las banderas, campos tributarios y dato
  adicional indicados.

## Reporte

El archivo `reporte_resultados_identificacion.xlsx` se actualiza despues de
cada registro con:

```text
nombre_original
nombre_limpio_busqueda
identificacion_referencia
estado
detalle
fecha_hora
captura
```

Estados posibles:

- `OK`
- `NO ENCONTRADO POR NOMBRE`
- `MULTIPLES COINCIDENCIAS`
- `ENCONTRADO SIN BOTON EDITAR`
- `ERROR AL ENTRAR A EDITAR`
- `ERROR AL GUARDAR`
- `ERROR GENERAL`

Con `reanudacion: true`, el bot salta solo registros con estado `OK`. Los demas
estados se vuelven a intentar. El bot guarda capturas cuando no encuentra el
nombre, cuando hay multiples coincidencias, cuando no aparece el boton de editar
o cuando falla el guardado.

## Ejecutar

Instala dependencias si hace falta:

```powershell
pip install -r requirements.txt
python -m playwright install
```

Ejecuta:

```powershell
.\ejecutar_bot.cmd
```

O:

```powershell
.\.venv\Scripts\python.exe main.py
```

Como `modo_prueba: false`, el bot pedira escribir `CONTINUAR` antes de hacer
cambios reales en iConta.

## Replicar en otra PC

```powershell
git clone https://github.com/ZharickGarcia2005/boticontt.git
cd boticontt\bot_iconta
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m playwright install msedge
```

Copia el Excel de entrada a esta carpeta antes de ejecutar el bot. Los Excel,
reportes, logs, capturas y el perfil autenticado del navegador no se publican
en GitHub porque contienen datos locales o sensibles. En la primera ejecucion
de la nueva PC, inicia sesion manualmente en iConta cuando Edge se abra.
