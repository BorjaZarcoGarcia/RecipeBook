Antes de ejecutar el código de imprimir el libro de recetas:
0. Copiar el contenido de "2. Tipología" de nuestro libro de recetas.
1. Eliminar los siguientes archivos en la copia que hagamos del libro de recetas: La carpeta de "0. Plantillas", el PDF del Libro de Recetas creado por última vez y el README.
De este modo, las carpetas que deberían aparecer son:
- 1. Portadas y temporadas
- 2. Comer sano
- 3. Aperitivos, Bebidas..., Setas, Verduras, Hortalizas
- 4. Z. Contraportada
- 5. X. Hoja de relleno.
2. Eliminar documentos bajo directorios que no sean deseados (al inicio borrábamos los de 2.Comer sano porque no eran docx y no estaban terminados

Notas del código:

Detalle: Genera un único PDF a partir de múltiples .docx en carpetas y subcarpetas (máximo 1 subnivel).
Ordena los archivos en orden "natural" tipo Windows (números antes que letras) e ignora subcarpetas llamadas "0. Pendientes" en el subnivel.

1️. Para ejecutar el código, hay que decirle dónde está el conjunto de carpetas, es decir "2. Tipología". Y decirle la ruta absoluta del nombre del libro. La llamada está en: if __name__ == "__main__":
	- Actualmente: "D:\\Libro de recetas de PRUEBA", r"D:\\Libro de recetas de PRUEBA\\Libro_Recetas.pdf" -> Esto es ejecutando desde el disco duro de Proyectos.
	Por lo que, si no se quiere modificar el código, se debe dejar en esa ruta una carpeta con ese nombre donde estén todos los archivos de recetas con el contenido indicado al inicio de este bloc. Sino, hay que modificar el código.
2️. NO BORRAR el docx de relleno "X. Hoja de relleno". NO HACE FALTA BORRAR carpetas de 0. Pendientes,  pero sí todo lo demás que contenga docx.
3. La contraportada, portadas etc (también de las secciones) es OBLIGATORIO que se llamen "0. Portada..."
4. Hay que imprimir siempre las hojas que se vayan rellenando, y esperando para que no queden  hojas en blanco entre medias, sino, esa también habría que imprimirla. Habrá que hacer las incorporaciones bastante a mano y PROCURANDO EVITAR PÁGINAS EN BLANCO, ES DECIR, HACER LAS IMPRESIONES DE CARAS POR LOS DOS LADOS.


 ╔════════════════════════════════════════════╗
 ║         Ejemplo de funcionamiento          ║
 ╚════════════════════════════════════════════╝

## Ejemplo de estructura de carpetas y orden resultante
 Supongamos esta estructura:
 ```
 Recetas\
 │   1. Presentación.docx
 │   2. Introducción.docx
 │
 ├── 1. Aperitivos\
 │     Aperitivo1.docx
 │     Aperitivo2.docx
 │     ├── A. Fritos\
 │     │     Frito1.docx
 │     │     Frito2.docx
 │     └── 0. Pendientes\
 │           Pendiente1.docx
 │
 └── 2. Carnes\
       Carne1.docx
       ├── Cerdo\
       │     Cerdo1.docx
       └── Ternera\
             Ternera1.docx
 ```

 **Orden de procesamiento en el PDF final:**
 1. `Recetas\1. Presentación.docx`
 2. `Recetas\2. Introducción.docx`
 3. `Recetas\1. Aperitivos\Aperitivo1.docx`
 4. `Recetas\1. Aperitivos\Aperitivo2.docx`
 5. `Recetas\1. Aperitivos\A. Fritos\Frito1.docx`
 6. `Recetas\1. Aperitivos\A. Fritos\Frito2.docx`
 *(Se omite `0. Pendientes`)*
 7. `Recetas\2. Carnes\Carne1.docx`
 8. `Recetas\2. Carnes\Cerdo\Cerdo1.docx`
 9. `Recetas\2. Carnes\Ternera\Ternera1.docx`

 De esta forma, primero se añaden todos los `.docx` del raíz, luego cada carpeta principal en orden natural con sus `.docx` 
 y finalmente sus subcarpetas válidas.
