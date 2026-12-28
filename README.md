# Proyecto Radón: ¿retiene una mascarilla FFP2 los descendientes del radón?

Medidas de partículas alfa con un detector MiniPIX EDU (Timepix, chip H10-W0314, n.º de serie 3027, silicio de 500 µm), entre el 27 nov y el 21 dic de 2026 (hora local, UTC+1).

## Estructura

| Carpeta | Contenido |
|---|---|
| `resultados/` | Excel de resultados globales y por experimento (IC95 de Poisson, binomial exacto, chi-cuadrado), clasificador de alfas y CSV de la medida del 21 dic |
| `figuras/` | Gráficas generadas y capturas/fotos del montaje |
| `documentos/` | Informes en Word y PDF del detector, y notas de lectura |
| `codigo/` | Scripts de medida y de construcción de los Excel |
| `configuracion_pixet/` | Configuración de Pixet (ini, pmf, dsc) |
| `datos_brutos/medidas_largas/<inicio>/` | Ficheros .clog, .idx, .json y .csv de cada medida larga (AAAAMMDD_HHMMSS) |
| `datos_brutos/polonio/` | Calibración con fuente de Po-210 |
| `datos_brutos/zips/` | Paquetes de lecturas tal como se entregaron |

## Criterio de alfa
Cluster con al menos 4 píxeles, energía total de 300 keV o más, caja de 9×9 píxeles como máximo, 90 keV/píxel o más y pico máximo de 57 % de la energía total o menos. Energías por encima de unos 5 MeV no son fiables.

## Medidas incluidas
Ambiente (1 y 17 dic), cobre (2 dic), papel (8 dic), mascarilla FFP2 expuesta (9 dic), mascarilla de unos 5 años sin exponer (15 dic), mascarilla nueva expuesta 45 min (16 dic) y mascarilla nueva expuesta ~1 h con bomba de vacío (21 dic).

Notas:
- Los ficheros del 16 y 17 dic llevan «MASCARILLA_ANTIGUA» en el nombre y los .json dicen «ambiente»; la condición real es la indicada en los Excel.
- La medida del 21 dic se recorta a 4 h 10 min (10:29:07 a 14:39:07) porque la mascarilla se movió después. La carpeta incluye hasta la parte 9, que contiene el corte; lo posterior a las 14:39 no debe usarse.
- Hay ficheros con fotogramas duplicados; los resultados los eliminan por marca de tiempo.
