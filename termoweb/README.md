# Calefacción TermoWeb

Programa cada radiador de la cuenta TermoWeb con el horario y las temperaturas de su habitación, y cada mañana las ajusta con la previsión de Zarautz (Open-Meteo).

## La casa

```
            NORTE
 ┌──────────────┬──────────────┐
 │ Cuarto bici  │ Cuarto Fede  │
 ├──────────────┼──────────────┤
 │ Pasillo      │ Baño         │
 ├─────────┬────┴────┬─────────┤
 │ Comedor │ Cocina  │ C. aitas│
 └─────────┴─────────┴─────────┘
             SUR
```

Unos 60 m². En una casa así de pequeña el calor pasa de una habitación a otra, por eso entre habitaciones no hay más de 2–3 °C de diferencia.

## Horario y temperaturas

Os levantáis a las 8:00, os acostáis a las 21:30 y entre semana no hay nadie de 9:00 a 12:30. Cada radiador empieza a calentar una hora antes de que se use la habitación.

| Habitación | Orientación | Confort entre semana | Confort fin de semana | Confort | Eco |
|---|---|---|---|---|---|
| Comedor | sur | 7–9 y 12–21 | 7–21 | 20 °C | 17 °C |
| Cocina | sur | 7–9, 12–15 y 19–21 | 8–15 y 19–21 | 19 °C | 16,5 °C |
| Cuarto aitas | sur | 7–9 y 20–22 | 7–10 y 20–22 | 19,5 °C | 17 °C |
| Cuarto Fede | norte | 7–9 y 19–22 | 7–10 y 17–22 | 20 °C | 17,5 °C |
| Baño | interior | 7–9 y 19–21 | 8–11 y 19–21 | 22 °C | 17 °C |
| Cuarto bici | norte | siempre eco | siempre eco | — | 15 °C |

- **Dormitorios**: de noche, en eco (17–17,5 °C), que es la temperatura recomendada para dormir. El de Fede da al norte y no le entra sol, así que va medio grado por encima.
- **Cocina**: algo más baja, porque al cocinar se calienta sola.
- **Baño**: 22 °C a las horas de ducha.
- **Cuarto bici**: fresco, mejor para entrenar en el rodillo. No baja de 15 °C para que no salgan humedades.
- **Antihielo**: 7 °C en todos.

## Ajuste diario según el tiempo

Cada mañana, con la previsión de cada habitación en sus horas de uso:

- **Confort**: +1 °C si la sensación térmica es de menos de 5 °C, +0,5 por debajo de 10, sin cambio hasta 15, −1 hasta 18 y −2 por encima.
- **Eco**: +1 °C si la noche baja de 2 °C y +0,5 si baja de 6.
- **Habitaciones al norte**: +0,5 °C más cuando la sensación baja de 10 °C.
- **Habitaciones al sur**: −0,5 °C en confort los días de sol (más de 200 W/m² de media entre las 10 y las 17), porque el sol ya las calienta.
- Límites: el confort queda siempre entre 16 y 23 °C, y el eco entre 14 y 18,5 °C, siempre al menos 1 °C por debajo del confort.

## Cómo se reconoce cada radiador

Por su nombre en la app de TermoWeb. Si el nombre contiene la palabra, va a esa habitación (da igual mayúsculas o tildes):

| Habitación | Palabras |
|---|---|
| Comedor | comedor, salón, sala |
| Cocina | cocina |
| Cuarto aitas | aita, padres, matrimonio, principal |
| Cuarto Fede | fede |
| Baño | baño, aseo |
| Cuarto bici | bici, rodillo, gimnasio |

Un radiador que no encaja (por ejemplo «Pasillo») usa `por_defecto`. Si en la app tienen otros nombres, cámbialos en la app o añade la palabra en `buscar`, en `config.json`. `python termoweb.py ver` muestra a qué habitación va cada uno.

## Puesta en marcha (Windows)

1. Instala Python desde python.org (marca «Add python.exe to PATH»).
2. Copia `credenciales.ejemplo.json` como `credenciales.json` y pon tu correo y tu contraseña de TermoWeb. Ese archivo no se sube nunca (`.gitignore`).
3. Abre la carpeta, escribe `cmd` en la barra de direcciones y pulsa Intro. En la ventana negra:
   - `python termoweb.py ver`: comprueba que cada radiador va a su habitación y que el horario se lee igual que en la app.
   - `python termoweb.py horario`: envía el horario de cada habitación y pone los radiadores en automático.
   - `python termoweb.py ajustar`: pone las temperaturas de hoy.
4. Tarea diaria a las 6:00, en la misma ventana:
   ```
   schtasks /Create /F /SC DAILY /ST 06:00 /TN "TermoWeb ajustar" /TR "python \"%CD%\termoweb.py\" ajustar"
   ```

`python termoweb.py tiempo` muestra las temperaturas de hoy de cada habitación sin cambiar nada, y con `--prueba` cualquier orden solo muestra lo que haría. Lo que se cambia queda anotado en `registro.txt`.

Si Control inteligente de aplicaciones de Windows bloquea `termoweb.cmd` o `instalar-tarea.cmd`, usa las órdenes `python` de arriba, que hacen lo mismo.

TermoWeb no tiene API oficial: se usa la misma que la app, documentada por la comunidad. Si un día cambian algo y deja de funcionar, la app sigue funcionando como siempre.
