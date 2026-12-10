<p align="center">
  <img src="docs/img/dnr-banner.png" alt="DNR · Predicción de cancelación de reservas hoteleras. Clasificación con auditoría de data leakage, LightGBM, Optuna y SHAP. David Naranjo Ramírez, Máster en Data Science & IA, Evolve." width="100%">
</p>

# Predicción de cancelación de reservas hoteleras

**¿Sobre qué reservas debe actuar un hotel antes de que se cancelen, y cuánto vale hacerlo?**
Un modelo de clasificación que puntúa cada reserva de una cadena con dos hoteles en Portugal, convierte la puntuación en tres tramos de riesgo con una acción distinta para cada uno y dimensiona el piloto que demostraría si esas acciones funcionan. La cifra que se presenta es prudente a propósito: una auditoría de *data leakage* y una partición temporal bajan el ROC-AUC de un 0,954 inflado a un 0,824 que se sostiene.

| | |
|---|---|
| **Autor** | David Naranjo Ramírez (DNR) |
| **Programa** | Máster en Data Science & IA, Evolve — caso práctico de Machine Learning |
| **Datos** | Hotel Booking Demand: 119.390 reservas de dos hoteles en Portugal, con llegada entre julio de 2015 y agosto de 2017; se cancela el 37,0 % |
| **Modelo** | LightGBM optimizado con Optuna, elegido por validación temporal antes de mirar el test |
| **Resultado en test** | ROC-AUC 0,824 · recall 74,3 % · precisión 65,8 % · F1 0,698 (llegadas de mayo a agosto de 2017) |
| **Herramientas** | Python 3.12, pandas, scikit-learn, LightGBM, XGBoost, Optuna, imbalanced-learn, SHAP, DALEX, matplotlib |

> **[English version → README.md](README.md)**

## Entregables

| Fichero | Qué es |
|---|---|
| [`prediccion_cancelaciones_hoteleras.ipynb`](prediccion_cancelaciones_hoteleras.ipynb) | Notebook único, ya ejecutado: EDA, auditoría de *leakage*, modelos, evaluación, interpretabilidad y conclusiones. Empieza con un resumen ejecutivo y un índice que indica dónde se cubre cada criterio de evaluación. |
| [`slides/prediccion_cancelaciones_hoteleras.pdf`](slides/prediccion_cancelaciones_hoteleras.pdf) | Presentación de 9 diapositivas, para verla en el navegador. El [`.pptx`](slides/prediccion_cancelaciones_hoteleras.pptx) editable está junto a él. |
| [`docs/enunciado_caso_practico.pdf`](docs/enunciado_caso_practico.pdf) | Enunciado del caso práctico. |

## Resultados

**Recomendación.** Tratar las reservas sin depósito según su riesgo. Actuando sobre dos de cada cinco se alcanzan dos de cada tres de sus cancelaciones.

![Izquierda: tasa de cancelación real por tramo de riesgo en test (alto 66,7 %, medio 48,3 %, bajo 19,2 %; media 34,5 %). Derecha: parte de las reservas, de las cancelaciones y del ingreso en riesgo que reúne cada tramo.](docs/img/risk_tiers.png)

| Tramo | Probabilidad | Parte de las reservas | Tasa de cancelación real | Acción |
|---|---|---|---|---|
| Alto | ≥ 0,47 | 19,4 % | 66,7 % | Oferta de prepago con ventaja, siempre voluntaria |
| Medio | 0,28 – 0,47 | 20,9 % | 48,3 % | Reconfirmación con un clic |
| Bajo | < 0,28 | 59,7 % | 19,2 % | Ninguna |

1. **Lo que vale.** Los tramos alto y medio son el 40,3 % de las reservas sin depósito y reúnen el 66,8 % de sus cancelaciones y el 73,0 % de su ingreso en riesgo: 3,1 millones de euros en los cuatro meses de test. Es ingreso en riesgo *alcanzado* por las acciones: una cota superior, no ingreso recuperado.
2. **Se cancela más de una de cada tres reservas** (37,0 %), sobre todo en el City Hotel: 41,7 % frente al 27,8 % del Resort.
3. **La antelación es la señal más visible:** del 6,8 % en reservas del mismo día al 67,7 % en las hechas con más de un año. Las de más de 90 días son el 42,8 % de las reservas y el 58,6 % de las cancelaciones.
4. **El bloque no reembolsable es un contrato, no un cliente.** Cancela el 99,4 %, pero se reserva y se cancela en bloque: el 97,2 % de sus bloques se anula en un solo día. Hipótesis de trabajo: cupos de grupos y turoperadores.
5. **El riesgo gestionable está en las agencias online.** Sin ese bloque, el segmento *Groups* baja del 61,1 % al 28,1 %, mientras que *Online TA* sigue en el 36,7 %.
6. **Casi todas las cancelaciones dejan margen para revender la habitación:** solo el 14,3 % llega en la última semana o es un *no-show*. Ese es el hueco del overbooking.
7. **El perfil de mayor riesgo:** reserva de agencia online, de un cliente individual sin historial y sin peticiones especiales, hecha con meses de antelación. El 10 % con más riesgo según el modelo canceló el 74,2 %, frente al 30,1 % del resto.

![Importancia media (valor SHAP absoluto) por variable original. Tras el tipo de depósito, que se mantiene como variable de control, el modelo se apoya en las peticiones especiales, la antelación, el segmento, la agencia y el tipo de cliente.](docs/img/shap_importance.png)

## Por qué fiarse de la cifra

El mismo algoritmo da cifras muy distintas según cómo se evalúe. El notebook mide cada atajo en lugar de tomarlo.

![ROC-AUC del mismo LightGBM con cada forma de evaluar: 0,954 con partición aleatoria y todas las columnas salvo el resultado, 0,906 con partición aleatoria y las variables oficiales, 0,845 con validación temporal y las variables oficiales.](docs/img/ablation.png)

| Forma de evaluar | ROC-AUC |
|---|---|
| Partición aleatoria y todas las columnas salvo el resultado (referencia ingenua) | 0,954 |
| Partición aleatoria, variables oficiales | 0,906 |
| Validación temporal, variables oficiales | 0,845 |
| **Modelo ganador (optimizado), en test** | **0,824** |

*Tres primeras filas: el mismo LightGBM con parámetros estándar, en validación.*

- **Auditoría de *leakage* de las 32 columnas.** Siete quedan fuera porque delatan el desenlace o se registran después de reservar: `reservation_status`, `reservation_status_date`, `assigned_room_type`, `booking_changes`, `days_in_waiting_list`, `required_car_parking_spaces` y `country`. Un `assert` en el código garantiza que ninguna llega al modelo.
- **Las exclusiones son hipótesis de trabajo, y cada una tiene precio.** No había equipo de negocio a quien preguntar cuándo se registra cada dato, así que el notebook mide lo que cuesta cada exclusión: `country` +0,0403 y el parking +0,0168 de ROC-AUC; la lista de espera, +0,0002. Son las preguntas que conviene llevar primero a negocio.
- **`deposit_type` se mantiene como variable de control**, por una regla fijada de antemano, y cada métrica clave se da también para las reservas sin depósito, que es donde se decide (ROC-AUC 0,773, recall 66,8 %, precisión 57,2 %).
- **Partición temporal.** Se entrena con llegadas hasta el 30 de abril de 2017 y el test son los cuatro últimos meses (22.177 reservas). La validación usa pliegues de ventana expansiva y todos los transformadores viven dentro del `Pipeline`.
- **El ganador se elige antes de abrir el test**, por regla: mayor ROC-AUC en validación temporal (LightGBM con Optuna 0,8554; Random Forest 0,8545; baseline 0,8460).

## Método

| Paso | Qué | Por qué |
|---|---|---|
| 1. EDA | EDA técnico y ocho preguntas de negocio (hotel, mes, canal, antelación, precio, depósito, señales de compromiso y momento de la cancelación) | Cada una termina con una conclusión accionable |
| 2. Auditoría de *leakage* | Las 32 columnas clasificadas según cuándo se conocen, con evidencia | Un modelo que usa el desenlace parece excelente y no sirve en producción |
| 3. Variables | 11 variables nuevas, cada una con su motivo de negocio | Compromiso, historial y composición del grupo no están en las columnas originales |
| 4. Partición | Test temporal y validación de ventana expansiva | El modelo puntuará reservas futuras, no pasadas y barajadas |
| 5. Baseline | Regresión Logística interpretable (ROC-AUC de validación 0,8460) | Cualquier otro modelo tiene que superarla para justificar su complejidad |
| 6. Modelos | Árbol de decisión, Random Forest, XGBoost y LightGBM; tres formas de tratar el desbalanceo (ninguna, pesos de clase y SMOTENC) | La ventaja sobre el baseline es modesta y el notebook lo dice |
| 7. Optimización | GridSearchCV, RandomizedSearchCV y Optuna, todos con validación temporal | Se optimiza sobre los mismos pliegues con los que se elige el ganador |
| 8. Umbral y tramos | 0,28 y 0,47, fijados con predicciones *out-of-fold* a partir de dos supuestos de coste | El coste de cada acción lo fija Revenue Management; los supuestos se presentan como tales |
| 9. Evaluación | ROC-AUC, PR-AUC, F1, precisión y recall en test; curva de ganancia, calibración y análisis de errores | La calibración muestra que el modelo esperaba 8.019 cancelaciones y hubo 8.998: hay que recalibrar antes de sumar probabilidades para el overbooking |
| 10. Interpretabilidad | SHAP summary plot, importancia por variable, cuatro *waterfalls*, DALEX y perfil del decil de más riesgo | Negocio necesita saber por qué se marca una reserva |

## Propuesta de negocio

- **Priorizar, no sancionar.** Una de cada tres reservas del tramo alto no se cancela, así que la acción firme es una oferta, nunca un depósito exigido después de reservar. Clientes repetidores y reservas con empresa quedan exentos.
- **Cómo se usa el modelo.** Puntuar cada reserva al crearse, avisar cuando cambia de tramo y sumar cada noche las probabilidades recalibradas para el overbooking y la reventa.
- **Qué se pide a dirección.** Un piloto de 12 semanas en el City Hotel, con grupo de control al azar, sobre las reservas sin depósito de riesgo medio y alto (unas 322 por semana en el periodo de test). **Métrica de éxito:** una tasa de cancelación al menos 4,5 puntos por debajo de la del grupo de control, e ingreso retenido superior al coste de las acciones.

## Limitaciones

- **Hipótesis sin confirmar.** No había equipo de negocio que confirmara cuándo se registra cada dato, así que las exclusiones son supuestos, cada uno con su coste medido.
- **Foto del día anterior a la llegada.** Sin las variables que pueden cambiar antes de llegar (peticiones, huéspedes, noches, precio y régimen), el ROC-AUC de validación bajaría de 0,845 a 0,798.
- **El negocio cambia.** El ROC-AUC baja de 0,855 en validación a 0,824 en test, que solo cubre la temporada alta de 2017. Y las propias acciones cambiarán los datos: hace falta un grupo de control permanente y reentrenar cada temporada.
- **Predecir no es prevenir.** El modelo dice quién es probable que cancele, no si una acción lo evitará. Eso solo lo mide el piloto.

## Repositorio

```
prediccion_cancelaciones_hoteleras.ipynb   Notebook ejecutado: el análisis completo, de arriba abajo
data/reservas_hoteleras.csv                El dataset tal como lo facilita el curso (público, CC0)
slides/                                    Presentación (.pptx y .pdf) y gráficos de las diapositivas
scripts/export_figures.py                  Reejecuta el notebook a resolución de impresión y exporta sus figuras,
                                           tras comprobar que ninguna salida de texto o tabla cambia
scripts/build_deck.py                      Construye la presentación a partir de las salidas del notebook ejecutado
scripts/check_deck.py                      Comprueba cada cifra de las diapositivas contra las salidas
                                           del notebook, y que ningún texto desborda su caja
scripts/check_brand.py, brand.py           Paleta, tipografía, reglas del logotipo y contraste WCAG AA de cada entregable
scripts/number_lookup.py                   Empareja una cifra escrita en formato español con las salidas del notebook
docs/enunciado_caso_practico.pdf           Enunciado del caso práctico
docs/img/                                  Imágenes de este README
assets/brand/                              Logotipo DNR
```

## Cómo reproducirlo

Requisitos: Python 3.12. Los datos ya están en `data/`.

```bash
git clone https://github.com/dnarram/hotel-booking-cancellation-prediction.git
cd hotel-booking-cancellation-prediction
python3.12 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
jupyter nbconvert --to notebook --execute --inplace prediccion_cancelaciones_hoteleras.ipynb
```

- La ejecución completa tarda unos 7 minutos en un portátil (Apple M4, 10 núcleos).
- Es determinista: todas las semillas están fijadas (`RANDOM_STATE = 42`) y dos ejecuciones seguidas dan exactamente las mismas cifras con las versiones de `requirements.txt`.
- El notebook busca `reservas_hoteleras.csv` junto a él, como pide el enunciado, y después en `data/`.

Comprobaciones opcionales, desde la raíz del repositorio:

```bash
python scripts/check_deck.py     # cada cifra de las diapositivas, localizada en una salida del notebook
python scripts/check_brand.py    # paleta, tipografías, logotipo y contraste de notebook, figuras y presentación
```

Las diapositivas usan la tipografía Inter. Sus ficheros no se distribuyen aquí: sin Inter instalada, PowerPoint o Keynote la sustituyen por otra, y el PDF muestra la presentación tal como se diseñó.

### Cómo leer el notebook

| Sección | Pregunta que responde |
|---|---|
| Resumen ejecutivo | Qué se recomienda, qué vale y qué se pide a dirección |
| 1 – 2 | ¿Qué datos hay, qué debe quedar fuera del modelo y qué dicen del negocio? |
| 2.5 – 5 | ¿Cómo se tratan los nulos, las variables nuevas, la partición temporal y el preprocesado? |
| 6 – 8 | ¿Algo supera a un baseline interpretable, y por cuánto tras optimizar? |
| 9 | ¿Qué modelo gana, qué cuesta cada variable excluida y de dónde salen el umbral y los tramos? |
| 10 | ¿Cómo rinde en meses que no ha visto y qué vale cada tramo? Piloto, calibración y errores |
| 11 | ¿Qué variables mueven la predicción, en el modelo y en cuatro reservas concretas? |
| 12 | Conclusiones: recomendación, hallazgos, limitaciones y petición a dirección |

## Datos y créditos

- **Dataset:** Antonio, N., de Almeida, A. y Nunes, L. (2019). *Hotel booking demand datasets.* Data in Brief, 22, 41–49. Distribuido en Kaggle como `hotel-booking-demand` con licencia CC0; el fichero de `data/` es el facilitado por el curso.
- **Enunciado:** Evolve Academy, Máster en Data Science & IA.

## Aviso

Es un ejercicio académico sobre un dataset público de dos hoteles de Portugal, con llegadas entre julio de 2015 y agosto de 2017. Las cifras de ingreso son estimaciones calculadas a partir del dataset con los supuestos que el notebook declara, no resultados auditados de ninguna empresa.

## Licencia

Código: [MIT](LICENSE). El logotipo DNR y los ficheros de `assets/brand/` son la marca personal de David Naranjo Ramírez y no están cubiertos por la licencia MIT; véase [NOTICE](NOTICE.md).

---

<p align="center">David Naranjo Ramírez · DNR · Máster en Data Science &amp; IA, Evolve</p>
