# -*- coding: utf-8 -*-
"""Medida larga con el MiniPIX que guarda los datos al instante (v2.2).

Para ejecutar DENTRO de Pixet: menu Scripting > abrir este archivo > ejecutar.
ANTES: para cualquier medida de la ventana principal (el boton debe estar en verde "Play")
y comprueba que no hay OTRO script de medida en marcha.

Que hace
  - Mide en partes. Cada parte se guarda en su propio .clog.
  - Cada cluster se escribe en un CSV en cuanto se detecta (con flush; fsync cada 30 s).
  - Cada fotograma terminado se anota en _frames.csv (sirve para ver el tiempo real de medida).
  - Escribe un .json con la hora de inicio, los ajustes y las condiciones; se actualiza en cada parte.
  - Si una parte no arranca, reintenta; si falla 5 veces seguidas, para y lo dice.
  - v2.2: cuenta los fotogramas leyendo el .clog (el _frames.csv puede quedar vacio: es normal).
  - NOVEDADES v2.1 (por los fotogramas duplicados vistos en las partes 4-6 del 1/12):
      * Candado (medida_en_curso.lock): se niega a arrancar si otra copia del script esta midiendo.
      * Descarta en el CSV los clusters repetidos (mismo x, y, energia y tamano) en fotogramas
        seguidos y los cuenta en el .json ("duplicados_descartados"). No cambia el .clog.
      * Al acabar cada parte suelta el objeto de clustering para que no quede escuchando.
  - Compatible con Python 2.7 y 3.x. Ejecutalo desde Scripting > abrir > ejecutar (no pegado en la consola).

Probado solo con un simulador. Para una prueba rapida pon DURACION = 120 y PARTE = 60.
Escribe CONDICIONES sin tildes.
Los datos van a: carpeta de usuario\\medidas_minipix  (p. ej. C:\\Users\\eeapr\\medidas_minipix).
Para parar entre partes, crea un fichero vacio llamado STOP en esa carpeta.
"""
import os, time, json, datetime, traceback

VERSION = "v2.2"

def decir(*a):
    # imprime igual en Python 2 y 3 (sin 'from __future__', que falla en la consola de Pixet)
    print(" ".join(str(x) for x in a))

# ---- AJUSTA ESTO ------------------------------------------------------------
NOMBRE       = "prueba"                              # nombre de la medida (sin espacios)
CONDICIONES  = "ambiente, sin nada sobre el sensor"  # que hay sobre el sensor (sin tildes)
TIEMPO_FRAME = 1.5          # s por fotograma
DURACION     = 3 * 3600     # s totales.  Prueba rapida: 120
PARTE        = 1800         # s por parte (cada parte = un .clog). Prueba rapida: 60
QUITAR_DUPLICADOS = True    # descarta en el CSV clusters repetidos en fotogramas seguidos
CARPETA      = os.path.join(os.path.expanduser("~"), "medidas_minipix")
# -----------------------------------------------------------------------------

try:
    pixet
except NameError:
    raise SystemExit("Este script se ejecuta dentro de Pixet (menu Scripting).")
import pypxproc

if not os.path.isdir(CARPETA):
    os.makedirs(CARPETA)

def ahora():
    return datetime.datetime.now().strftime("%Y-%m-%dT%H:%M:%S")

def txt(s):
    try:
        if isinstance(s, bytes):
            return s.decode("utf-8", "replace")
    except Exception:
        pass
    return s

# ---- candado: una sola medida a la vez --------------------------------------
LOCK = os.path.join(CARPETA, "medida_en_curso.lock")
if os.path.exists(LOCK) and time.time() - os.path.getmtime(LOCK) < 30:
    raise SystemExit("Otra copia del script esta midiendo (candado reciente en %s). "
                     "Espera a que termine o, si la paraste, espera 30 s y repite." % LOCK)
with open(LOCK, "w") as _f:
    _f.write(ahora())

def latido():
    try:
        os.utime(LOCK, None)
    except Exception:
        pass

base = os.path.join(CARPETA, "%s_%s" % (NOMBRE, datetime.datetime.now().strftime("%Y%m%d_%H%M%S")))
f_json, f_csv, f_fr = base + ".json", base + "_clusters.csv", base + "_frames.csv"

meta = {"version": VERSION, "nombre": txt(NOMBRE), "condiciones": txt(CONDICIONES),
        "inicio": ahora(), "fin": None, "tiempo_frame_s": TIEMPO_FRAME,
        "duracion_prevista_s": DURACION, "parte_s": PARTE, "partes": [],
        "clusters_total": 0, "frames_total": 0, "duplicados_descartados": 0, "errores": []}

def guardar_meta():
    tmp = f_json + ".tmp"
    with open(tmp, "w") as f:
        json.dump(meta, f, indent=2)
    try:
        os.replace(tmp, f_json)
    except AttributeError:                      # Python 2
        if os.path.exists(f_json):
            os.remove(f_json)
        os.rename(tmp, f_json)

def quitar_candado():
    try:
        os.remove(LOCK)
    except Exception:
        pass

# ---- detector ---------------------------------------------------------------
try:
    dev = pixet.devices()[0]
    nombre_dev = str(dev.fullName()) if hasattr(dev, "fullName") else str(dev)
    meta["detector"] = nombre_dev
    decir("Detector:", nombre_dev)
    if "file" in nombre_dev.lower():
        raise SystemExit("No hay detector fisico conectado (solo el dispositivo virtual de ficheros).")

    def ocupado():
        try:
            return bool(dev.isBusy())
        except Exception:
            return False

    for _ in range(20):                          # espera hasta 10 s a que se libere
        if not ocupado():
            break
        time.sleep(0.5)
    if ocupado():
        raise SystemExit("El detector esta ocupado. Para la medida de la ventana principal "
                         "(boton rojo Stop -> verde Play) o cualquier otro script y repite.")
except BaseException:
    quitar_candado()
    raise
guardar_meta()

# ---- ficheros de salida -----------------------------------------------------
csv_f = open(f_csv, "w")
csv_f.write("parte,fotograma_global,t_pc_s,hora_pc,x,y,energia,tamano_px,altura,redondez\n")
csv_f.flush(); os.fsync(csv_f.fileno())
fr_f = open(f_fr, "w")
fr_f.write("parte,fotograma_global,t_pc_s,hora_pc\n")
fr_f.flush()

t0 = time.time()
estado = {"parte": 0, "offset": 0, "n": 0, "nfr": 0, "dup": 0, "sync": time.time(),
          "nparte": 0, "recientes": {}}

def mensajes(error, msg):
    decir("*** msg", error, msg)
    meta["errores"].append("%s %s %s" % (ahora(), error, msg))

def nuevos(clusters, acq):
    try:
        g = estado["offset"] + acq
        t = round(time.time() - t0, 2)
        hora = ahora()
        rec = estado["recientes"]
        for i in range(len(clusters)):
            c = clusters[i]
            if QUITAR_DUPLICADOS:
                firma = (round(c.x, 1), round(c.y, 1), round(c.e, 2), c.size)
                ult = rec.get(firma)
                if ult is not None and 0 <= acq - ult <= 3:
                    rec[firma] = acq
                    estado["dup"] += 1
                    continue
                rec[firma] = acq
            csv_f.write("%d,%d,%s,%s,%.1f,%.1f,%.2f,%d,%.2f,%.3f\n" % (
                estado["parte"], g, t, hora, c.x, c.y, c.e, c.size, c.height, c.roundness))
            estado["n"] += 1
            estado["nparte"] += 1
        if len(rec) > 5000:                      # no crecer sin limite
            rec.clear()
        csv_f.flush()
        if time.time() - estado["sync"] > 30:
            os.fsync(csv_f.fileno()); estado["sync"] = time.time()
    except Exception:
        decir(traceback.format_exc())

def fotograma(acq):
    try:
        fr_f.write("%d,%d,%s,%s\n" % (estado["parte"], estado["offset"] + acq,
                                       round(time.time() - t0, 2), ahora()))
        fr_f.flush()
        estado["nfr"] += 1
    except Exception:
        decir(traceback.format_exc())

# ---- bucle de partes --------------------------------------------------------
fin_total = t0 + DURACION
fallos = 0
try:
    while time.time() < fin_total - 0.5 and fallos < 5:
        if os.path.exists(os.path.join(CARPETA, "STOP")):
            decir("Fichero STOP encontrado: termino."); meta["errores"].append("parada por STOP"); break
        dur = int(min(PARTE, round(fin_total - time.time())))
        if dur < 2:
            break
        estado["parte"] += 1
        estado["nparte"] = 0
        estado["recientes"] = {}
        n_frames_prev, dup_prev = estado["nfr"], estado["dup"]
        clog = "%s_parte%03d.clog" % (base, estado["parte"])
        info = {"parte": estado["parte"], "inicio": ahora(), "duracion_s": dur,
                "clog": os.path.basename(clog)}
        ok = False
        cl = None
        try:
            cl = pypxproc.Clustering(dev.asIDev())
            cl.messageCallback = mensajes
            cl.newClustersCallback = nuevos
            cl.acqFinishedCallback = fotograma
            rc_cal = cl.loadCalibrationFromDevice()
            info["calibracion_rc"] = rc_cal
            if rc_cal != 0:
                decir("AVISO: calibracion no cargada (rc=%s): la energia sera suma de ToT, no keV." % rc_cal)
            rc = cl.startMeasurement(TIEMPO_FRAME, dur, clog)
            info["start_rc"] = rc
            if rc != 0:
                raise RuntimeError("startMeasurement devolvio %s" % rc)
            while cl.isRunning():
                time.sleep(0.2)
                latido()
            ok = True
        except Exception:
            err = traceback.format_exc()
            decir(err); meta["errores"].append(err); info["error"] = True
        try:                                     # soltar el objeto: que no quede escuchando
            if cl is not None:
                cl.newClustersCallback = None
                cl.acqFinishedCallback = None
                cl.messageCallback = None
        except Exception:
            pass
        cl = None
        info["fin"] = ahora()
        info["clusters"] = estado["nparte"]
        info["frames"] = estado["nfr"] - n_frames_prev
        # v2.2: el callback de fotograma no se dispara en el MiniPIX; contamos los fotogramas en el .clog
        try:
            nfr_clog = 0
            with open(clog) as fcl:
                for linea in fcl:
                    if linea.startswith("Frame "):
                        nfr_clog += 1
            info["frames_clog"] = nfr_clog
            if info["frames"] == 0:
                info["frames"] = nfr_clog
                estado["nfr"] += nfr_clog
        except Exception:
            pass
        info["duplicados_descartados"] = estado["dup"] - dup_prev
        meta["partes"].append(info)
        meta["clusters_total"] = estado["n"]
        meta["frames_total"] = estado["nfr"]
        meta["duplicados_descartados"] = estado["dup"]
        guardar_meta()
        os.fsync(csv_f.fileno())
        latido()
        if ok:
            fallos = 0
            estado["offset"] += int(round(dur / TIEMPO_FRAME))
            esperados = int(dur / 1.573)
            decir("Parte %d lista | clusteres parte: %d | total: %d | fotogramas parte: %d (esperados ~%d) | duplicados: %d | quedan %d s" % (
                estado["parte"], estado["nparte"], estado["n"], info["frames"], esperados,
                info["duplicados_descartados"], max(0, int(fin_total - time.time()))))
            if info["frames"] > 1.3 * esperados:
                decir("AVISO: hay mas fotogramas de los esperados: puede haber otra medida a la vez.")
            if estado["parte"] == 1 and estado["nparte"] == 0 and dur >= 60:
                decir("AVISO: 0 clusteres en la primera parte. Esperaba unos %d. Revisa el detector." % int(dur * 0.12))
        else:
            fallos += 1
            decir("Fallo %d/5. Reintento en 5 s..." % fallos)
            time.sleep(5)
finally:
    meta["fin"] = ahora()
    meta["clusters_total"] = estado["n"]
    meta["frames_total"] = estado["nfr"]
    meta["duplicados_descartados"] = estado["dup"]
    guardar_meta()
    for f in (csv_f, fr_f):
        try:
            f.flush(); os.fsync(f.fileno()); f.close()
        except Exception:
            pass
    quitar_candado()
    decir("TERMINADO. Clusteres: %d, fotogramas: %d, duplicados descartados: %d. Carpeta: %s" % (
        estado["n"], estado["nfr"], estado["dup"], CARPETA))
