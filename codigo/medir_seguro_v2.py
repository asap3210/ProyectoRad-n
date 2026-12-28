# -*- coding: utf-8 -*-
"""Medida larga con el MiniPIX que guarda los datos al instante (v2).

Para ejecutar DENTRO de Pixet: menu Scripting > abrir este archivo > ejecutar.
ANTES: para cualquier medida de la ventana principal (el boton debe estar en verde "Play").

Que hace
  - Mide en partes. Cada parte se guarda en su propio .clog.
  - Cada cluster se escribe en un CSV en cuanto se detecta (con flush; fsync cada 30 s).
  - Cada fotograma terminado se anota en otro CSV (_frames.csv): sirve para saber cuanto tiempo
    estuvo midiendo realmente el detector.
  - Escribe un .json con la hora de inicio, los ajustes y las condiciones, y lo actualiza en cada parte.
  - Si una parte no arranca, reintenta; si falla 5 veces seguidas, para y lo dice.
  - Compatible con Python 2.7 y 3.x (el de Pixet puede ser cualquiera de los dos).

SIN PROBAR con tu detector (solo probado con un simulador). Por defecto hace una prueba de 2 minutos.
Para la medida real cambia DURACION y PARTE. Escribe CONDICIONES sin tildes.

Los datos van a: C:\\Users\\<tu usuario>\\medidas_minipix  (carpeta de usuario, no la de Pixet).
Para parar entre partes, crea un fichero vacio llamado STOP en esa carpeta.
"""
from __future__ import print_function
import os, time, json, datetime, traceback

# ---- AJUSTA ESTO ------------------------------------------------------------
NOMBRE       = "prueba"                              # nombre de la medida (sin espacios)
CONDICIONES  = "ambiente, sin nada sobre el sensor"  # que hay sobre el sensor (sin tildes)
TIEMPO_FRAME = 1.0          # s por fotograma (el que usabas en Pixet)
DURACION     = 120          # s totales.  Medida real de 3 h: 3 * 3600
PARTE        = 60           # s por parte (cada parte = un .clog). Medida real: 1800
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

base = os.path.join(CARPETA, "%s_%s" % (NOMBRE, datetime.datetime.now().strftime("%Y%m%d_%H%M%S")))
f_json, f_csv, f_fr = base + ".json", base + "_clusters.csv", base + "_frames.csv"

meta = {"nombre": txt(NOMBRE), "condiciones": txt(CONDICIONES), "inicio": ahora(), "fin": None,
        "tiempo_frame_s": TIEMPO_FRAME, "duracion_prevista_s": DURACION, "parte_s": PARTE,
        "partes": [], "clusters_total": 0, "frames_total": 0, "errores": []}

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

# ---- detector ---------------------------------------------------------------
devs = pixet.devices()
dev = devs[0]
nombre_dev = str(dev.fullName()) if hasattr(dev, "fullName") else str(dev)
meta["detector"] = nombre_dev
print("Detector:", nombre_dev)
if "file" in nombre_dev.lower():
    raise SystemExit("No hay detector fisico conectado (solo el dispositivo virtual de ficheros).")

def ocupado():
    try:
        return bool(dev.isBusy())
    except Exception:
        return False

for _ in range(20):                              # espera hasta 10 s a que se libere
    if not ocupado():
        break
    time.sleep(0.5)
if ocupado():
    raise SystemExit("El detector esta ocupado. Para la medida de la ventana principal "
                     "(boton rojo Stop -> verde Play) y vuelve a ejecutar.")
guardar_meta()

# ---- ficheros de salida -----------------------------------------------------
csv_f = open(f_csv, "w")
csv_f.write("parte,fotograma_global,t_pc_s,hora_pc,x,y,energia,tamano_px,altura,redondez\n")
csv_f.flush(); os.fsync(csv_f.fileno())
fr_f = open(f_fr, "w")
fr_f.write("parte,fotograma_global,t_pc_s,hora_pc\n")
fr_f.flush()

t0 = time.time()
estado = {"parte": 0, "offset": 0, "n": 0, "nfr": 0, "sync": time.time(), "nparte": 0}

def mensajes(error, msg):
    print("*** msg", error, msg)
    meta["errores"].append("%s %s %s" % (ahora(), error, msg))

def nuevos(clusters, acq):
    try:
        g = estado["offset"] + acq
        t = round(time.time() - t0, 2)
        hora = ahora()
        for i in range(len(clusters)):
            c = clusters[i]
            csv_f.write("%d,%d,%s,%s,%.1f,%.1f,%.2f,%d,%.2f,%.3f\n" % (
                estado["parte"], g, t, hora, c.x, c.y, c.e, c.size, c.height, c.roundness))
            estado["n"] += 1
            estado["nparte"] += 1
        csv_f.flush()
        if time.time() - estado["sync"] > 30:
            os.fsync(csv_f.fileno()); estado["sync"] = time.time()
    except Exception:
        print(traceback.format_exc())

def fotograma(acq):
    try:
        fr_f.write("%d,%d,%s,%s\n" % (estado["parte"], estado["offset"] + acq,
                                       round(time.time() - t0, 2), ahora()))
        fr_f.flush()
        estado["nfr"] += 1
    except Exception:
        print(traceback.format_exc())

# ---- bucle de partes --------------------------------------------------------
fin_total = t0 + DURACION
fallos = 0
try:
    while time.time() < fin_total - 0.5 and fallos < 5:
        if os.path.exists(os.path.join(CARPETA, "STOP")):
            print("Fichero STOP encontrado: termino."); meta["errores"].append("parada por STOP"); break
        dur = int(min(PARTE, round(fin_total - time.time())))
        if dur < 2:
            break
        estado["parte"] += 1
        estado["nparte"] = 0
        n_frames_prev = estado["nfr"]
        clog = "%s_parte%03d.clog" % (base, estado["parte"])
        info = {"parte": estado["parte"], "inicio": ahora(), "duracion_s": dur,
                "clog": os.path.basename(clog)}
        ok = False
        try:
            cl = pypxproc.Clustering(dev.asIDev())
            cl.messageCallback = mensajes
            cl.newClustersCallback = nuevos
            cl.acqFinishedCallback = fotograma
            rc_cal = cl.loadCalibrationFromDevice()
            info["calibracion_rc"] = rc_cal
            if rc_cal != 0:
                print("AVISO: calibracion no cargada (rc=%s): la energia sera suma de ToT, no keV." % rc_cal)
            rc = cl.startMeasurement(TIEMPO_FRAME, dur, clog)
            info["start_rc"] = rc
            if rc != 0:
                raise RuntimeError("startMeasurement devolvio %s" % rc)
            while cl.isRunning():
                time.sleep(0.2)
            ok = True
        except Exception:
            err = traceback.format_exc()
            print(err); meta["errores"].append(err); info["error"] = True
        info["fin"] = ahora()
        info["clusters"] = estado["nparte"]
        info["frames"] = estado["nfr"] - n_frames_prev
        meta["partes"].append(info)
        meta["clusters_total"] = estado["n"]
        meta["frames_total"] = estado["nfr"]
        guardar_meta()
        os.fsync(csv_f.fileno())
        if ok:
            fallos = 0
            estado["offset"] += int(round(dur / TIEMPO_FRAME))
            print("Parte %d lista | clusteres parte: %d | total: %d | fotogramas: %d | quedan %d s" % (
                estado["parte"], estado["nparte"], estado["n"], estado["nfr"],
                max(0, int(fin_total - time.time()))))
            if estado["parte"] == 1 and estado["nparte"] == 0 and dur >= 60:
                print("AVISO: 0 clusteres en la primera parte. Esperaba unos %d. Revisa el detector." % int(dur * 0.12))
        else:
            fallos += 1
            print("Fallo %d/5. Reintento en 5 s..." % fallos)
            time.sleep(5)
finally:
    meta["fin"] = ahora()
    meta["clusters_total"] = estado["n"]
    meta["frames_total"] = estado["nfr"]
    guardar_meta()
    for f in (csv_f, fr_f):
        try:
            f.flush(); os.fsync(f.fileno()); f.close()
        except Exception:
            pass
    print("TERMINADO. Clusteres: %d, fotogramas: %d. Carpeta: %s" % (estado["n"], estado["nfr"], CARPETA))
