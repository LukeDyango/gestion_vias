#!/bin/bash
# Instala el APK en el emulador, lo abre y guarda log + capturas en out/test
set -x
mkdir -p out/test
APK=$(ls out/*.apk | head -1)
adb logcat -c
adb install -r "$APK" > out/test/install.txt 2>&1
adb shell am start -W -n cl.sacyr.gestionvias/.MainActivity > out/test/start.txt 2>&1
for t in 5 20 45 90; do
  sleep $(( t - ${prev:-0} )); prev=$t
  adb exec-out screencap -p > out/test/pantalla_${t}s.png
  adb shell pidof cl.sacyr.gestionvias >> out/test/pid.txt 2>&1 || echo "sin proceso a los ${t}s" >> out/test/pid.txt
done
adb logcat -d > out/test/logcat_completo.txt
grep -E "AndroidRuntime|FATAL|gestionvias|chromium|Console" out/test/logcat_completo.txt > out/test/logcat_app.txt || true
true
