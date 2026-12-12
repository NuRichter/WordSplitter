#!/bin/sh
# Starts the app in an emulator and waits for the button the script labels:
# its text appears only once the page and the core inside it are running.
set -eu
adb install -r "$1"
adb logcat -c
adb shell am start -W -n io.github.nurichter.wordsplitter/.MainActivity
for _ in $(seq 40); do
    sleep 3
    adb shell uiautomator dump /sdcard/window.xml >/dev/null 2>&1 || continue
    adb pull /sdcard/window.xml window.xml >/dev/null 2>&1 || continue
    if grep -q "Select Word file" window.xml; then
        echo "the app is running"
        exit 0
    fi
done
adb logcat -d | grep -i -E "chromium|wordsplitter|AndroidRuntime" | tail -n 80
exit 1
