#!/bin/bash
# ###########################################################################################
# GOOGLE PLAY'S SCREENSHOTS, taken in emulators made for them and deleted afterwards:
#
#   tools/store-screenshots/android.sh phone       # 1440 x 2560, 8 pages -> pictures/plain/phone, then captioned -> pictures/phone
#   tools/store-screenshots/android.sh tablet      # 1440 x 2560, the same 8 pages -> pictures/tablet
#   tools/store-screenshots/android.sh foldable    # 1:1, 4:3 and 10:16, one page each -> pictures/foldable
#
# in store/google-play/. The sizes are Google's (2026-12-29): 9:16 for phones and tablets, and the
# three a foldable must be shown in. An emulator's screen is made in that size, as "adb shell wm
# size" only scales what the phone draws. Only the phone's get a caption: on a large screen Google
# wants no text that is not the app's own.
#
# It needs a Debug build of the app, which opens the page named in CRT_START and sends no
# statistics (CLAUDE.md, "Android"). The status bar says 9:41 with a full battery, by Android's own
# demo mode. About 5 minutes each, the foldable 7; all three can run side by side. Look at every
# picture afterwards: one taken while a page still loads says "Loading...". Stopped halfway, or on an
# error, it still takes its emulator and its own files away.
# ###########################################################################################
cd "$(dirname "$0")/../.." || exit 1
export ANDROID_HOME=${ANDROID_HOME:-$HOME/Library/Android/sdk} JAVA_HOME=${JAVA_HOME:-$HOME/Library/Android/jdk}
adb="$ANDROID_HOME/platform-tools/adb"
avdmanager=$(ls "$ANDROID_HOME"/cmdline-tools/*/bin/avdmanager | head -1)
app=dk.classic_repair_toolbox.crt
apk=src/CRT.Mobile.Android/bin/Debug/net10.0-android/android-arm64/$app-Signed.apk
pictures=store/google-play/pictures
work=$(mktemp -d)
made="" running=""   # the emulator made now, and its process

tidy() {
    if [ -n "$running" ]; then
        "$adb" -s "$serial" emu kill > /dev/null 2>&1 || kill "$running" 2> /dev/null
        wait "$running" 2> /dev/null
    fi
    [ -n "$made" ] && "$avdmanager" delete avd -n "$made" > /dev/null
    made="" running=""
}

trap 'tidy; rm -rf "$work"' EXIT
trap 'exit 130' INT TERM
[ -f "$apk" ] || { echo "no Debug build: dotnet build src/CRT.Mobile.Android/CRT.Mobile.Android.csproj -p:RuntimeIdentifier=android-arm64"; exit 1; }

demo() { "$adb" -s "$serial" shell am broadcast -a com.android.systemui.demo "$@" > /dev/null; }

bar() {
    demo -e command enter
    demo -e command clock -e hhmm 0941
    demo -e command battery -e level 100 -e plugged false
    demo -e command network -e wifi show -e level 4 -e fully true
    demo -e command network -e mobile hide
    demo -e command notifications -e visible false
}

# What the phone remembers, as its settings.json (a Debug build's folder can be written with run-as).
settings() {
    echo "$1" > "$work/$serial.json"
    "$adb" -s "$serial" push "$work/$serial.json" /data/local/tmp/settings.json > /dev/null
    "$adb" -s "$serial" shell "am force-stop $app; run-as $app mkdir -p files/CRT-Mobile; run-as $app cp /data/local/tmp/settings.json files/CRT-Mobile/settings.json"
}

# open <seconds to wait> [CRT_START] - counted from when the start screen is gone (AndroidStartScreen's windows, by their
# name): counted from the command, or from when Android says the app is on the screen (-W), a slow start left a picture
# of it. Gone is only said of a list of windows that came and has the app's own: no answer from the emulator, or an app
# that ended as it started, has no start screen in it either, and left a picture of something else.
open() {
    if [ -n "$2" ]; then
        "$adb" -s "$serial" shell "am start -S -W -n $app/.MainActivity --es CRT_START '$2'" > /dev/null
    else
        "$adb" -s "$serial" shell am start -S -W -n $app/.MainActivity > /dev/null
    fi
    local gone="" windows
    for _ in $(seq 1 200); do   # a minute and more: a new emulator's first start is slow
        if windows=$("$adb" -s "$serial" shell dumpsys window windows); then
            case $windows in
                *"CRT start screen"*) ;;
                *" $app/$app.MainActivity}"*) gone=1; break ;;
            esac
        fi
        sleep 0.3
    done
    [ -n "$gone" ] || { echo "$serial: the app did not come, or its start screen did not go - it stays while the emulator's screen is off or locked"; exit 1; }
    sleep "$1"
}

page() {
    local board="Commodore/C64/250407"
    settings '{}'
    case $1 in
        1-component)     settings '{"sheetShare":0.42}'; open 14 "$board|Top (replica)|U7|zoom:3@0.3544,0.5586" ;;
        1-component-square) settings '{"sheetShare":0.42}'; open 14 "$board|Top (replica)|U7|zoom:2.2" ;;
        2-pins-dark)     settings '{"theme":"Dark","sheetShare":0.6}'; open 14 "$board|Board layout|U7|#pins|zoom:3" ;;
        3-baseline)      open 12 "$board|Board layout|U7|2" ;;
        4-traces)        open 14 "$board|Bottom (replica)|net:~{RESET}|zoom:2.4@0.715,0.4" ;;
        5-board)         open 14 "$board" ;;
        6-board-list)    open 10 "Commodore 64" ;;
        7-hardware-list) open 10 ;;
        8-settings)      open 8 "Settings" ;;
        *)               echo "no page $1"; exit 1 ;;
    esac
}

# shoot <port> <Android's device profile> <width> <height> <density> <folder> <page>[=<file name>]...
shoot() {
    local avd=CRT_Store_$1 profile=$2 width=$3 height=$4 density=$5 folder=$6
    serial=emulator-$1
    local port=$1
    shift 6
    made=$avd
    echo no | "$avdmanager" create avd --force -n "$avd" -d "$profile" -k "system-images;android-36;google_apis;arm64-v8a" > /dev/null
    local ini="$HOME/.android/avd/$avd.avd/config.ini"
    for pair in hw.lcd.width=$width hw.lcd.height=$height hw.lcd.density=$density hw.ramSize=4096; do
        sed -i '' -E "/^${pair%%=*} ?=/d" "$ini"
        echo "$pair" >> "$ini"
    done
    "$ANDROID_HOME/emulator/emulator" -avd "$avd" -port "$port" -no-window -no-audio -no-boot-anim -no-snapshot > "$work/$avd.log" 2>&1 &
    running=$!
    local started=""
    for _ in $(seq 1 90); do
        [ "$("$adb" -s "$serial" shell getprop sys.boot_completed 2> /dev/null | tr -d '\r')" = 1 ] && { started=1; break; }
        kill -0 "$running" 2> /dev/null || break   # it gave up by itself
        sleep 2
    done
    [ -n "$started" ] || { echo "$avd: the emulator did not start. The last it said:"; tail -5 "$work/$avd.log"; exit 1; }
    sleep 5
    "$adb" -s "$serial" install -r "$apk" > /dev/null || { echo "$avd: the app was not installed"; exit 1; }
    "$adb" -s "$serial" shell settings put global sysui_demo_allowed 1
    "$adb" -s "$serial" shell cmd overlay enable com.android.internal.systemui.navbar.gestural > /dev/null 2>&1
    # Everything a page shows is fetched once first: the baselines' thumbnails, then the board's KiCad files.
    # Some 15 MB, and a new emulator may have no network for its first minute, so what came is counted.
    settings '{}'
    local came=0
    for _ in 1 2 3 4 5; do
        open 30 "Commodore/C64/250407|Board layout|U7"
        open 30 "Commodore/C64/250407|Top (replica)|U7"
        open 15 "Commodore/C64/250407"
        came=$("$adb" -s "$serial" shell "run-as $app du -sk cache/CRT-Mobile" | grep -oE '^[0-9]+')
        [ "${came:-0}" -gt 13000 ] && break
    done
    [ "${came:-0}" -gt 13000 ] || { echo "$avd: the board's data did not come (${came:-0} kB) - is there a network?"; exit 1; }
    mkdir -p "$folder"
    for each in "$@"; do
        local name=${each%%=*} file=${each##*=}
        page "$name"
        bar
        sleep 1
        "$adb" -s "$serial" exec-out screencap -p > "$folder/$file.png"
        echo "$folder/$file.png"
        # Android remembers the dark mode the app asked for, and starts it so once more: that start is made here.
        [ "$name" = 2-pins-dark ] && { settings '{}'; open 5; }
    done
    tidy
}

case $1 in
    phone)
        shoot 5570 medium_phone 1440 2560 440 $pictures/plain/phone \
            1-component 2-pins-dark 3-baseline 4-traces 5-board 6-board-list 7-hardware-list 8-settings
        swift tools/store-screenshots/flatten.swift $pictures/plain/phone/*.png
        swift tools/store-screenshots/caption.swift $pictures/captions.txt $pictures/plain/phone $pictures/phone 1440 2560 0.05
        ;;
    tablet)
        shoot 5572 medium_tablet 1440 2560 320 $pictures/tablet \
            7-hardware-list=01-hardware-list 6-board-list=02-board-list 5-board=03-board 1-component=04-component \
            2-pins-dark=05-pins-dark 4-traces=06-traces 3-baseline=07-baseline 8-settings=08-settings
        swift tools/store-screenshots/flatten.swift $pictures/tablet/*.png
        ;;
    foldable)
        shoot 5574 medium_tablet 2000 2000 380 $pictures/foldable 1-component-square=01-component-1x1
        shoot 5574 medium_tablet 2160 1620 320 $pictures/foldable 5-board=02-board-4x3
        shoot 5574 medium_phone 1080 1728 340 $pictures/foldable 7-hardware-list=03-hardware-list-10x16
        swift tools/store-screenshots/flatten.swift $pictures/foldable/*.png
        ;;
    *)
        echo "usage: android.sh phone|tablet|foldable"
        exit 1
        ;;
esac
