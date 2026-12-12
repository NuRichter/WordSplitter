#!/bin/sh
# Builds WordSplitter.apk with the Android SDK alone: no Gradle, no libraries.
#
#   sh android/build.sh PAGE.html OUT.apk
#
# Needs ANDROID_HOME (build tools and platform 36) and a JDK. The APK is signed
# with ANDROID_KEYSTORE, ANDROID_KEYSTORE_PASSWORD and ANDROID_KEY_ALIAS. Without
# them a new key is made, and such an APK cannot update one signed before.
set -eu
page=$(realpath "$1")
out=$(realpath -m "$2")
cd "$(dirname "$0")"
version=$(sed -n 's/^version = "\(.*\)"/\1/p' ../Cargo.toml)
# 3.0.0 becomes 30000, 3.10.2 becomes 31002.
code=$(echo "$version" | awk -F. '{ print $1 * 10000 + $2 * 100 + $3 }')
platform=$ANDROID_HOME/platforms/android-36/android.jar
tools=$(ls -d "$ANDROID_HOME"/build-tools/36.* | sort -V | tail -n 1)
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT

mkdir -p "$work/assets" "$work/gen" "$work/classes" "$work/dex"
cp "$page" "$work/assets/index.html"
"$tools/aapt2" compile --dir res -o "$work/res.zip"
"$tools/aapt2" link -o "$work/unsigned.apk" -I "$platform" \
    --manifest AndroidManifest.xml -A "$work/assets" --java "$work/gen" \
    --min-sdk-version 26 --target-sdk-version 34 \
    --version-code "$code" --version-name "$version" "$work/res.zip"
javac -source 8 -target 8 -Xlint:-options -encoding UTF-8 \
    -bootclasspath "$platform" -d "$work/classes" \
    $(find src "$work/gen" -name '*.java')
"$tools/d8" --release --min-api 26 --lib "$platform" --output "$work/dex" \
    $(find "$work/classes" -name '*.class')
(cd "$work/dex" && zip -q -X "$work/unsigned.apk" classes.dex)
"$tools/zipalign" -f -p 4 "$work/unsigned.apk" "$work/aligned.apk"

if [ -z "${ANDROID_KEYSTORE:-}" ]; then
    echo "warning: no ANDROID_KEYSTORE, signing with a new key" >&2
    ANDROID_KEYSTORE=$work/new.jks
    ANDROID_KEYSTORE_PASSWORD=$(od -An -N16 -tx1 /dev/urandom | tr -d ' \n')
    ANDROID_KEY_ALIAS=wordsplitter
    keytool -genkeypair -keystore "$ANDROID_KEYSTORE" -alias "$ANDROID_KEY_ALIAS" \
        -keyalg RSA -keysize 3072 -validity 10000 -dname "CN=WordSplitter" \
        -storepass "$ANDROID_KEYSTORE_PASSWORD" -keypass "$ANDROID_KEYSTORE_PASSWORD"
fi
export ANDROID_KEYSTORE_PASSWORD
"$tools/apksigner" sign --ks "$ANDROID_KEYSTORE" --ks-key-alias "${ANDROID_KEY_ALIAS:-wordsplitter}" \
    --ks-pass env:ANDROID_KEYSTORE_PASSWORD --key-pass env:ANDROID_KEYSTORE_PASSWORD \
    --out "$out" "$work/aligned.apk"
"$tools/apksigner" verify "$out"
"$tools/aapt2" dump badging "$out" | head -n 3
