#!/usr/bin/env bash
# SPDX-License-Identifier: MPL-2.0
set -eo pipefail
# Windows runners inherit a large CI environment. Cygwin find -exec ... +
# subtracts this environment twice from ARG_MAX when batching arguments.
for name in $(compgen -e); do
    case "$name" in
        HOME|USER|SHELL|PWD|SHLVL|LOGNAME|TMP*|TEMP|LANG|TERM|COMSPEC|OS|APPDATA|LOCALAPPDATA|ALLUSERSPROFILE|PROCESSOR_*|NUMBER_OF_PROCESSORS|PROGRAM*|Program*|CommonProgram*|SYSTEM*|System*|WINDIR|USER*|HOMEDRIVE|HOMEPATH|COMPUTERNAME|PUBLIC|PATHEXT|PATH|CYGWIN|_) ;;
        # Cygwin's /etc/profile exports read-only shell state (PROFILEREAD).
        *) [[ ${!name@a} == *r* ]] || unset "$name" ;;
    esac
done
export PATH="/opt/lo/bin:/usr/bin:/cygdrive/c/Windows/System32:/cygdrive/c/Windows:/cygdrive/c/Windows/System32/WindowsPowerShell/v1.0:/cygdrive/c/Windows/System32/Wbem"
export COMSPEC='C:\Windows\System32\cmd.exe'
export LANG=C.UTF-8
cd /cygdrive/c/lo
df -h .
env | wc -c
case "$1" in
    configure)
        # A Windows checkout may be owned by the Administrators group.
        for dir in "$PWD" "$PWD/translations" "$PWD/dictionaries"; do
            git config --global --add safe.directory "$dir"
        done
        git rev-parse HEAD
        chmod +x /opt/lo/bin/*.exe
        make --version
        pkgconf-2.4.3.exe --version
        nasm -v
        perl autogen.sh --host=x86_64-pc-cygwin --with-visual-studio=2022 \
            --with-parallelism=4 --enable-pch=full --disable-dependency-tracking \
            --disable-ccache --disable-werror --disable-symbols --disable-optimized \
            --disable-skia --disable-odk --without-dotnet --without-java \
            --enable-python=fully-internal --without-lxml --disable-online-update \
            --disable-firebird-sdbc --disable-mariadb-sdbc --disable-postgresql-sdbc \
            --without-help --with-fonts --with-lang=es --with-myspell-dicts \
            2>&1 | tee configure.buildlog
        ;;
    fetch)
        make -j4 fetch 2>&1 | tee downloads.buildlog || make -j2 fetch 2>&1 | tee -a downloads.buildlog
        ;;
    build)
        make -j4 build 2>&1 | tee compile.buildlog
        for file in soffice.com soffice.bin swriter.exe scalc.exe bootstrap.ini; do
            test -s "instdir/program/$file"
        done
        ;;
    *) exit 2 ;;
esac
df -h .
