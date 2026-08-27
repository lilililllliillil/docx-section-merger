#!/usr/bin/env bash
# Maven launcher that works in the git-bash sandbox where MSYS_NO_PATHCONV=1
# is the default. The stock `mvn` shell script computes a unix-style
# /d/... MAVEN_HOME, and without MSYS path conversion the native Windows
# `java` cannot resolve that path -> "Could not find or load main class
# org.codehaus.plexus.classworlds.launcher.Launcher".
#
# We bypass the shell script entirely and invoke the classworlds launcher
# directly with Windows-native D:/... paths, which MSYS leaves untouched.
#
# 需要设置（或用环境变量提供）：MVN_HOME（Maven 安装目录）、JAVA_HOME（JDK 目录）。
set -e

MVN_HOME="${MVN_HOME:-}"
JAVA_HOME="${JAVA_HOME:-}"
if [ -z "$MVN_HOME" ] || [ -z "$JAVA_HOME" ]; then
  echo "错误：请设置 MVN_HOME（Maven 安装目录）与 JAVA_HOME（JDK 目录）" >&2
  exit 1
fi
JAVA="$JAVA_HOME/bin/java"
BOOT="$MVN_HOME/boot/plexus-classworlds-2.9.0.jar"

# Project base dir defaults to CWD; allow override via MAVEN_PROJECTBASEDIR.
PROJ_DIR="${MAVEN_PROJECTBASEDIR:-$(pwd)}"

exec "$JAVA" \
  -classpath "$BOOT" \
  "-Dclassworlds.conf=$MVN_HOME/bin/m2.conf" \
  "-Dmaven.home=$MVN_HOME" \
  "-Dmaven.multiModuleProjectDirectory=$PROJ_DIR" \
  org.codehaus.plexus.classworlds.launcher.Launcher "$@"
