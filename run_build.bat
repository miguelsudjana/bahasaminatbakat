@echo off
set "JAVA_HOME=c:\Program Files\Android\Android Studio\jbr"
cd android
call gradlew.bat assembleDebug
