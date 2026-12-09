@echo off
rem MdC Studio en MODO RED: otros equipos de la red local o VPN entran con usuario y contrasena.
rem La primera vez pide crear un usuario. Este PC debe quedar encendido mientras el equipo trabaja.
call "%~dp0iniciar.bat" --red %*
