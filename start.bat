@echo off
chcp 65001 > nul
title Start Al-Jawf Agrico Platform
echo Starting Al-Jawf Agricultural Platform (MVP)...
start "" http://localhost:3000
npm start
