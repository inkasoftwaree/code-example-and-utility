Attribute VB_Name = "Snow_Module"
'=======================================
' Real Snow in Visual Basic!
'
' This code is free to use for any purpose,
' you should keep the original copyright:
'
' Copyright (C) 2003 Free Code
' http://www.emu8086.com/vb/
'
' For comments: info@emu8086.com
'=======================================

Option Explicit

Type xParticle
    X As Integer
    Y As Integer
    oldX As Integer
    oldY As Integer
    iStopped As Integer
End Type

Public Const MAXP = 400

Public Const PSIZE = 1

Public Snow(0 To MAXP) As xParticle
