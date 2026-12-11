VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRegime2027DTO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' ==============================================================================
' Módulo de Classe: clsRegime2027DTO                               [spec-015]
' Camada: Domain DTO (PURA - pronta para DLL)
' Finalidade: Linha de Regimes_Vigencia que cobre a data de vigência (nível 1
'             da pinça): período e alíquotas de referência, em fração.
' ==============================================================================
Option Explicit

Public InicioVigencia As Date
Public FimVigencia As Date          ' só vale se TemFim
Public TemFim As Boolean            ' False = sem data final
Public AliquotaCBS As Double
Public AliquotaIBSUF As Double
Public AliquotaIBSMun As Double
