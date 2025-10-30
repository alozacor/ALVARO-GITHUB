Attribute VB_Name = "ExportarHojaAPDF"
Option Explicit

' Exporta una hoja específica del libro a PDF utilizando los parámetros
' definidos al inicio del procedimiento. Ajusta el nombre de la hoja y el
' nombre de archivo según tus necesidades.
Public Sub ExportarHojaAPDF()
    Const NOMBRE_HOJA As String = "Hoja1"
    Const NOMBRE_ARCHIVO As String = "Hoja1.pdf"
    Const AJUSTAR_ANCHO As Boolean = True
    Const AJUSTAR_ALTO As Boolean = False
    Const MOSTRAR_MENSAJE As Boolean = True

    Dim rutaDestino As String
    Dim hojaDestino As Worksheet
    Dim rutaArchivo As String

    On Error GoTo ManejarError

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    rutaDestino = ObtenerRutaDestino()
    Set hojaDestino = ThisWorkbook.Worksheets(NOMBRE_HOJA)

    ConfigurarAjustePagina hojaDestino, AJUSTAR_ANCHO, AJUSTAR_ALTO

    rutaArchivo = ConstruirRutaArchivo(rutaDestino, NOMBRE_ARCHIVO)

    hojaDestino.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=rutaArchivo, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=False

    If MOSTRAR_MENSAJE Then
        MsgBox "El archivo se exportó correctamente a:" & vbCrLf & rutaArchivo, _
               vbInformation + vbOKOnly, "Exportación a PDF"
    End If

Limpiar:
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Exit Sub

ManejarError:
    MsgBox "No fue posible exportar la hoja a PDF:" & vbCrLf & Err.Description, _
           vbCritical + vbOKOnly, "Exportación a PDF"
    Resume Limpiar
End Sub

' Determina la ruta destino donde se guardará el PDF. Si el libro no está
' guardado en disco, utiliza la carpeta Documentos del usuario.
Private Function ObtenerRutaDestino() As String
    Dim ruta As String

    ruta = ThisWorkbook.Path
    If Len(ruta) = 0 Then
        ruta = Environ$("USERPROFILE") & "\Documents"
    End If

    If Right$(ruta, 1) = "\" Then
        ruta = Left$(ruta, Len(ruta) - 1)
    End If

    ObtenerRutaDestino = ruta
End Function

' Combina la ruta y el nombre del archivo, garantizando que tenga extensión PDF.
Private Function ConstruirRutaArchivo(ByVal rutaDestino As String, _
                                      ByVal nombreArchivo As String) As String
    Dim ruta As String

    If InStr(1, nombreArchivo, ".", vbTextCompare) = 0 Then
        nombreArchivo = nombreArchivo & ".pdf"
    End If

    ruta = rutaDestino & "\" & nombreArchivo
    ConstruirRutaArchivo = ruta
End Function

' Configura los parámetros de ajuste a página antes de imprimir la hoja en PDF.
Private Sub ConfigurarAjustePagina(ByVal hojaDestino As Worksheet, _
                                   ByVal ajustarAncho As Boolean, _
                                   ByVal ajustarAlto As Boolean)
    With hojaDestino.PageSetup
        .Zoom = False

        If ajustarAncho Then
            .FitToPagesWide = 1
        Else
            .FitToPagesWide = False
        End If

        If ajustarAlto Then
            .FitToPagesTall = 1
        Else
            .FitToPagesTall = False
        End If
    End With
End Sub
