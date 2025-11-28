Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Spreadsheet

Public Class Test_Quest

    Private intLevel As Integer

    Private glbl_opcionesActual(,) As String
    Private glbl_preguntasActual() As String
    Private glbl_respuestasActual() As String


    Public Sub Main()

        Dim charReintentar As Char = "R"

        showInitialDialog()
        Console.Clear()

        While charReintentar.ToString.ToUpper.Equals("R")

            intLevel = selectLevel()
            Console.Clear()

            setPreguntas(intLevel)

            doTest()

            charReintentar = wishRetry()

        End While

        Console.WriteLine($"HASTA LA PRÓXIMA!")


    End Sub

    Private Function wishRetry() As Char
        Console.WriteLine("")
        Console.WriteLine("          Reintentar [R]           ")

        Dim startKey As ConsoleKeyInfo = Console.ReadKey()

        Return startKey.KeyChar

    End Function

    Private Sub doTest()

        Dim intNumAciertos As Integer = 0

        For intIndex As Integer = 0 To glbl_preguntasActual.Length - 1

            Console.WriteLine($"Pregunta Nº {intIndex + 1}: {glbl_preguntasActual(intIndex)}")

            Console.WriteLine($"Escriba Respuesta: ")
            Dim strRespuestaUsuario As String = Console.ReadLine()

            If strRespuestaUsuario.ToUpper.Trim.Equals(glbl_respuestasActual(intIndex).ToUpper.Trim) Then
                Console.WriteLine($"ENHORABUENA ES CORRECTO!")
                intNumAciertos += 1
            Else
                Console.WriteLine($"RESPUESTA INCORRECTA!")
                Console.WriteLine($"~La respuesta era: {glbl_respuestasActual(intIndex)}~")
            End If

            Console.WriteLine("")
        Next

        Console.WriteLine($"---FIN----")

        Console.WriteLine($"Aciertos({intNumAciertos}/{glbl_preguntasActual.Length})")


    End Sub

    Private Sub setPreguntas(intLevel As Integer)

        Select Case intLevel
            Case 1 : glbl_opcionesActual = DatosPreguntas.opcionesNivel1
            Case 2 : glbl_opcionesActual = DatosPreguntas.opcionesNivel2
            Case 3 : glbl_opcionesActual = DatosPreguntas.opcionesNivel3
            Case 4 : glbl_opcionesActual = DatosPreguntas.opcionesNivel4
            Case 5 : glbl_opcionesActual = DatosPreguntas.opcionesNivel5
        End Select

        Select Case intLevel
            Case 1 : glbl_preguntasActual = DatosPreguntas.preguntasNivel1
            Case 2 : glbl_preguntasActual = DatosPreguntas.preguntasNivel2
            Case 3 : glbl_preguntasActual = DatosPreguntas.preguntasNivel3
            Case 4 : glbl_preguntasActual = DatosPreguntas.preguntasNivel4
            Case 5 : glbl_preguntasActual = DatosPreguntas.preguntasNivel5
        End Select

        Select Case intLevel
            Case 1 : glbl_respuestasActual = DatosPreguntas.respuestasNivel1
            Case 2 : glbl_respuestasActual = DatosPreguntas.respuestasNivel2
            Case 3 : glbl_respuestasActual = DatosPreguntas.respuestasNivel3
            Case 4 : glbl_respuestasActual = DatosPreguntas.respuestasNivel4
            Case 5 : glbl_respuestasActual = DatosPreguntas.respuestasNivel5
        End Select

    End Sub

#Region "Funciones"
    Public Sub showInitialDialog()
        Console.WriteLine(" --------- BIENVENIDO ----------- ")
        Console.WriteLine("|                                |")
        Console.WriteLine("|          Iniciar [P]           |")
        Console.WriteLine("|                                |")
        Console.WriteLine(" -------------------------------- " & vbNewLine)

        Dim startKey As ConsoleKeyInfo = Console.ReadKey()

        If startKey.KeyChar.ToString.ToUpper.Equals("P"c) Then
            Console.Clear()
        Else
            Console.WriteLine(vbNewLine & "NO SE HA SELECCIONADO TECLA CORRECTA - ESCRIBA 'P' PARA PODER CONTINUAR")
            showInitialDialog()
        End If

    End Sub

    Private Function selectLevel() As Integer
        Console.WriteLine("")
        Console.WriteLine("Elija nivel de preguntas (1-5):")

        Dim strLevelUser As String = Console.ReadLine()

        If Not IsNumeric(strLevelUser) Then
            Console.Clear()
            Console.WriteLine("Debe escribir un número!")
            Return selectLevel()
        End If

        Dim nivel As Integer = CInt(strLevelUser)

        If nivel < 1 Or nivel > 5 Then
            Console.Clear()
            Console.WriteLine("Debe escribir un número del 1 al 5!")
            Return selectLevel()
        End If

        Return nivel
    End Function

#End Region

End Class

Module DatosPreguntas


    ' ================= NIVEL 1 =================
    Public ReadOnly preguntasNivel1() As String = {
        "¿Capital de España?",
        "¿3 + 4?",
        "¿Color al mezclar rojo y azul?",
        "Animal terrestre más rápido?",
        "¿Cuántas patas tiene una araña?"
    }

    Public ReadOnly opcionesNivel1(,) As String = {
        {"Madrid", "Barcelona", "Sevilla"},
        {"5", "7", "9"},
        {"Verde", "Amarillo", "Morado"},
        {"Gato", "Guepardo", "Caballo"},
        {"6", "8", "10"}
    }

    Public ReadOnly respuestasNivel1() As String = {
        "Madrid", "7", "Morado", "Guepardo", "8"
    }



    ' ================= NIVEL 2 =================
    Public ReadOnly preguntasNivel2() As String = {
        "Río más largo del mundo?",
        "15 - 7?",
        "Planeta más cercano al sol?",
        "Gas principal que respiramos?",
        "Instrumento típico de 6 cuerdas?"
    }

    Public ReadOnly opcionesNivel2(,) As String = {
        {"Nilo", "Amazonas", "Yangtsé"},
        {"6", "8", "10"},
        {"Mercurio", "Venus", "Tierra"},
        {"Oxígeno", "Hidrógeno", "CO2"},
        {"Violín", "Guitarra", "Bajo"}
    }

    Public ReadOnly respuestasNivel2() As String = {
        "Amazonas", "8", "Mercurio", "Oxígeno", "Guitarra"
    }



    ' ================= NIVEL 3 =================
    Public ReadOnly preguntasNivel3() As String = {
        "¿Quién pintó La Mona Lisa?",
        "¿Cuál es el océano más grande?",
        "¿Qué tipo de animal es una ballena?",
        "¿Cuántos continentes hay?",
        "¿Idioma oficial de Austria?"
    }

    Public ReadOnly opcionesNivel3(,) As String = {
        {"Van Gogh", "Picasso", "Leonardo da Vinci"},
        {"Atlántico", "Índico", "Pacífico"},
        {"Pez", "Mamífero", "Ave"},
        {"5", "6", "7"},
        {"Alemán", "Francés", "Italiano"}
    }

    Public ReadOnly respuestasNivel3() As String = {
        "Leonardo da Vinci", "Pacífico", "Mamífero", "7", "Alemán"
    }



    ' ================= NIVEL 4 =================
    Public ReadOnly preguntasNivel4() As String = {
        "¿En qué año empezó la Segunda Guerra Mundial?",
        "¿Capital de Canadá?",
        "¿Partícula con carga negativa?",
        "Elemento más abundante del universo?",
        "¿Quién escribió '1984'?"
    }

    Public ReadOnly opcionesNivel4(,) As String = {
        {"1939", "1942", "1914"},
        {"Toronto", "Ottawa", "Vancouver"},
        {"Protón", "Electrón", "Neutrón"},
        {"Oxígeno", "Hidrógeno", "Carbono"},
        {"George Orwell", "Aldous Huxley", "Ray Bradbury"}
    }

    Public ReadOnly respuestasNivel4() As String = {
        "1939", "Ottawa", "Electrón", "Hidrógeno", "George Orwell"
    }



    ' ================= NIVEL 5 =================
    Public ReadOnly preguntasNivel5() As String = {
        "Distancia media Tierra–Sol?",
        "Ciencia que estudia los fósiles?",
        "Fórmula química del agua?",
        "¿Qué país inventó la pólvora?",
        "Creador del teorema a² + b² = c²?"
    }

    Public ReadOnly opcionesNivel5(,) As String = {
        {"150 millones km", "75 millones km", "300 millones km"},
        {"Biología", "Paleontología", "Geología"},
        {"H2O", "CO2", "O2"},
        {"India", "China", "Japón"},
        {"Pitágoras", "Descartes", "Euclides"}
    }

    Public ReadOnly respuestasNivel5() As String = {
        "150 millones km", "Paleontología", "H2O", "China", "Pitágoras"
    }



End Module
