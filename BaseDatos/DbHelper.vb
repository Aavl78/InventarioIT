Imports System.Data
Imports System.Data.SqlClient
Imports System.Configuration ' Necesario para ConfigurationManager

Public Class DataBaseHelper

    ' La cadena de conexión se obtiene del archivo web.config
    Public ReadOnly ConectionString As String = ConfigurationManager.ConnectionStrings("II-46ConnectionString").ConnectionString

    'Metodos para CRUD de Empleados
    Public Function CreateEmpleado(empleado As Empleado) As Boolean
        Try
            Dim sql As String = "INSERT INTO inventarios.dbo.Empleados (Nombre, PrimerApellido, SegundoApellido, Correo, Telefono, IdDepartamento) " &
                        "VALUES(@Nombre, @PrimerApellido, @SegundoApellido, @Correo, @Telefono, @IdDepartamento)"

            Dim parametros As New List(Of SqlParameter) From {
            New SqlParameter("@Nombre", empleado.Nombre),
            New SqlParameter("@PrimerApellido", empleado.PrimerApellido),
            New SqlParameter("@SegundoApellido", empleado.SegundoApellido),
            New SqlParameter("@Correo", empleado.Correo),
            New SqlParameter("@Telefono", empleado.Telefono),
            New SqlParameter("@IdDepartamento", empleado.IdDepartamento)
        }

            Using connection As New SqlConnection(ConectionString)
                Using command As New SqlCommand(sql, connection)
                    command.Parameters.AddRange(parametros.ToArray())
                    connection.Open()
                    command.ExecuteNonQuery()
                End Using
            End Using
            Return True
        Catch ex As Exception
            'Se realiza el control de errores en el form

            Return False
        End Try
    End Function

    Public Function UpdateEmpleado(empleado As Empleado) As Boolean
        Try
            Dim sql As String = "UPDATE inventarios.dbo.Empleados SET Nombre = @Nombre, PrimerApellido = @PrimerApellido, SegundoApellido = @SegundoApellido, Correo = @Correo, Telefono = @Telefono, IdDepartamento = @IdDepartamento " &
                            "WHERE IdEmpleado = @IdEmpleado"

            Dim Parametros As New List(Of SqlParameter) From {
            New SqlParameter("@IdEmpleado", empleado.IdEmpleado),
            New SqlParameter("@Nombre", empleado.Nombre),
            New SqlParameter("@PrimerApellido", empleado.PrimerApellido),
            New SqlParameter("@SegundoApellido", empleado.SegundoApellido),
            New SqlParameter("@Correo", empleado.Correo),
            New SqlParameter("@Telefono", empleado.Telefono),
            New SqlParameter("@IdDepartamento", empleado.IdDepartamento)
        }

            Using connetion As New SqlConnection(ConectionString)
                Using Command As New SqlCommand(sql, connetion)
                    Command.Parameters.AddRange(Parametros.ToArray())
                    connetion.Open()
                    Return Command.ExecuteNonQuery() > 0
                End Using
            End Using
        Catch ex As Exception
            'Se realiza el control de errores en el form
            Return False
        End Try
    End Function

    Public Function DeleteEmpleado(id As Integer) As Boolean
        Try
            Dim sql As String = "DELETE FROM inventarios.dbo.Empleados WHERE IdEmpleado = @Id"
            Dim parametros As New List(Of SqlParameter) From {
            New SqlParameter("@Id", id)
        }

            Using Connetion As New SqlConnection(ConectionString)
                Using command As New SqlCommand(sql, Connetion)
                    command.Parameters.AddRange(parametros.ToArray)
                    Connetion.Open()
                    Return command.ExecuteNonQuery() > 0
                End Using
            End Using
        Catch ex As Exception
            'Se realiza el control de errores en el form
            Return False
        End Try
    End Function


    'Metodos para CRUD de ArticulosIT

    Public Function SelectAllEmpleados() As DataTable
        Dim dt As New DataTable()
        ' El alias E para Empleados y D para Departamentos en caso de JOIN, aunque aquí es un SELECT simple.
        Dim sql As String = "SELECT IdEmpleado, " &
                        "Nombre + ' ' + PrimerApellido + ' ' + SegundoApellido AS NombreCompleto, " &
                        "Correo, IdDepartamento " &
                        "FROM inventarios.dbo.Empleados ORDER BY PrimerApellido"

        Try
            Using connection As New SqlConnection(ConectionString)
                Using command As New SqlCommand(sql, connection)
                    Using adapter As New SqlDataAdapter(command)
                        adapter.Fill(dt)
                    End Using
                End Using
            End Using
        Catch ex As Exception
            'Se realiza el control de errores en el form
        End Try
        Return dt
    End Function

    ' Obtiene todos los artículos asignados a un empleado por su ID.
    ' Este es el inventario de la persona seleccionada.
    Public Function SelectArticulosByEmpleado(idEmpleado As Integer) As DataTable
        Dim dt As New DataTable()
        Dim sql As String = "SELECT IdArticulo, TipoArticulo, Marca, NumeroSerie, Descripcion " &
                            "FROM inventarios.dbo.ArticulosIT " &
                            "WHERE IdEmpleado = @IdEmpleadoParam"

        Try
            Using connection As New SqlConnection(ConectionString)
                Using command As New SqlCommand(sql, connection)
                    ' Agregar el parámetro para la cláusula WHERE
                    command.Parameters.AddWithValue("@IdEmpleadoParam", idEmpleado)

                    Using adapter As New SqlDataAdapter(command)
                        adapter.Fill(dt)
                    End Using
                End Using
            End Using
        Catch ex As Exception
            'Se realiza el control de errores en el form
        End Try
        Return dt
    End Function

    ' 3. MÉTODO CLAVE DE REASIGNACIÓN (UPDATE ArticulosIT)
    Public Function ReasignarArticulo(idArticulo As Integer, nuevoIdEmpleado As Integer) As Boolean
        Dim sql As String = "UPDATE inventarios.dbo.ArticulosIT SET IdEmpleado = @NuevoIdEmpleado " &
                            "WHERE IdArticulo = @IdArticuloParam"

        Try
            Dim parametros As New List(Of SqlParameter) From {
                New SqlParameter("@NuevoIdEmpleado", nuevoIdEmpleado),
                New SqlParameter("@IdArticuloParam", idArticulo)
            }

            Using connection As New SqlConnection(ConectionString)
                Using command As New SqlCommand(sql, connection)
                    command.Parameters.AddRange(parametros.ToArray())
                    connection.Open()

                    ' Si ExecuteNonQuery devuelve más de 0 filas afectadas, la operación fue exitosa.
                    Return command.ExecuteNonQuery() > 0
                End Using
            End Using
        Catch ex As Exception
            ' Manejo de errores.
            Return False
        End Try
    End Function

    ' Obtiene una lista de todos los departamentos.

    Public Function SelectAllDepartamentos() As DataTable
        Dim dt As New DataTable()
        ' Seleccionamos el ID y el Nombre del Departamento
        Dim sql As String = "SELECT IdDepartamento, NombreDepartamento FROM inventarios.dbo.Departamentos ORDER BY NombreDepartamento"

        Try
            Using connection As New SqlConnection(ConectionString)
                Using command As New SqlCommand(sql, connection)
                    Using adapter As New SqlDataAdapter(command)
                        adapter.Fill(dt)
                    End Using
                End Using
            End Using
        Catch ex As Exception
            'Se realiza el control de errores en el form
        End Try
        Return dt
    End Function

End Class
