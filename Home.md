     Private Sub CopyDirectory(ByVal sourcePath As String, ByVal destPath As String)
        

     Dim file__1 As String = ""

        Try
            'check to make sure destination location exists.  If it does not then create it
            If Not Directory.Exists(destPath) Then

                Directory.CreateDirectory(destPath)
            End If

            'lop through each file in the source location
            For Each file__1 In Directory.GetFiles(Path.GetDirectoryName(sourcePath))
                Dim dest As String = Path.Combine(destPath, Path.GetFileName(file__1))
                'If the file already exists in the destination location then we first delete it
                If File.Exists(dest) Then
                    File.Delete(dest)

                End If
                'copy the file from the source to the destination
                File.Copy(file__1, dest)
            Next
        Catch ex As Exception
            MessageBox.Show("An error occurred while attempting to copy stored procedures." & vbCrLf & ex.Message, gmsgboxCaption, MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub