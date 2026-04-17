Imports Microsoft.VisualBasic
Imports System.IO
Imports System.Drawing
Imports System.Drawing.Imaging
Imports System.Runtime.InteropServices


Public Class LabelSizing
    'Dim objLog As New WriteLog()
    Public printstr As String
    Public Function SaveLabelSizing(ByVal imagedata As String, LabelSize As String, imgType As String, carrier As String) As String

        Dim str As String = ""
        Dim imgHight As Integer
        Dim base64byte() As Byte = Convert.FromBase64String(imagedata)
        Dim stream As New MemoryStream(base64byte)
        Try
            Try
                Dim lblsrry() As String = LabelSize.ToUpper.Split("X")
                imgHight = Val(lblsrry(1))
            Catch ex As Exception

            End Try
            Dim bmpOriginal As New Bitmap(1, 1, System.Drawing.Imaging.PixelFormat.Format16bppRgb565)

            'bmpOriginal.SetResolution(96.0F, 96.0F)
            Dim bm As Image = Image.FromStream(stream)
            If carrier.ToUpper.StartsWith("UPS") Then
                bmpOriginal.RotateFlip(RotateFlipType.Rotate90FlipNone)
                Try
                    If imgHight <= 0 Then
                        bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(bm.Width, bm.Height))
                        ' Bitmap newBmp = new Bitmap(SAVE_RES_X, SAVE_RES_Y, System.Drawing.Imaging.PixelFormat.Format48bppRgb)
                    Else
                        bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(imgHight * 200, bm.Height))
                    End If
                Catch ex As Exception
                    bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(bm.Width, bm.Height))
                End Try
            Else
                Try
                    If imgHight <= 0 Then
                        bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(bm.Width, bm.Height))
                        ' Bitmap newBmp = new Bitmap(SAVE_RES_X, SAVE_RES_Y, System.Drawing.Imaging.PixelFormat.Format48bppRgb)
                    Else
                        bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(bm.Width, imgHight * 200))
                    End If
                Catch ex As Exception
                    bmpOriginal = New System.Drawing.Bitmap(bmpOriginal, New Size(bm.Width, bm.Height))
                End Try
            End If


            Dim MyGraphics As Graphics = Nothing
            MyGraphics = Graphics.FromImage(bmpOriginal)
            MyGraphics.Clear(Color.White)
            Dim ms_Final As New MemoryStream
            If File.Exists(printstr) Then
                File.Delete(printstr)
            End If
            If imgType.ToUpper.EndsWith("BMP") Then
                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Bmp)
                'bm.Save(printstr, System.Drawing.Imaging.ImageFormat.Bmp)
                MyGraphics.DrawImage(bm, 0, 1, bmpOriginal.Width, bmpOriginal.Height)
                bmpOriginal.Save(printstr, System.Drawing.Imaging.ImageFormat.Bmp)
            ElseIf imgType.ToUpper.EndsWith("PNG") Then
                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Png)
                'bm.Save(printstr, System.Drawing.Imaging.ImageFormat.Png)
                MyGraphics.DrawImage(bm, 0, 1, bmpOriginal.Width, bmpOriginal.Height)
                bmpOriginal.Save(printstr, System.Drawing.Imaging.ImageFormat.Png)
            ElseIf imgType.ToUpper.EndsWith("JPG") Or imgType.ToUpper.EndsWith("JPEG") Then
                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Jpeg)
                'bm.Save(printstr, System.Drawing.Imaging.ImageFormat.Jpeg)
                MyGraphics.DrawImage(bm, 0, 1, bmpOriginal.Width, bmpOriginal.Height)
                bmpOriginal.Save(printstr, System.Drawing.Imaging.ImageFormat.Jpeg)
            ElseIf imgType.ToUpper.EndsWith("GIF") Then
                bm.Save(ms_Final, System.Drawing.Imaging.ImageFormat.Gif)
                MyGraphics.DrawImage(bm, 0, 0, bmpOriginal.Width, bmpOriginal.Height)
                'Dim parameters As EncoderParameters = New EncoderParameters(1)
                'parameters.Param(0) = New EncoderParameter(Encoder.ColorDepth, 8)
                ' bmpOriginal = BitmapTo1Bpp(bmpOriginal)
                bmpOriginal.Save(printstr, System.Drawing.Imaging.ImageFormat.Gif)

            End If
            MyGraphics.Flush()
            bm.Dispose()
            Try
                Dim bm1 As Image = Image.FromFile(printstr)
                Dim ms_Final1 As New MemoryStream

                bm1.Save(ms_Final1, System.Drawing.Imaging.ImageFormat.Gif)

                Dim finalImageBytes() As Byte = ms_Final1.ToArray
                Dim finalImage_base64 As String = Convert.ToBase64String(finalImageBytes)
                Return finalImage_base64
            Catch ex As Exception
                'objLog.Log("LabelSizing" & ex.Message)
            End Try
        Catch ex As Exception
            'objLog.Log("LabelSizing" & ex.Message)
        End Try
    End Function


    Public Function BitmapTo1Bpp(ByVal img As Bitmap) As Bitmap
        Dim w As Integer = img.Width
        Dim h As Integer = img.Height
        Dim bmp As Bitmap = New Bitmap(w, h, PixelFormat.Format1bppIndexed)
        Dim data As BitmapData = bmp.LockBits(New Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format1bppIndexed)
        Dim scan() As Byte = New Byte((((w + 7) _
                    / 8)) - 1) {}
        Dim y As Integer = 0
        Do While (y < h)
            Dim x As Integer = 0
            Do While (x < w)
                If ((x Mod 8) _
                            = 0) Then
                    scan((x / 8)) = 0
                End If

                Dim c As Color = img.GetPixel(x, y)
                If (c.GetBrightness >= 0.5) Then
                    scan((x / 8)) = (scan((x / 8)) Or CType((128 _
                                + (x Mod 8)), Byte))
                End If

                x = (x + 1)
            Loop

            Marshal.Copy(scan, 0, CType((CType(data.Scan0, Long) _
                            + (data.Stride * y)), IntPtr), scan.Length)
            y = (y + 1)
        Loop

        bmp.UnlockBits(data)
        Return bmp
    End Function

End Class
