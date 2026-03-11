Imports System.Runtime.InteropServices
Imports System.Text

Public Class RawPrinterHelper

    <StructLayout(LayoutKind.Sequential, CharSet:=CharSet.Ansi)>
    Structure DOCINFOA
        <MarshalAs(UnmanagedType.LPStr)>
        Public pDocName As String
        <MarshalAs(UnmanagedType.LPStr)>
        Public pOutputFile As String
        <MarshalAs(UnmanagedType.LPStr)>
        Public pDataType As String
    End Structure

    <DllImport("winspool.Drv", EntryPoint:="OpenPrinterA", SetLastError:=True)>
    Public Shared Function OpenPrinter(szPrinter As String, ByRef hPrinter As IntPtr, pd As IntPtr) As Boolean
    End Function

    <DllImport("winspool.Drv", EntryPoint:="ClosePrinter", SetLastError:=True)>
    Public Shared Function ClosePrinter(hPrinter As IntPtr) As Boolean
    End Function

    <DllImport("winspool.Drv", EntryPoint:="StartDocPrinterA", SetLastError:=True)>
    Public Shared Function StartDocPrinter(hPrinter As IntPtr, level As Integer, ByRef di As DOCINFOA) As Boolean
    End Function

    <DllImport("winspool.Drv", EntryPoint:="EndDocPrinter", SetLastError:=True)>
    Public Shared Function EndDocPrinter(hPrinter As IntPtr) As Boolean
    End Function

    <DllImport("winspool.Drv", EntryPoint:="StartPagePrinter", SetLastError:=True)>
    Public Shared Function StartPagePrinter(hPrinter As IntPtr) As Boolean
    End Function

    <DllImport("winspool.Drv", EntryPoint:="EndPagePrinter", SetLastError:=True)>
    Public Shared Function EndPagePrinter(hPrinter As IntPtr) As Boolean
    End Function

    <DllImport("winspool.Drv", EntryPoint:="WritePrinter", SetLastError:=True)>
    Public Shared Function WritePrinter(hPrinter As IntPtr, pBytes As IntPtr, dwCount As Integer, ByRef dwWritten As Integer) As Boolean
    End Function

    Public Shared Function SendStringToPrinter(printerName As String, data As String) As Boolean
        Dim bytes() As Byte = Encoding.ASCII.GetBytes(data)
        Dim pUnmanagedBytes As IntPtr = Marshal.AllocCoTaskMem(bytes.Length)
        Marshal.Copy(bytes, 0, pUnmanagedBytes, bytes.Length)
        Dim ok = SendBytesToPrinter(printerName, pUnmanagedBytes, bytes.Length)
        Marshal.FreeCoTaskMem(pUnmanagedBytes)
        Return ok
    End Function

    Public Shared Function SendBytesToPrinter(printerName As String, pBytes As IntPtr, count As Integer) As Boolean
        Dim hPrinter As IntPtr = IntPtr.Zero
        Dim di As New DOCINFOA With {
            .pDocName = "Receipt",
            .pDataType = "RAW"
        }

        If Not OpenPrinter(printerName, hPrinter, IntPtr.Zero) Then Return False
        If Not StartDocPrinter(hPrinter, 1, di) Then Return False
        If Not StartPagePrinter(hPrinter) Then Return False

        Dim dwWritten As Integer = 0
        WritePrinter(hPrinter, pBytes, count, dwWritten)

        EndPagePrinter(hPrinter)
        EndDocPrinter(hPrinter)
        ClosePrinter(hPrinter)
        Return True
    End Function

End Class
