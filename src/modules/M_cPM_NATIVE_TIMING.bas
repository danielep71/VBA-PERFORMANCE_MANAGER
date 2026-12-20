Attribute VB_Name = "M_cPM_NATIVE_TIMING"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cPM_NATIVE_TIMING
'-------------------------------------------------------------------------------
' PURPOSE
'   Owns the Windows API declarations and the stateless native-counter helpers
'   that cPerformanceManager uses for its timing backends
'
' WHY THIS EXISTS
'   cPerformanceManager had grown into a facade that also held every native
'   declaration and the counter-width rules. This module gives them one owner
'   (#37), while the class keeps the public surface, the per-instance state
'   and the fault-injection seams
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Declares the kernel32 and winmm functions the timing backends call:
'     QueryPerformanceFrequency, QueryPerformanceCounter, GetTickCount64 or
'     GetTickCount, Sleep, GetSystemTimeAdjustment, timeGetTime,
'     timeBeginPeriod, timeEndPeriod and timeGetSystemTime
'   - Converts native unsigned 32-bit values and the tick-count counter to
'     seconds, and states the rollover period of each counter width
'   - Holds no state: every value the backends keep between calls stays in
'     the cPerformanceManager instance that owns it
'
' ERROR POLICY
'   None of the helpers raises; the API functions report failure through
'   their return codes, which the class checks
'
' DEPENDENCIES
'   - kernel32 and winmm (Windows)
'   - Used by cPerformanceManager
'
' NOTES
'   The declarations are Public so that the class calls them directly, with
'   no extra procedure call in the timed path. Each one is renamed with the
'   PM_NT_ prefix through Alias, so it cannot clash with a Sleep or
'   GetTickCount that the host project declares itself. Option Private Module
'   keeps every name in this module out of other projects and out of the
'   macro list
'
'   Conditional compilation keeps the VBA7 / pre-VBA7 and Win64 / Win32
'   variants exactly as the class had them
'
' VERSION
'   1.4.1
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'TIME_MS format identifier for PM_NT_MMTIME
    Public Const PM_NT_TIME_MS                  As Long = 1                     'Milliseconds format

    'Rollover period, in seconds, of a native unsigned 32-bit millisecond
    'counter (2^32 milliseconds)
    Public Const PM_NT_UINT32_ROLLOVER_SECONDS  As Double = 4294967296# / 1000# 'About 49.7 days

'-------------------------------------------------------------------------------
' TYPES
'-------------------------------------------------------------------------------
    'SMPTE is unused. It is kept only to document the native union's largest
    'member; PM_NT_MMTIME below reproduces the 8-byte union with Units +
    'Reserved and does not reference this type.
        Private Type SMPTE
            Hour        As Byte
            Min         As Byte
            Sec         As Byte
            Frame       As Byte
            Fps         As Byte
            Dummy       As Byte
            Pad(2)      As Byte
        End Type

    'PM_NT_MMTIME is used by timeGetSystemTime.
    '
    'The native Windows MMTIME structure contains:
    '   wType As UINT
    '   union { ms/sample/cb/ticks/smpte/midi }
    '
    'The union must occupy 8 bytes because its largest member is the SMPTE
    'layout. VBA does not support C-style unions, so the safest compact mapping
    'for TIME_MS is:
    '   wType    => 4 bytes
    '   Units    => 4 bytes, used as the TIME_MS millisecond value
    '   Reserved => 4 bytes, pads the union to 8 bytes
    '
    'Total LenB(PM_NT_MMTIME) = 12 bytes.
        Public Type PM_NT_MMTIME
            wType       As Long     'Requested/returned time format
            Units       As Long     'Milliseconds when wType = PM_NT_TIME_MS
            Reserved    As Long     'Pads the native union to 8 bytes
        End Type


'
'-------------------------------------------------------------------------------
'
'                               API DECLARATIONS
'
'-------------------------------------------------------------------------------
'
    'Win32 / Win64 API declarations used for:
    '  - timing backends
    '  - timer-resolution management
    '  - coarse sleep / scheduler diagnostics
    '
    'Conditional compilation handles:
    '  - VBA7 vs pre-VBA7
    '  - Win64 vs Win32

    '---------------------------------------------------------------------------
    ' HIGH-RESOLUTION TIMING (KERNEL32)
    '   QueryPerformanceFrequency / QueryPerformanceCounter
    '---------------------------------------------------------------------------
        'QPC provides a high-resolution monotonic counter:
        ' - QueryPerformanceFrequency returns ticks per second
        ' - QueryPerformanceCounter returns the current tick value
        '
        'Currency is used as efficient fixed-point 64-bit storage in VBA and is
        'a common, stable representation for QPC values in VBA implementations.

        #If VBA7 Then
            Public Declare PtrSafe Function PM_NT_QueryPerformanceFrequency Lib _
                "kernel32" Alias "QueryPerformanceFrequency" _
                (ByRef Frequency As Currency) As Long

            Public Declare PtrSafe Function PM_NT_QueryPerformanceCounter Lib _
                "kernel32" Alias "QueryPerformanceCounter" _
                (ByRef Counter As Currency) As Long
        #Else
            Public Declare Function PM_NT_QueryPerformanceFrequency Lib _
                "kernel32" Alias "QueryPerformanceFrequency" _
                (ByRef Frequency As Currency) As Long

            Public Declare Function PM_NT_QueryPerformanceCounter Lib _
                "kernel32" Alias "QueryPerformanceCounter" _
                (ByRef Counter As Currency) As Long
        #End If

    '---------------------------------------------------------------------------
    ' MILLISECOND UPTIME COUNTERS (KERNEL32)
    '   GetTickCount / GetTickCount64
    '---------------------------------------------------------------------------
        'System uptime counter in milliseconds since boot:
        ' - Win64: GetTickCount64 is effectively non-rolling for practical use
        ' - Win32: GetTickCount has 32-bit rollover semantics

        #If VBA7 Then
            #If Win64 Then
                Public Declare PtrSafe Function PM_NT_GetTickCount64 Lib _
                    "kernel32" Alias "GetTickCount64" () As LongLong
            #Else
                Public Declare PtrSafe Function PM_NT_GetTickCount Lib _
                    "kernel32" Alias "GetTickCount" () As Long
            #End If
        #Else
            Public Declare Function PM_NT_GetTickCount Lib "kernel32" _
                Alias "GetTickCount" () As Long
        #End If

    '---------------------------------------------------------------------------
    ' SLEEP / SYSTEM CLOCK INFO (KERNEL32)
    '   Sleep / GetSystemTimeAdjustment
    '---------------------------------------------------------------------------
        'Sleep suspends the current thread for the requested number of
        'milliseconds and is used for pause/coarse-wait behavior.

        #If VBA7 Then
            Public Declare PtrSafe Sub PM_NT_Sleep Lib "kernel32" _
                Alias "Sleep" (ByVal dwMilliseconds As Long)
        #Else
            Public Declare Sub PM_NT_Sleep Lib "kernel32" _
                Alias "Sleep" (ByVal dwMilliseconds As Long)
        #End If

        'GetSystemTimeAdjustment exposes the nominal system clock increment.
        'lpTimeIncrement is used for coarse tick-interval diagnostics.

        #If VBA7 Then
            Public Declare PtrSafe Function PM_NT_GetSystemTimeAdjustment Lib _
                "kernel32" Alias "GetSystemTimeAdjustment" _
                (lpTimeAdjustment As Long, lpTimeIncrement As Long, _
                lpTimeAdjustmentDisabled As Long) As Long
        #Else
            Public Declare Function PM_NT_GetSystemTimeAdjustment Lib _
                "kernel32" Alias "GetSystemTimeAdjustment" _
                (lpTimeAdjustment As Long, lpTimeIncrement As Long, _
                lpTimeAdjustmentDisabled As Long) As Long
        #End If

    '---------------------------------------------------------------------------
    ' MULTIMEDIA TIMERS (WINMM)
    '   timeGetTime / timeBeginPeriod / timeEndPeriod
    '---------------------------------------------------------------------------
        'Multimedia timer APIs:
        ' - timeGetTime       : millisecond counter with 32-bit rollover semantics
        ' - timeBeginPeriod(1): requests 1ms timer resolution (global effect)
        ' - timeEndPeriod(1)  : releases the requested timer resolution

        #If VBA7 Then
            Public Declare PtrSafe Function PM_NT_timeGetTime Lib _
                "winmm.dll" Alias "timeGetTime" () As Long

            Public Declare PtrSafe Function PM_NT_timeBeginPeriod Lib _
                "winmm.dll" Alias "timeBeginPeriod" (ByVal uPeriod As Long) _
                As Long

            Public Declare PtrSafe Function PM_NT_timeEndPeriod Lib _
                "winmm.dll" Alias "timeEndPeriod" (ByVal uPeriod As Long) _
                As Long
        #Else
            Public Declare Function PM_NT_timeGetTime Lib "winmm.dll" _
                Alias "timeGetTime" () As Long

            Public Declare Function PM_NT_timeBeginPeriod Lib "winmm.dll" _
                Alias "timeBeginPeriod" (ByVal uPeriod As Long) As Long

            Public Declare Function PM_NT_timeEndPeriod Lib "winmm.dll" _
                Alias "timeEndPeriod" (ByVal uPeriod As Long) As Long
        #End If

    '---------------------------------------------------------------------------
    ' MULTIMEDIA SYSTEM TIME (WINMM)
    '   timeGetSystemTime using PM_NT_MMTIME
    '---------------------------------------------------------------------------
        'timeGetSystemTime returns its value through an MMTIME structure.
        'The class configures wType = PM_NT_TIME_MS, so Units is interpreted
        'as milliseconds.

        #If VBA7 Then
            Public Declare PtrSafe Function PM_NT_timeGetSystemTime Lib _
                "winmm.dll" Alias "timeGetSystemTime" _
                (lpTime As PM_NT_MMTIME, ByVal uSize As Long) As Long
        #Else
            Public Declare Function PM_NT_timeGetSystemTime Lib "winmm.dll" _
                Alias "timeGetSystemTime" _
                (lpTime As PM_NT_MMTIME, ByVal uSize As Long) As Long
        #End If

Public Function PM_NT_UInt32ToDouble( _
    ByVal Value32 As Long) _
    As Double
'
'-------------------------------------------------------------------------------
'                           CONVERT UINT32 TO DOUBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Converts a signed VBA Long containing a native unsigned 32-bit value into
'   the corresponding logical unsigned Double value.
'
' WHY THIS EXISTS
'   Several Windows millisecond counters are returned through 32-bit DWORD
'   fields. VBA stores those fields as signed Long values, so values above
'   2,147,483,647 appear negative unless they are mapped back into the unsigned
'   range.
'
' INPUTS
'   Value32
'     Signed VBA Long containing a native unsigned 32-bit value.
'
' RETURNS
'   Double
'     Logical unsigned value in the range 0 to 4,294,967,295.
'
' BEHAVIOR
'   - Returns Value32 directly when nonnegative.
'   - Adds 2^32 when Value32 is negative.
'
' ERROR POLICY
'   Does not raise errors.
'
' DEPENDENCIES
'   None.
'
' NOTES
'   4294967296# is exactly 2^32 represented as a Double literal.
'
' CALLER CONTRACT
'   Value32 MUST have originated as a DWORD returned by a Windows API. This
'   routine reinterprets the bit pattern; it does not convert a signed quantity.
'
'   Passing a genuinely signed value - an elapsed delta, a difference between
'   two counters, any arithmetic result - returns a number close to 4.29e9
'   rather than the negative value intended, and that number will look
'   plausible. There is no way to detect the misuse from the value alone, which
'   is why the contract is stated rather than validated.
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Map signed Long representation back to logical unsigned DWORD space
        If Value32 < 0 Then
            PM_NT_UInt32ToDouble = 4294967296# + CDbl(Value32)
        Else
            PM_NT_UInt32ToDouble = CDbl(Value32)
        End If

End Function

Public Function PM_NT_TickCountSeconds() As Double

'
'-------------------------------------------------------------------------------
'                            READ TICK COUNT SECONDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the system uptime tick counter in seconds as a Double.
'
'     - Win64: uses GetTickCount64 (no practical rollover)
'     - Win32: uses GetTickCount (32-bit unsigned ms counter; wraps at 2^32 ms)
'
' WHY THIS EXISTS
'   VBA Long is signed. On 32-bit, GetTickCount returns a signed Long even
'   though the underlying counter is logically unsigned, so once the high bit is
'   set the returned value reads as negative.
'
' INPUTS
'   None.
'
' RETURNS
'   Double
'     Seconds since boot (subject to rollover on 32-bit).
'
' BEHAVIOR
'   - On Win64, converts the 64-bit millisecond counter directly.
'   - On 32-bit, delegates the signed-to-unsigned reinterpretation to
'     PM_NT_UInt32ToDouble rather than repeating it inline.
'
' ERROR POLICY
'   Does not raise errors.
'
' DEPENDENCIES
'   - PM_NT_GetTickCount
'   - PM_NT_GetTickCount64 (Win64/VBA7)
'   - PM_NT_UInt32ToDouble
'   - Conditional compilation symbols: VBA7, Win64
'
' NOTES
'   Pre-VBA7 legacy source compatibility is retained on a best-effort basis.
'   It is not execution-certified, nor is every older Office version promised.
'   VBA7 Win32 evidence cannot certify this branch. No runtime family is
'   removed in v1.4.1; any removal needs a separate compatibility decision.
'
' BITNESS COVERAGE
'   The 32-bit branches cannot execute during a 64-bit test run, so they were
'   previously untestable in full. They no longer contain any arithmetic of
'   their own: the reinterpretation is PM_NT_UInt32ToDouble, which the class
'   exposes as the Friend UInt32ToDouble and which is verified at all four
'   boundary values on whichever bitness the suite runs.
'
'   What remains bitness-specific here is the declaration binding and the API
'   return itself, not the semantics. That is a materially smaller surface, but
'   it is not zero. Real-host evidence is required before claiming 32-bit
'   certification; contributor-dependent #29 does not block v1.4.1.
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
#If VBA7 Then
    #If Win64 Then
    '64-bit: GetTickCount64 returns a 64-bit millisecond counter; convert to seconds
        PM_NT_TickCountSeconds = CDbl(PM_NT_GetTickCount64()) / 1000#
    #Else
    '32-bit: GetTickCount returns a DWORD in a signed Long, so reinterpret
    'it through the shared helper rather than repeating the correction here
        PM_NT_TickCountSeconds = PM_NT_UInt32ToDouble(PM_NT_GetTickCount()) / 1000#
    #End If
#Else
    'Pre-VBA7: 32-bit only; identical reinterpretation
        PM_NT_TickCountSeconds = PM_NT_UInt32ToDouble(PM_NT_GetTickCount()) / 1000#
#End If

End Function

Public Function PM_NT_TickCountRolloverSeconds() As Double

'
'-------------------------------------------------------------------------------
'                          RETURN TICK COUNT ROLLOVER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the rollover period, in seconds, of the counter that
'   PM_NT_TickCountSeconds reads.
'
' WHY THIS EXISTS
'   The tick-count backend reads GetTickCount64 on Win64 and GetTickCount
'   elsewhere, so its rollover period depends on the same conditional
'   compilation as the read. Keeping both here keeps them in step.
'
' INPUTS
'   None.
'
' RETURNS
'   Double
'     0 on Win64/VBA7, where GetTickCount64 has no practical rollover;
'     PM_NT_UINT32_ROLLOVER_SECONDS on the 32-bit branches, where
'     GetTickCount wraps at 2^32 milliseconds.
'
' BEHAVIOR
'   - Returns 0 on Win64/VBA7
'   - Returns PM_NT_UINT32_ROLLOVER_SECONDS on VBA7 Win32 and before VBA7
'
' ERROR POLICY
'   Does not raise errors.
'
' DEPENDENCIES
'   - PM_NT_UINT32_ROLLOVER_SECONDS
'   - Conditional compilation symbols: VBA7, Win64
'
' NOTES
'   cPerformanceManager.RolloverSeconds uses it for method 2.
'
' Author: Daniele Penza
' Updated: 2026-12-20
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
#If VBA7 Then
    #If Win64 Then
    'GetTickCount64: no practical rollover
        PM_NT_TickCountRolloverSeconds = 0#
    #Else
    'GetTickCount: 32-bit millisecond counter
        PM_NT_TickCountRolloverSeconds = PM_NT_UINT32_ROLLOVER_SECONDS
    #End If
#Else
    'Pre-VBA7: GetTickCount, 32-bit millisecond counter
        PM_NT_TickCountRolloverSeconds = PM_NT_UINT32_ROLLOVER_SECONDS
#End If

End Function
