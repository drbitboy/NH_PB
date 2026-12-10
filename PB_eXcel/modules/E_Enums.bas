Option Explicit

Public Enum ECIDX      ' eXcel colorindices
    Black = 1
    White = 2
    Red = 3
    BrightGreen = 4
    Blue = 5
    Yellow = 6
    Magenta = 7
    Cyan = 8
End Enum

Public Enum PEPSSF      ' Worksheed pep_ssf columns
    COL_CMDARG = 7      ' cmd+arg, Col G?
    COL_MET_START       ' MET Start, Col H?
    COL_MET_END         ' MET End, Col I?
    COL_OFFSET_ON       ' Offset from End, Col J?
    COL_OFFSET_END      ' Offset to End, Col K?
    
    ' Parameters affecting data rates
    COL_INT_N1 = 15     ' M:  N1 Packet Interval, s
    COL_INT_N2          ' N:  N2 Packet Interval, s
    COL_INT_N3          ' O:  N3 Packet Interval, s
    COL_INT_STAT        ' P:  Status Packet Interval, s
    COL_N2_DISABLED     ' Q:  N2 disabled if "disabled"
    COL_105_110         ' R:  Attenuating factor, s/12h
    COL_102_ENABLED     ' S:  Macro 102 enabled if "102"
    
    ' Default ApID Data Packet Sizes, bits
    COL_PKSZ_TA = 21    ' U:  Trigger Assessment Packet Data
    COL_PKSZ_BRD        ' V:  Buffered Rate Packet Data
    COL_PKSZ_ST         ' W:  Status Packet Data
    COL_PKSZ_N1         ' X:  N1 Packet Data
    COL_PKSZ_N2         ' Y:  N2 Packet Data
    COL_PKSZ_N2_ATT     ' Z:  N2 Packet Data, Attenuated by Macros 105-110
    COL_PKSZ_N3         ' AA:  N3 Packet Data
End Enum

Public Enum WSPB        ' Playback Worksheet (e.g. 2025_pb_2) rows and columns
    COL_A = 1           ' A
    COL_102             ' B blank or 102
    COL_103_104         ' C blank or 103 or 104
    COL_105_110         ' D blank or one of 105-110
    COL_HSK3            ' E blank or HSK3
    COL_DT1             ' F blank or DT1
    COL_DT2             ' G blank or DT2
    COL_DT3             ' H blank or DT3
    COL_DT4             ' I blank or DT4
    COL_SDT1            ' J blank or SDT1
    COL_HSK4            ' K blank or HSK4
    COL_UTC_START       ' L UTC yy-DOY/HH:MM of start MET
    COL_UTC_END         ' M UTC yy-DOY/HH:MM of end MET
    COL_COMMENT0        ' N misc
    COL_TRK_START       ' O Track start UTC DOY/HH:MM
    COL_TRACK = 16      ' P track ID
    COL_START           ' Q start MET
    COL_END             ' R end MET
    COL_SEC             ' S seconds (end MET - start MET)
    COL_CALC            ' T calculated bytes
    COL_PWRON           ' U power ons = 0 or 1
    COL_TOTAL           ' V total calc bytes = calculated bytes [+ power on bytes]
    COL_AVAIL           ' W bytes avail = Mbits * 1000000 / 8
    COL_DIFF            ' X difference = bytes avail - total calc bytes
    COL_LAST = COL_DIFF
End Enum

Public Enum eDLDV

    COL_LEFT = 2        ' B:  Far left edge
    COL_102 = 2         ' B:  PEPSSI Macro 102 active
    COL_103104          ' C:  PEPSSI Macro 103/104 active
    COL_105110          ' D:  PEPSSI Macro 105-110 present (106=101)
    COL_HSK3            ' E:  PEPSSI PB data types
    COL_DT1             ' F:   "
    COL_DT2             ' G:   "
    COL_DT3             ' H:   "
    COL_DT4             ' I:   "
    COL_SDT1HSK4        ' J:  SWAP PB data types
    COL_SWAPRATE        ' K:  SWAP PB data rate (right-clickable)
    COL_STARTUTC        ' L:  UTC of StartMet below
    COL_ENDUTC          ' M:  UTC of EndMet below
    COL_ANNOT           ' N:  User annotation
    COL_TRK_START       ' O:  Track start - 15minutes, DOY/HH:MM
    COL_TRK_ID          ' P:  Track ID sub-string, DOY_#
    COL_STARTMET        ' Q:  StartMet; if backward calc, EndMet - Avail/Rate
    COL_ENDMET          ' R:  EndMet; if forward calc, StartMet + Avail/Rate
    COL_SECONDS         ' S:  EndMet-StartMet
    COL_CALCBYTES       ' T:  Seconds * bytes/s
    COL_PWR_ON          ' U:  Power on data included flag
    COL_TOTCALC         ' V:  Calc bytes + Power On
    COL_AVAIL           ' W:  from DLDV (bytes = Mbits*1M/8), or previous unfilled track
    COL_DIFF            ' X:  Available bytes - total calculated bytes
    COL_PEPSWAFLAG      ' Y:  Whether current row is valid PEPSSI or SWAP
    COL_BLUE            ' Z:  Control which cells have blue fill
    COL_TRKMBIT         ' AA:  Track MBit value from Column AN
    COL_PEPADDEND       ' AB:  PEPSSI Mbits added to running total
    COL_SWAPADDEND      ' AC:  SWAP Mbits added to running total
    
    COL_DLDVLEFT = 34   ' AH:  Left-most edge of DLDV data, track ID
    COL_TRKMBITS = 40   ' AN:  Mbits with (possibly negative) percentage added
    COL_RIGHT = 40      ' AN
    
    ' User-supplied ApID Packet size overrides, bytes per compressed packet => Playback Data Type
    ' - Compare to PEPSSF.COL_PKSZ_* above (bits per compressed packet)
    COL_PKSZ_TA = 45    ' AS:  Trigger Assesment Data => PB DT4
    COL_PKSZ_BRD        ' AT:  Buffered Rate Data => PB DT3 normal; PB DT2 => 102 active
    COL_PKSZ_ST         ' AU:  Status Data => PB HSK3
    COL_PKSZ_N1         ' AV:  N1 Data => PB DT1
    COL_PKSZ_N2         ' AW:  N2 Data => PB DT3
    COL_PKSZ_N3         ' AX:  N3 Data => PB DT2
    
End Enum

Public Enum TL
    COL_MET_START = 1
    COL_MET_END
    COL_UTC_START
    COL_UTC_END
    COL_DURATION
    COL_HSK3
    COL_DT1
    COL_DT2
    COL_DT3
    COL_DT4
    
    ROW_1ST_MET = 1
    ROW_LAST_DT4
    ROW_BTN_TOPLEFT
    ROW_BTN_BOTRIGHT
    COL_1ST_MET = 1
    COL_LAST_DT4 = 1
    COL_BTN_TOPLEFT = 1
    COL_BTN_BOTRIGHT
End Enum
