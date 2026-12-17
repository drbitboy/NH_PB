"""
Characterize Lengths of Packets vs. time

Typical input file:
==> N3_0x693_0x694.csv <==
N3,0x693,590001552,1160
N3,0x694,590001552,1160

"""

import sys
import csv
import numpy
import datetime as dt
import matplotlib.pyplot as plt
from movingWindowStats import moving_window_stats

launchdate = dt.datetime(2006,1,19,18,8)

def go(ssamplewidth,*csvfns):
  samplewidth = int(ssamplewidth) | 1
  for csvfn in csvfns:
    print(dict(CSV=csvfn))
    with open(csvfn,newline="") as csvf:
      samples = ((int(r[2]), int(r[3])) for r in csv.reader(csvf))
      results = list(moving_window_stats(samples,samplewidth))

      ts,means,medians,maxs,mins = map(list,zip(*results))
      t0 = ts[0]

      iso0 = (launchdate+dt.timedelta(seconds=t0)).strftime('%Y-%j/%H:%M')
      ts = (numpy.array(ts,dtype=numpy.float64)-t0) / 86400.

      plt.plot(ts,medians,'ro',label='median')
      plt.plot(ts,maxs,'b+',label='max')
      plt.plot(ts,mins,'gx',label='min')
      plt.plot(ts,means,'k.',markersize=1,label='mean')
      plt.xlabel(f'Time past MET {t0} ~ {iso0}, d')
      plt.ylabel('packetlength')
      plt.title(f'{csvfn}; width={samplewidth}')
      plt.legend()
      plt.show()

if "__main__" == __name__ and len(sys.argv[1:]) > 1:
  go(*sys.argv[1:])
