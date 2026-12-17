"""Moving-window statistics (mean, median, max, min) over time-ordered integer data.

Each sample is a (timestamp, value) pair, where timestamp is a 32-bit integer
and value is an integer.  The window is a contiguous run of `window_size`
samples (count-based, not time-based); window_size must be odd so the median
is a single element of the window.

Per-sample cost:
  mean   - O(1)      running sum
  max    - O(1) amortized, monotonic deque
  min    - O(1) amortized, monotonic deque
  median - O(log w) search + O(w) list shift, sorted window via bisect
"""

from bisect import bisect_left, insort
from collections import deque, namedtuple

WindowStats = namedtuple(
    "WindowStats",
    "t_center mean median max min",
)


def moving_window_stats(samples, window_size):
    """Yield WindowStats for each full window of `window_size` samples.

    samples      iterable of (timestamp, value) pairs, in time order
    window_size  odd positive integer

    One result is yielded per full window, i.e. len(samples) - window_size + 1
    results.  Nothing is yielded if there are fewer than window_size samples.
    """
    if window_size < 1 or window_size % 2 == 0:
        raise ValueError("window_size must be a positive odd integer")

    half = window_size // 2
    window = deque()      # (timestamp, value) pairs currently in the window
    ordered = []          # window values, kept sorted (for the median)
    max_dq = deque()      # (index, value), values decreasing
    min_dq = deque()      # (index, value), values increasing
    total = 0

    for i, (t, v) in enumerate(samples):
        # Add the new sample
        window.append((t, v))
        insort(ordered, v)
        total += v
        while max_dq and max_dq[-1][1] <= v:
            max_dq.pop()
        max_dq.append((i, v))
        while min_dq and min_dq[-1][1] >= v:
            min_dq.pop()
        min_dq.append((i, v))

        # Drop the oldest sample once the window is over-full
        if len(window) > window_size:
            _, old_v = window.popleft()
            del ordered[bisect_left(ordered, old_v)]
            total -= old_v

        # Drop deque entries that fell off the left edge of the window
        oldest_index = i - window_size + 1
        while max_dq[0][0] < oldest_index:
            max_dq.popleft()
        while min_dq[0][0] < oldest_index:
            min_dq.popleft()

        if len(window) == window_size:
            yield WindowStats(
                t_center=window[half][0],
                mean=total / window_size,
                median=ordered[half],
                max=max_dq[0][1],
                min=min_dq[0][1],
            )

import struct
sint32 = lambda i: struct.unpack('i',struct.pack('I',i))[0]

if __name__ == "__main__":
    import random
    import statistics

    random.seed(1)
    t0 = 2**31 - 250
    data = [(sint32(t0 + k), random.randint(-1000, 1000)) for k in range(500)]

    for w in (1, 3, 7, 31):
        results = list(moving_window_stats(data, w))
        L = len(results)
        halfL = L>>1
        halfw = w>>1
        print(dict(width=w,L=L,halfL=halfL,halfw=halfw))
        for result in results[halfL-(1+halfw):halfL+(1+halfw)]: print(result)
        assert len(results) == len(data) - w + 1
        for j, r in enumerate(results):
            vals = [v for _, v in data[j:j + w]]
            assert r.t_center == data[j + w // 2][0]
            assert abs(r.mean - statistics.fmean(vals)) < 1e-9
            assert r.median == statistics.median(vals)
            assert r.max == max(vals) and r.min == min(vals)
    print("all checks passed")

    for r in moving_window_stats(data[:7], 5):
        print(r)

    r = results[-1]
    print(r)
    for i in range(len(r)): print(dict(i=i,r_i=r[i])),
    print(dict(t_center=r.t_center,median=r.median,rlen=len(r)))
