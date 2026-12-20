import math
from functools import lru_cache


@lru_cache(maxsize=4096)
def _distribute_marks_cached(total_int, max_marks):
    total_max = sum(max_marks)
    if total_max == 0 or total_int <= 0:
        return (0,) * len(max_marks)

    if total_int >= total_max:
        return tuple(max_marks)

    # 1. Take floors of the exact float proportions
    exact = [total_int * (m / total_max) for m in max_marks]
    floors = [math.floor(e) for e in exact]

    # 2. Distribute the remainder to questions with the largest decimal fractions
    remainder_needed = int(round(total_int - sum(floors)))
    diffs = [(exact[i] - floors[i], i) for i in range(len(max_marks))]
    diffs.sort(key=lambda x: x[0], reverse=True)

    for i in range(remainder_needed):
        idx = diffs[i][1]
        floors[idx] += 1

    # 3. Ensure no question exceeds its designated maximum
    for i in range(len(floors)):
        floors[i] = min(floors[i], max_marks[i])

    return tuple(floors)


def distribute_marks_proportional(total, max_marks):
    """
    Distributes a total score into a list of questions with maximum marks,
    proportionally based on question weights.
    Ensure integer outputs, bounds preservation, and correct summation.
    """
    total_max = sum(max_marks)
    total_int = max(0, min(int(round(total)) if isinstance(total, (int, float)) else 0, total_max))
    return list(_distribute_marks_cached(total_int, tuple(max_marks)))

# Max marks definitions for 70-30
MID1_Q_MAX = [8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1]
MID2_Q_MAX = [4, 8, 8, 5, 5, 5, 5, 5, 1, 2, 2]
SEE_Q_MAX = [14, 14, 14, 14, 14]

def distribute_mid1(total, prev_dist=None, exact_match=False):
    """Distribute MID I total score out of 50."""
    return distribute_marks_proportional(total, MID1_Q_MAX)

def distribute_mid2(total, prev_dist=None, exact_match=False):
    """Distribute MID II total score out of 50."""
    return distribute_marks_proportional(total, MID2_Q_MAX)

def distribute_see(total, prev_dist=None, exact_match=False):
    """Distribute SEE total score out of 70."""
    return distribute_marks_proportional(total, SEE_Q_MAX)
