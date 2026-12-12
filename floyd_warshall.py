INF = float("inf")


def floyd_warshall(m):
    n = len(m)
    dp = [row[:] for row in m]
    nxt = [[j if m[i][j] != INF else None for j in range(n)] for i in range(n)]


    for k in range(n):
        for i in range(n):
            for j in range(n):
                if dp[i][k] != INF and dp[k][j] != INF:
                    if dp[i][k] + dp[k][j] < dp[i][j]:
                        dp[i][j] = dp[i][k] + dp[k][j]
                        nxt[i][j] = nxt[i][k]


    for k in range(n):
        for i in range(n):
            for j in range(n):
                if dp[i][k] != INF and dp[k][j] != INF:
                    if dp[i][k] + dp[k][j] < dp[i][j]:
                        dp[i][j] = -INF
                        nxt[i][j] = None

    return dp, nxt


def reconstruct_path(nxt, dp, start, end):
    if dp[start][end] == INF:
        return []
    if dp[start][end] == -INF:
        return None   

    at, out = start, [start]
    while at != end:
        at = nxt[at][end]
        if at is None:
            return None
        out.append(at)
    return out


if __name__ == "__main__":
    m = [
        [0,   4,   1,   INF, INF],
        [INF, 0,   INF, 1,   INF],
        [INF, 2,   0,   5,   INF],
        [INF, INF, INF, 0,   3  ],
        [INF, INF, INF, INF, 0  ],
    ]
    dp, nxt = floyd_warshall(m)
    print("FW dist[0]:", dp[0])
    print("FW path 0 -> 4:", reconstruct_path(nxt, dp, 0, 4))
    print("FW path 4 -> 0:", reconstruct_path(nxt, dp, 4, 0))