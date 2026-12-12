def bellman_ford(n, edges, start):
    dist = [float("inf")] * n
    dist[start] = 0
    passes = 0

    for _ in range(n - 1):
        passes += 1
        changed = False
        for frm, to, cost in edges:
            if dist[frm] != float("inf") and dist[frm] + cost < dist[to]:
                dist[to] = dist[frm] + cost
                changed = True
        if not changed:
            break

    for _ in range(n - 1):
        for frm, to, cost in edges:
            if dist[frm] != float("inf") and dist[frm] + cost < dist[to]:
                dist[to] = float("-inf")

    return dist, passes


if __name__ == "__main__":
    edges_neg_cycle = [
        (0, 1, 5),
        (1, 2, 20),
        (1, 5, 30),
        (1, 6, 60),
        (2, 3, 10),
        (2, 4, 75),
        (3, 2, -15),
        (4, 9, 100),
        (5, 4, 25),
        (5, 6, 5),
        (5, 8, 50),
        (6, 7, -50),
        (7, 8, -10),
    ]
    dist, passes = bellman_ford(10, edges_neg_cycle, 0)
    print(f"Bellman-Ford (passes={passes}):", dist)