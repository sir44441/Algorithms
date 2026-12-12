from collections import deque


def bfs_order(g, start):
    visited = [False] * len(g)
    order = []
    queue = deque([start])
    visited[start] = True

    while queue:
        at = queue.popleft()
        order.append(at)

        for nxt, _ in g[at]:
            if not visited[nxt]:
                visited[nxt] = True
                queue.append(nxt)

    return order, visited

g = [
    [(1, 5), (2, 3)],
    [(3, 2), (4, 1)],
    [(4, 4)],
    [],
    []                 
]

order, visited = bfs_order(g, start=0)
print("Visit order:", order)
print("Visited array:", visited)
