def dfs_order(g, start):
    visited = [False] * len(g)
    order = []
    stack = [start]

    while stack:
        at = stack.pop()
        if visited[at]:
            continue
        visited[at] = True
        order.append(at)
        for nxt, _ in reversed(g[at]):
            if not visited[nxt]:
                stack.append(nxt)

    return order, visited

g = [
    [(1, 1), (2, 1)],
    [(3, 1)],
    [(3, 1)],
    []
]

order, visited = dfs_order(g, start=0)
print("Visit order:", order)
print("Visited array:", visited)