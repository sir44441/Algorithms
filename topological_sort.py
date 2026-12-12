def topological_sort_dfs(g):
    n = len(g)
    visited = [False] * n
    order = []

    def dfs(at):
        visited[at] = True
        for nxt, _ in g[at]:
            if not visited[nxt]:
                dfs(nxt)
        order.append(at)

    for i in range(n):
        if not visited[i]:
            dfs(i)

    order.reverse()
    return order


if __name__ == "__main__":
    g_topo = [
        [(1, 1), (2, 1)],
        [(3, 1)],
        [(3, 1)],
        []                 
    ]
    print("TopSort:", topological_sort_dfs(g_topo))