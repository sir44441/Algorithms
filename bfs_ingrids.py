from collections import deque


def grid_bfs(grid, start, end):
    rows, cols = len(grid), len(grid[0])
    sr, sc = start
    er, ec = end

    if grid[sr][sc] == 1 or grid[er][ec] == 1:
        return -1

    visited = [[False] * cols for _ in range(rows)]
    queue = deque([(sr, sc, 0)])
    visited[sr][sc] = True
    directions = [(-1, 0), (1, 0), (0, -1), (0, 1)]

    while queue:
        r, c, d = queue.popleft()
        if (r, c) == (er, ec):
            return d

        for dr, dc in directions:
            nr, nc = r + dr, c + dc
            if 0 <= nr < rows and 0 <= nc < cols and not visited[nr][nc] and grid[nr][nc] == 0:
                visited[nr][nc] = True
                queue.append((nr, nc, d + 1))

    return -1


maze = [
    [0, 0, 1, 0],
    [1, 0, 0, 0],
    [0, 0, 1, 0],
]
print(grid_bfs(maze, (0, 0), (2, 3)))  