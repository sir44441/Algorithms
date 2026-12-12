def odd_occurring(nums):
    res = 0
    for n in nums:
        res ^= n
    return res

nums = [2,1,10,1,1,2,10,5,5,6,6,6,6,7,7,8,8,3,3,3,3,3,3]
print("Կենտ քանակով հանդիպող թիվը՝", odd_occurring(nums))
