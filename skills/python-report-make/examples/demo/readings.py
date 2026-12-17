readings = [8, 13, 10, 11]
threshold = 10
count = 0
for value in readings:
    if value > threshold:
        count += 1
print(count)
