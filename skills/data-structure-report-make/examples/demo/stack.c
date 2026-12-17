#include <stdio.h>

int main(void) {
    int values[] = {3, 8, 5};
    int stack[sizeof values / sizeof values[0]];
    size_t top = 0;
    for (size_t i = 0; i < sizeof values / sizeof values[0]; ++i) {
        stack[top++] = values[i];
    }
    while (top > 0) {
        --top;
        printf("%d%c", stack[top], top == 0 ? '\n' : ' ');
    }
    return 0;
}
