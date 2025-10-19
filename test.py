# Función para determinar el fibonacci de un número

# Número dado por el usuario
print("Ingrese un número: ")
n=int(input())

def fibonacci(n):
    if n == 0:
        return 0
    elif n == 1:
        return 1
    else:
        return fibonacci(n-1) + fibonacci(n-2)

print(fibonacci(n))
