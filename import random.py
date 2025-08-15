import random

num_models = 40
min_params = 2
max_params = 5
values_per_param = 5

with open("plc_models_parameters_text.txt", "w") as f:
    for i in range(num_models):
        model_name = f"model {chr(65 + i)}"  # model A, model B, ...
        f.write(f"{model_name}\n")
        
        num_params = random.randint(min_params, max_params)
        for p in range(1, num_params + 1):
            values = [str(random.randint(0, 9)) for _ in range(values_per_param)]
            line = f"parameter {p}    {' '.join(values)}\n"
            f.write(line)
        
        f.write("\n")  # blank line after each model

print("File 'plc_models_parameters_text.txt' created with 40 models and random parameters.")
