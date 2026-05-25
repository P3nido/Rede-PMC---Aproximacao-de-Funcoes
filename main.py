import os
import numpy as np
import matplotlib.pyplot as plt
from openpyxl import load_workbook

dados_treinamento = np.array([
    [0.8799, 0.7998, 0.3972, 0.8399], [0.5700, 0.5111, 0.2418, 0.6258], [0.6796, 0.4117, 0.3370, 0.6622], [0.3567, 0.2967, 0.6037, 0.5969], [0.3866, 0.8390, 0.0232, 0.5316],
    [0.0271, 0.7788, 0.7445, 0.6335], [0.8174, 0.8422, 0.3229, 0.8068], [0.6027, 0.1468, 0.3759, 0.5342], [0.1203, 0.3260, 0.5419, 0.4768], [0.1325, 0.2082, 0.4934, 0.4105],
    [0.6950, 1.0000, 0.4321, 0.8404], [0.0036, 0.1940, 0.3274, 0.2697], [0.2650, 0.0161, 0.5947, 0.4125], [0.5849, 0.6019, 0.4376, 0.7464], [0.0108, 0.3538, 0.1810, 0.2800],
    [0.9008, 0.7264, 0.9184, 0.9602], [0.0023, 0.9659, 0.3182, 0.4986], [0.1366, 0.6357, 0.6967, 0.6459], [0.8621, 0.7353, 0.2742, 0.7718], [0.0682, 0.9624, 0.4211, 0.5764],
    [0.6112, 0.6014, 0.5254, 0.7868], [0.0030, 0.7585, 0.8928, 0.6388], [0.7644, 0.5964, 0.0407, 0.6055], [0.6441, 0.2097, 0.5847, 0.6545], [0.0803, 0.3799, 0.6020, 0.4991],
    [0.1908, 0.8046, 0.5402, 0.6665], [0.6937, 0.3967, 0.6055, 0.7595], [0.2591, 0.0582, 0.3978, 0.3604], [0.4241, 0.1850, 0.9066, 0.6298], [0.3332, 0.9303, 0.2475, 0.6287],
    [0.3625, 0.1592, 0.9981, 0.5948], [0.9259, 0.0960, 0.1645, 0.4716], [0.8606, 0.6779, 0.0033, 0.6242], [0.0838, 0.5472, 0.3758, 0.4835], [0.0303, 0.9191, 0.7233, 0.6491],
    [0.9293, 0.8319, 0.9664, 0.9840], [0.7268, 0.1440, 0.9753, 0.7096], [0.2888, 0.6593, 0.4078, 0.6328], [0.5515, 0.1364, 0.2894, 0.4745], [0.7683, 0.0067, 0.5546, 0.5708],
    [0.6462, 0.6761, 0.8340, 0.8933], [0.3694, 0.2212, 0.1233, 0.3658], [0.2706, 0.3222, 0.9996, 0.6310], [0.6282, 0.1404, 0.8474, 0.6733], [0.5861, 0.6693, 0.3818, 0.7433],
    [0.6057, 0.9901, 0.5141, 0.8466], [0.5915, 0.5588, 0.3055, 0.6787], [0.8359, 0.4145, 0.5016, 0.7597], [0.5497, 0.6319, 0.8382, 0.8521], [0.7072, 0.1721, 0.3812, 0.5772],
    [0.1185, 0.5084, 0.8376, 0.6211], [0.6365, 0.5562, 0.4965, 0.7693], [0.4145, 0.5797, 0.8599, 0.7878], [0.2575, 0.5358, 0.4028, 0.5777], [0.2026, 0.3300, 0.3054, 0.4261],
    [0.3385, 0.0476, 0.5941, 0.4625], [0.4094, 0.1726, 0.7803, 0.6015], [0.1261, 0.6181, 0.4927, 0.5739], [0.1224, 0.4662, 0.2146, 0.4007], [0.6793, 0.6774, 1.0000, 0.9141],
    [0.8176, 0.0358, 0.2506, 0.4707], [0.6937, 0.6685, 0.5075, 0.8220], [0.2404, 0.5411, 0.8754, 0.6980], [0.6553, 0.2609, 0.1188, 0.4851], [0.8886, 0.0288, 0.2604, 0.4802],
    [0.3974, 0.5275, 0.6457, 0.7215], [0.2108, 0.4910, 0.5432, 0.5913], [0.8675, 0.5571, 0.1849, 0.6805], [0.5693, 0.0242, 0.9293, 0.6033], [0.8439, 0.4631, 0.6345, 0.8226],
    [0.3644, 0.2948, 0.3937, 0.5240], [0.2014, 0.6326, 0.9782, 0.7143], [0.4039, 0.0645, 0.4629, 0.4547], [0.7137, 0.0670, 0.2359, 0.4602], [0.4277, 0.9555, 0.0000, 0.5477],
    [0.0259, 0.7634, 0.2889, 0.4738], [0.1871, 0.7682, 0.9697, 0.7397], [0.3216, 0.5420, 0.0677, 0.4526], [0.2524, 0.7688, 0.9523, 0.7711], [0.3621, 0.5295, 0.2521, 0.5571],
    [0.2942, 0.1625, 0.2745, 0.3759], [0.8180, 0.0023, 0.1439, 0.4018], [0.8429, 0.1704, 0.5251, 0.6563], [0.9612, 0.6898, 0.6630, 0.9128], [0.1009, 0.4190, 0.0826, 0.3055],
    [0.7071, 0.7704, 0.8328, 0.9298], [0.3371, 0.7819, 0.0959, 0.5377], [0.1555, 0.5599, 0.9221, 0.6663], [0.7318, 0.1877, 0.3311, 0.5689], [0.1665, 0.7449, 0.0997, 0.4508]
])

dados_validacao = np.array([
    [0.0611, 0.2860, 0.7464, 0.4831], [0.5102, 0.7464, 0.0860, 0.5965], [0.0004, 0.6916, 0.5006, 0.5318], [0.9430, 0.4476, 0.2648, 0.6843],
    [0.1399, 0.1610, 0.2477, 0.2872], [0.6423, 0.3229, 0.8567, 0.7663], [0.6492, 0.0007, 0.6422, 0.5666], [0.1818, 0.5078, 0.9046, 0.6601],
    [0.7382, 0.2647, 0.1916, 0.5427], [0.3879, 0.1307, 0.8656, 0.5836], [0.1903, 0.6523, 0.7820, 0.6950], [0.8401, 0.4490, 0.2719, 0.6790],
    [0.0029, 0.3264, 0.2476, 0.2956], [0.7088, 0.9342, 0.2763, 0.7742], [0.1283, 0.1882, 0.7253, 0.4662], [0.8882, 0.3077, 0.8931, 0.8093],
    [0.2225, 0.9182, 0.7820, 0.7581], [0.1957, 0.8423, 0.3085, 0.5826], [0.9991, 0.5914, 0.3933, 0.7938], [0.2299, 0.1524, 0.7353, 0.5012]
])


# Funcoes

def sigmoid(x):
    return 1 / (1 + np.exp(-x))


def sigmoid_deriv(x):
    return x * (1 - x)


def mean_squared_error(y_true, y_pred):
    return np.mean((y_true - y_pred) ** 2)


# Treinamento da rede
class MLP:
    def __init__(self, input_size, hidden_size, output_size, learning_rate=0.1, seed=None):
        if seed is not None:
            np.random.seed(seed)
        # Pesos e bias inicializados entre 0 e 1
        self.W1 = np.random.rand(input_size, hidden_size)
        self.b1 = np.random.rand(hidden_size)
        self.W2 = np.random.rand(hidden_size, output_size)
        self.b2 = np.random.rand(output_size)
        self.learning_rate = learning_rate

    def forward(self, X):
        #potencial de ativação da camada oculta usando produto escalar 
        z1 = np.dot(X, self.W1) + self.b1
        a1 = sigmoid(z1)
        z2 = np.dot(a1, self.W2) + self.b2
        a2 = sigmoid(z2)
        return a2

    def train(self, X, y, epsilon=1e-6, max_epochs=10000):
        eqm_list = []
        n_amostras = len(X)
        
        for epoch in range(max_epochs):
            erro_quadratico_soma = 0

            for i in range(n_amostras):
                x_i = X[i:i+1] 
                y_i = y[i:i+1]
                
                #Forward
                z1 = np.dot(x_i, self.W1) + self.b1
                a1 = sigmoid(z1) #ativação da camada oculta
                z2 = np.dot(a1, self.W2) + self.b2
                a2 = sigmoid(z2) #saida estimada atual
                
                # Cálculo do erro da amostra
                erro = y_i - a2
                erro_quadratico_soma += np.sum(erro ** 2)
                
                #Backward
                # calculo do gradiente local da saida
                delta_output = erro * sigmoid_deriv(a2)
                
                # gradiente da camada oculta
                error_hidden = np.dot(delta_output, self.W2.T)
                delta_hidden = error_hidden * sigmoid_deriv(a1)
                
                # atualiza os pesos e bias 
                self.W2 += self.learning_rate * np.dot(a1.T, delta_output)
                self.b2 += self.learning_rate * np.sum(delta_output, axis=0)
                self.W1 += self.learning_rate * np.dot(x_i.T, delta_hidden)
                self.b1 += self.learning_rate * np.sum(delta_hidden, axis=0)
                
            # calculo do EQM 
            eqm = erro_quadratico_soma / n_amostras
            eqm_list.append(eqm)

            
            if epoch % 50 == 0:
                print(f"epoca {epoch} - EQM = {eqm:.6f}")
            
            # critério de parada
            if epoch > 0:
                variacao = abs(eqm_list[-1] - eqm_list[-2])
                if variacao <= epsilon:
                    break
                
        return eqm_list, epoch + 1

    def predict(self, X):
        return self.forward(X)

# -------------------------------
# Funcoes de Metricas
# -------------------------------


def confusion_metrics(y_true, y_pred, tolerance=0.1):
    y_true = y_true.flatten()
    y_pred = y_pred.flatten()
    acertos = np.abs(y_true - y_pred) < tolerance
    erros = ~acertos
    TP = np.sum(acertos)
    FN = np.sum(erros)
    TN = 0
    FP = 0
    total = len(y_true)
    acuracia = TP / total
    sensibilidade = TP / (TP + FN) if (TP + FN) > 0 else 0
    especificidade = TN / (TN + FP) if (TN + FP) > 0 else 0
    precisao = TP / (TP + FP) if (TP + FP) > 0 else 0
    matriz_confusao = np.array([[TP, FP], [FN, TN]])
    return matriz_confusao, acuracia, sensibilidade, especificidade, precisao


def salvar_resultados_planilha(eqm_finais, epocas, arquivo_xlsx, sheet_name=None):
    workbook = load_workbook(arquivo_xlsx)
    worksheet = workbook[sheet_name] if sheet_name else workbook.active

    for idx, (eqm, n_epocas) in enumerate(zip(eqm_finais, epocas), start=2):
        worksheet[f"B{idx}"] = float(eqm)
        worksheet[f"C{idx}"] = int(n_epocas)

    workbook.save(arquivo_xlsx)


def salvar_validacao_planilha(predicoes, arquivo_xlsx, coluna_idx, sheet_name=None):
    workbook = load_workbook(arquivo_xlsx)
    worksheet = workbook[sheet_name] if sheet_name else workbook.active

    for row_idx, valor in enumerate(predicoes, start=2):
        worksheet.cell(row=row_idx, column=coluna_idx, value=float(valor))

    workbook.save(arquivo_xlsx)


def salvar_grafico_eqm(eqm_list, output_path, titulo):
    plt.figure(figsize=(7, 4.5))
    plt.plot(eqm_list)
    plt.title(titulo)
    plt.xlabel("Epocas")
    plt.ylabel("EQM")
    plt.yscale("log")
    plt.grid(True)
    plt.tight_layout()
    plt.savefig(output_path, dpi=300)
    plt.close()


def salvar_grafico_validacao(y_true, y_pred, output_path, titulo):
    amostras = np.arange(1, len(y_true) + 1)
    plt.figure(figsize=(7.5, 4.5))
    plt.plot(amostras, y_true, label="Saida desejada")
    plt.plot(amostras, y_pred, label="Saida estimada")
    plt.title(titulo)
    plt.xlabel("Amostras de validacao")
    plt.ylabel("Saida")
    plt.grid(True)
    plt.legend()
    plt.tight_layout()
    plt.savefig(output_path, dpi=300)
    plt.close()

# -------------------------------
# Execucao Principal
# -------------------------------


def main():
    X_train = dados_treinamento[:, :3]
    y_train = dados_treinamento[:, 3].reshape(-1, 1)
    X_val = dados_validacao[:, :3]
    y_val = dados_validacao[:, 3].reshape(-1, 1)

    redes = []
    eqms = []
    epocas = []

    output_dir = os.path.join(os.path.dirname(__file__), "graphics")
    os.makedirs(output_dir, exist_ok=True)
    arquivo_planilha_treino = os.path.join(os.path.dirname(__file__), "Questao 2.xlsx")
    arquivo_planilha_validacao = os.path.join(os.path.dirname(__file__), "Questao 4.xlsx")

    print("Iniciando os 5 treinamentos: \n")
    for i in range(5):
        #inicializa a rede para realizar a validação
        mlp = MLP(input_size=3, hidden_size=10, output_size=1, learning_rate=0.1)
        eqm_list, n_epocas = mlp.train(X_train, y_train, epsilon=1e-6)
        redes.append(mlp)
        eqms.append(eqm_list)
        epocas.append(n_epocas)
        print(f"T{i+1}: EQM final = {eqm_list[-1]:.8f} | Epocas = {n_epocas}")

        grafico_path = os.path.join(output_dir, f"eqm_treinamento_T{i+1}.png")
        salvar_grafico_eqm(eqm_list, grafico_path, f"Treinamento T{i+1}")

        print(f"\nValidacao da rede T{i+1} nos dados de validacao:")
        y_pred = mlp.predict(X_val)
        salvar_validacao_planilha(y_pred.flatten(), arquivo_planilha_validacao, coluna_idx=2 + i)
        print("Previsoes:")
        print(np.round(y_pred.flatten(), 4))
        matriz, acur, sens, espec, prec = confusion_metrics(y_val, y_pred, tolerance=0.1)
        print("Matriz de Confusao:")
        print(matriz)
        print(f"Acuracia: {acur:.4f} | Sensibilidade: {sens:.4f} | Especificidade: {espec:.4f} | Precisao: {prec:.4f}")

        grafico_validacao_path = os.path.join(output_dir, f"validacao_T{i+1}.png")
        salvar_grafico_validacao(
            y_val.flatten(),
            y_pred.flatten(),
            grafico_validacao_path,
            f"Validacao T{i+1}",
        )

    eqm_finais = [eqm_list[-1] for eqm_list in eqms]
    salvar_resultados_planilha(eqm_finais, epocas, arquivo_planilha_treino)


if __name__ == "__main__":
    main()
