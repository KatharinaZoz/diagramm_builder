#diagramm.py
import matplotlib.pyplot as plt
import numpy as np

FILE_NAME_STATISTICS = "Vereine_Wanderungen_Test.xlsx"


def get_data():
    f = open(FILE_NAME_STATISTICS) #opened with read access
    for line in f:
        print(line)

    f.close()
    return

def make_graph():
    xwerte = np.array([2023, 2024, 2025])
    map(int,xwerte)
    ywerte = [12,9,16]
    plt.plot(xwerte, ywerte)
    plt.xticks(xwerte)
    plt.scatter(xwerte, ywerte, color='red')
    plt.ylabel("Wanderungen")
    plt.xlabel("Jahr")
    plt.show()
    return



def main():
    get_data()