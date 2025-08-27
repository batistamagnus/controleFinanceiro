from flask import Flask, render_template, request, redirect, url_for
import pandas as pd

app = Flask(__name__)

# Rota principal para exibir os dados
@app.route('/', methods=['POST', 'GET'])
def index():
    try:
        # Lê os dados do arquivo Excel
        df = pd.read_excel('controleGastos.xlsx')
        expenses = df.to_dict(orient='records')
    except FileNotFoundError:
        expenses = []
     # Obtenha os nomes das abas
    xls = pd.ExcelFile('controleGastos.xlsx')
    sheet_names = xls.sheet_names
    print(sheet_names)  # Log the sheet names for debugging
       
    return render_template('index.html', expenses=expenses,sheet_names=sheet_names)

@app.route('/select_sheet', methods=['GET', 'POST'])
def select_sheet():
    try:
        sheet_name = request.form.get('sheet_names')
        print(f"Sheet selected: {sheet_name}")  # Log the selected sheet name for debugging
        if not sheet_name:
            # Se não houver aba selecionada, use a primeira
            sheet_name = 'julho'
        # Lê os dados da aba selecionada
        df = pd.read_excel('controleGastos.xlsx', sheet_name=sheet_name)
        expenses = df.to_dict(orient='records')
    except Exception as e:
        print(f"Erro ao ler a aba {sheet_name}: {e}")
        # Lê os nomes das abas
        xls = pd.ExcelFile('controleGastos.xlsx')
        sheet_names = xls.sheet_names
        print(sheet_names)  # Log the sheet names for debugging

        # Lê os dados do arquivo Excel
        df = pd.read_excel('controleGastos.xlsx')
        expenses = df.to_dict(orient='records')
        return render_template('index.html', sheet_names=sheet_names, expenses=expenses)
    else:
        # Lê os nomes das abas para o select
        xls = pd.ExcelFile('controleGastos.xlsx')
        sheet_names = xls.sheet_names
        return render_template('index.html', sheet_names=sheet_names, expenses=expenses)



@app.route('/add', methods=['POST'])
def add_expense():
    date = request.form['date']
    try:
        date = pd.to_datetime(date).strftime('%d/%m')
    except Exception:
        pass
    amount = request.form['amount']
    location = request.form['location']
    sheet_name = request.form.get('sheet_names', 'julho')  # Pega o nome da aba do formulário ou usa 'julho'

    if date and amount and location:
        new_data = {'Data': date, 'Valor': float(amount), 'Local': location}
        try:
            # Lê a aba específica
            df = pd.read_excel('controleGastos.xlsx', sheet_name=sheet_name)
        except FileNotFoundError:
            df = pd.DataFrame(columns=['Data', 'Valor', 'Local'])

        # Adiciona o novo dado
        df = pd.concat([df, pd.DataFrame([new_data])], ignore_index=True)

        # Salva apenas a aba modificada, mantendo as demais
        with pd.ExcelWriter('controleGastos.xlsx', mode='a', if_sheet_exists='replace', engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    return redirect(url_for('index'))
def get_total_expenses():
    try:
        df = pd.read_excel('controleGastos.xlsx')
        return round(df['Valor'].sum(), 2)
    except FileNotFoundError:
        return 0
    

app.jinja_env.globals.update(get_total_expenses=get_total_expenses)


   

if __name__ == '__main__':
    app.run(debug=True)
