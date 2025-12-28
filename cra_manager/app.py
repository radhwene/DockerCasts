from flask import Flask, render_template, request, redirect, url_for
import os
import datetime
import holidays
from werkzeug.utils import secure_filename
from cra_generator import generate_cra
from ndf_generator import generate_ndf
from reporting import scan_reports

app = Flask(__name__)
app.config['DATA_DIR'] = os.path.join(os.path.dirname(__file__), 'data')

@app.route('/')
def index():
    report = scan_reports(app.config['DATA_DIR'])
    return render_template('index.html', report=report)

@app.route('/cra', methods=['GET', 'POST'])
def cra():
    current_year = datetime.datetime.now().year

    if request.method == 'POST':
        try:
            year = int(request.form['year'])
            month = int(request.form['month'])

            # Days worked
            days_input = request.form.get('days_worked', '')
            days_worked = [int(x.strip()) for x in days_input.split(',') if x.strip().isdigit()]

            if not days_worked:
                 days_worked = [int(x) for x in request.form.getlist('day')]

            filename = f"CRA_{month}_{year}.xls"
            output_path = os.path.join(app.config['DATA_DIR'], str(year), f"{month:02d}", filename)

            generate_cra(year, month, days_worked, output_path)
        except ValueError:
            pass

        return redirect(url_for('index'))

    # GET: Prepare holiday data for the UI
    # We default to current year for initial view, but user can change it.
    # Ideally we'd need AJAX or full page reload to update holidays when year/month changes.
    # For simplicity, let's pass holidays for the current and next year to be safe,
    # or just let the template handle logic if we pass the whole dictionary.
    # Passing the whole dictionary for a few years is cheap.

    fr_holidays = holidays.France(years=[current_year, current_year+1])
    # Convert to string format 'YYYY-MM-DD' for easy JS checking
    holiday_list = [d.isoformat() for d in fr_holidays.keys()]

    return render_template('cra_form.html', holidays=holiday_list, default_year=current_year)

@app.route('/ndf', methods=['GET', 'POST'])
def ndf():
    if request.method == 'POST':
        try:
            year = int(request.form['year'])
            month = int(request.form['month'])
            name = request.form['name']

            safe_name = secure_filename(name)
            if not safe_name:
                safe_name = "unknown"

            dates = request.form.getlist('date[]')
            types = request.form.getlist('type[]')
            amounts = request.form.getlist('amount[]')
            descriptions = request.form.getlist('description[]')

            expenses = []
            for i in range(len(dates)):
                if dates[i]:
                    expenses.append({
                        'date': dates[i],
                        'type': types[i],
                        'amount': amounts[i],
                        'description': descriptions[i]
                    })

            filename = f"NDF_{safe_name}_{year}_{month:02d}.xlsx"
            output_path = os.path.join(app.config['DATA_DIR'], str(year), f"{month:02d}", filename)

            generate_ndf(year, month, name, expenses, output_path)
        except ValueError:
            pass

        return redirect(url_for('index'))

    return render_template('ndf_form.html')

if __name__ == '__main__':
    app.run(debug=True, port=5000)
