document.addEventListener('DOMContentLoaded', function () {
  var toggle = document.getElementById('menuToggle');
  var sidebar = document.getElementById('sidebar');
  if (toggle && sidebar) {
    toggle.addEventListener('click', function () {
      sidebar.classList.toggle('open');
    });
    document.addEventListener('click', function (event) {
      if (window.innerWidth <= 820 && sidebar.classList.contains('open') &&
          !sidebar.contains(event.target) && !toggle.contains(event.target)) {
        sidebar.classList.remove('open');
      }
    });
  }

  document.querySelectorAll('form.needs-validation').forEach(function (form) {
    form.addEventListener('submit', function (event) {
      if (!form.checkValidity()) {
        event.preventDefault();
        event.stopPropagation();
      }
      form.classList.add('was-validated');
    });
  });

  document.querySelectorAll('form[data-confirm]').forEach(function (form) {
    form.addEventListener('submit', function (event) {
      if (!window.confirm(form.dataset.confirm)) event.preventDefault();
    });
  });

  var salaryInputs = document.querySelectorAll('.salary-input');
  var preview = document.getElementById('netSalaryPreview');
  function updateSalaryPreview() {
    var values = {};
    salaryInputs.forEach(function (input) { values[input.name] = Number(input.value || 0); });
    var net = (values.basic || 0) + (values.hra || 0) + (values.allowances || 0) +
      (values.bonuses || 0) - (values.deductions || 0) - (values.pf || 0) -
      (values.professional_tax || 0);
    if (preview) preview.textContent = new Intl.NumberFormat('en-IN', {
      style: 'currency', currency: 'INR', minimumFractionDigits: 2
    }).format(net);
  }
  salaryInputs.forEach(function (input) { input.addEventListener('input', updateSalaryPreview); });
  updateSalaryPreview();

  var settlementInputs = document.querySelectorAll('.settlement-input');
  var settlementPreview = document.getElementById('settlementPreview');
  function updateSettlementPreview() {
    if (!settlementPreview) return;
    var values = {};
    settlementInputs.forEach(function (input) {
      values[input.name] = Number(input.value || 0);
    });
    var total = (values.last_month_salary || 0) + (values.leave_encashment || 0) +
      (values.other_earnings || 0) - (values.settlement_deductions || 0);
    settlementPreview.textContent = new Intl.NumberFormat('en-IN', {
      style: 'currency', currency: 'INR', minimumFractionDigits: 2
    }).format(total);
  }
  settlementInputs.forEach(function (input) {
    input.addEventListener('input', updateSettlementPreview);
  });
  updateSettlementPreview();

  var exitSettlementInputs = document.querySelectorAll('.exit-settlement-input');
  var exitGrossPreview = document.getElementById('exitGrossPreview');
  var exitNetPreview = document.getElementById('exitNetPreview');
  function updateExitSettlementPreview() {
    var values = {};
    exitSettlementInputs.forEach(function (input) {
      values[input.name] = Number(input.value || 0);
    });
    var gross = (values.last_month_salary || 0) + (values.leave_encashment || 0) +
      (values.other_earnings || 0);
    var net = gross - (values.settlement_deductions || 0);
    var formatter = new Intl.NumberFormat('en-IN', {
      style: 'currency', currency: 'INR', minimumFractionDigits: 2
    });
    if (exitGrossPreview) exitGrossPreview.textContent = formatter.format(gross);
    if (exitNetPreview) exitNetPreview.textContent = formatter.format(net);
  }
  exitSettlementInputs.forEach(function (input) {
    input.addEventListener('input', updateExitSettlementPreview);
  });
  updateExitSettlementPreview();

  var paymentStatus = document.getElementById('payment_status');
  var paymentMode = document.getElementById('payment_mode');
  var paymentDate = document.getElementById('payment_date');
  if (paymentStatus && paymentMode && paymentDate) {
    function updatePaymentRequirements() {
      var isPaid = paymentStatus.value === 'Paid';
      paymentMode.required = isPaid;
      paymentDate.required = isPaid;
    }
    paymentStatus.addEventListener('change', updatePaymentRequirements);
    updatePaymentRequirements();
  }

  var lastWorkingDate = document.getElementById('last_working_date');
  var relievingDate = document.getElementById('date_of_relieving');
  if (lastWorkingDate && relievingDate) {
    lastWorkingDate.addEventListener('change', function () {
      relievingDate.min = lastWorkingDate.value;
      if (relievingDate.value && relievingDate.value < lastWorkingDate.value) {
        relievingDate.value = lastWorkingDate.value;
      }
    });
  }

  var startDate = document.querySelector('[name="start_date"]');
  var endDate = document.querySelector('[name="end_date"]');
  if (startDate && endDate) {
    startDate.addEventListener('change', function () {
      endDate.min = startDate.value;
      if (endDate.value && endDate.value < startDate.value) endDate.value = startDate.value;
    });
  }

  var accountRole = document.getElementById('accountRole');
  var employeeField = document.getElementById('accountEmployeeField');
  if (accountRole && employeeField) {
    function updateEmployeeRequirement() {
      var employeeSelect = employeeField.querySelector('select');
      var required = accountRole.value === 'Manager' || accountRole.value === 'Employee';
      employeeField.hidden = !required;
      employeeSelect.required = required;
    }
    accountRole.addEventListener('change', updateEmployeeRequirement);
    updateEmployeeRequirement();
  }
});
