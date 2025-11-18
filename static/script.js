$(document).ready(function() {
  const table = $('#summaryTable').DataTable({
    columnDefs: [
      { type: 'num', targets: [5, 6, 7] }  // Pastikan kolom numerik diurutkan sebagai angka
    ]
  });

  $('#uploadForm').submit(function(e) {
    e.preventDefault();
    var formData = new FormData(this);

    $.ajax({
      url: '/upload',
      type: 'POST',
      data: formData,
      contentType: false,
      processData: false,
      success: function(response) {
        table.clear();
        response.preview.forEach(row => {
          table.row.add([
            row['Hub'],
            row['Area'],
            row['Nama'],
            row['ID Driver'],
            row['HK'],
            `<span data-order="${row['Total Basic Commission Value'] || 0}">${row['Total Basic Commission']}</span>`,
            `<span data-order="${row['Avg Per Day Value'] || 0}">${row['Avg Per Day Formatted']}</span>`,
            `<span data-order="${row['Total PPH21 Value'] || 0}">${row['Total PPH21']}</span>`
          ]);
        });
        table.draw();
        $('#summaryTableContainer').show();
        $('#downloadLink').attr('href', response.download_url);
        $('#downloadDailyLink').attr('href', response.download_daily_url);
      },
      error: function(xhr) {
        alert("Upload gagal: " + xhr.responseText);
      }
    });
  });
});
