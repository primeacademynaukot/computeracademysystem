<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>PRIME COMPUTER ACADEMY - Complete Management System</title>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    
    <!-- Firebase SDK -->
    <script src="https://www.gstatic.com/firebasejs/9.22.0/firebase-app-compat.js"></script>
    <script src="https://www.gstatic.com/firebasejs/9.22.0/firebase-auth-compat.js"></script>
    <script src="https://www.gstatic.com/firebasejs/9.22.0/firebase-database-compat.js"></script>
    <script src="https://www.gstatic.com/firebasejs/9.22.0/firebase-storage-compat.js"></script>
    
    <style>
        * {
            margin: 0;
            padding: 0;
            box-sizing: border-box;
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        }

        :root {
            --primary: #2c3e50;
            --secondary: #3498db;
            --accent: #e74c3c;
            --light: #ecf0f1;
            --dark: #2c3e50;
            --success: #2ecc71;
            --warning: #f39c12;
            --danger: #e74c3c;
            --gray: #95a5a6;
            --bg-color: #1a2a3a;
            --card-bg: rgba(255, 255, 255, 0.1);
            --text-color: #ecf0f1;
            --border-color: rgba(255, 255, 255, 0.1);
        }

        [data-theme="light"] {
            --bg-color: #f5f7fa;
            --card-bg: #ffffff;
            --text-color: #2c3e50;
            --border-color: #e0e0e0;
            --light: #2c3e50;
            --dark: #ecf0f1;
        }

        body {
            background: var(--bg-color);
            color: var(--text-color);
            min-height: 100vh;
            transition: all 0.3s ease;
        }

        .container {
            display: flex;
            min-height: 100vh;
        }

        /* Sidebar Styles */
        .sidebar {
            width: 280px;
            background: var(--primary);
            padding: 20px 0;
            box-shadow: 3px 0 10px rgba(0, 0, 0, 0.2);
            z-index: 100;
            transition: all 0.3s;
            overflow-y: auto;
            max-height: 100vh;
        }

        .logo {
            text-align: center;
            padding: 20px 10px;
            border-bottom: 1px solid var(--border-color);
            margin-bottom: 20px;
        }

        .logo h1 {
            font-size: 1.5rem;
            color: white;
            font-weight: 700;
        }

        .logo p {
            font-size: 0.8rem;
            color: var(--gray);
            margin-top: 5px;
        }

        .nav-links {
            list-style: none;
            padding: 0 15px;
        }

        .nav-links li {
            margin-bottom: 10px;
        }

        .nav-links a {
            display: flex;
            align-items: center;
            padding: 12px 15px;
            color: var(--light);
            text-decoration: none;
            border-radius: 5px;
            transition: all 0.3s;
        }

        .nav-links a:hover, .nav-links a.active {
            background: var(--secondary);
            color: white;
        }

        .nav-links i {
            margin-right: 10px;
            font-size: 1.2rem;
        }

        .login-btn {
            display: block;
            width: 80%;
            margin: 30px auto;
            padding: 12px;
            background: var(--secondary);
            color: white;
            border: none;
            border-radius: 5px;
            font-weight: 600;
            cursor: pointer;
            transition: all 0.3s;
            text-align: center;
            text-decoration: none;
        }

        .login-btn:hover {
            background: #2980b9;
            transform: translateY(-2px);
        }

        /* Main Content Styles */
        .main-content {
            flex: 1;
            padding: 20px;
            overflow-y: auto;
            max-height: 100vh;
        }

        .header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 30px;
            padding-bottom: 15px;
            border-bottom: 1px solid var(--border-color);
        }

        .header h2 {
            font-size: 1.8rem;
            font-weight: 600;
        }

        .user-info {
            display: flex;
            align-items: center;
            gap: 10px;
        }

        .user-info img {
            width: 40px;
            height: 40px;
            border-radius: 50%;
            object-fit: cover;
            border: 2px solid var(--secondary);
        }

        /* Theme Toggle */
        .theme-toggle {
            display: flex;
            align-items: center;
            gap: 10px;
            margin-right: 15px;
            cursor: pointer;
        }

        .theme-toggle i {
            font-size: 1.2rem;
        }

        /* Dashboard Cards */
        .dashboard-cards {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
            gap: 20px;
            margin-bottom: 30px;
        }

        .card {
            background: var(--card-bg);
            border-radius: 10px;
            padding: 20px;
            box-shadow: 0 4px 15px rgba(0, 0, 0, 0.1);
            transition: transform 0.3s;
            backdrop-filter: blur(10px);
        }

        .card:hover {
            transform: translateY(-5px);
        }

        .card-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 15px;
        }

        .card-header h3 {
            font-size: 1rem;
            color: var(--gray);
        }

        .card-header i {
            font-size: 1.5rem;
            color: var(--secondary);
        }

        .card-value {
            font-size: 2rem;
            font-weight: 700;
            margin-bottom: 5px;
        }

        .card-footer {
            font-size: 0.8rem;
            color: var(--gray);
        }

        /* Table Styles */
        .table-container {
            background: var(--card-bg);
            border-radius: 10px;
            overflow: hidden;
            box-shadow: 0 4px 15px rgba(0, 0, 0, 0.1);
            margin-bottom: 30px;
            backdrop-filter: blur(10px);
        }

        .table-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 20px;
            background: rgba(0, 0, 0, 0.2);
        }

        .table-header h3 {
            font-size: 1.2rem;
        }

        .btn {
            padding: 8px 15px;
            background: var(--secondary);
            color: white;
            border: none;
            border-radius: 5px;
            cursor: pointer;
            transition: all 0.3s;
            font-weight: 600;
            display: inline-flex;
            align-items: center;
            gap: 5px;
        }

        .btn:hover {
            background: #2980b9;
        }

        .btn-danger {
            background: var(--danger);
        }

        .btn-danger:hover {
            background: #c0392b;
        }

        .btn-success {
            background: var(--success);
        }

        .btn-success:hover {
            background: #27ae60;
        }

        .btn-warning {
            background: var(--warning);
        }

        .btn-warning:hover {
            background: #e67e22;
        }

        .btn-sm {
            padding: 5px 10px;
            font-size: 0.8rem;
        }

        table {
            width: 100%;
            border-collapse: collapse;
        }

        th, td {
            padding: 15px;
            text-align: left;
            border-bottom: 1px solid var(--border-color);
        }

        th {
            background: rgba(0, 0, 0, 0.2);
            font-weight: 600;
        }

        tr:hover {
            background: rgba(255, 255, 255, 0.05);
        }

        .action-buttons {
            display: flex;
            gap: 5px;
        }

        .action-btn {
            padding: 5px 10px;
            border: none;
            border-radius: 3px;
            cursor: pointer;
            font-size: 0.8rem;
        }

        /* Login Modal */
        .modal {
            display: none;
            position: fixed;
            top: 0;
            left: 0;
            width: 100%;
            height: 100%;
            background: rgba(0, 0, 0, 0.8);
            z-index: 1000;
            justify-content: center;
            align-items: center;
        }

        .modal-content {
            background: white;
            width: 400px;
            border-radius: 10px;
            overflow: hidden;
            box-shadow: 0 5px 20px rgba(0, 0, 0, 0.3);
            animation: modalAppear 0.3s ease-out;
        }

        @keyframes modalAppear {
            from { transform: scale(0.9); opacity: 0; }
            to { transform: scale(1); opacity: 1; }
        }

        .modal-header {
            background: var(--primary);
            color: white;
            padding: 20px;
            text-align: center;
        }

        .modal-body {
            padding: 30px;
        }

        .form-group {
            margin-bottom: 20px;
        }

        .form-group label {
            display: block;
            margin-bottom: 8px;
            color: var(--dark);
            font-weight: 600;
        }

        .form-control {
            width: 100%;
            padding: 12px;
            border: 1px solid #ddd;
            border-radius: 5px;
            font-size: 1rem;
        }

        .modal-footer {
            padding: 0 30px 30px;
            display: flex;
            justify-content: flex-end;
            gap: 10px;
        }

        /* Tabs */
        .tabs {
            display: flex;
            background: rgba(0, 0, 0, 0.2);
            border-radius: 5px 5px 0 0;
            overflow: hidden;
        }

        .tab {
            padding: 12px 20px;
            cursor: pointer;
            transition: all 0.3s;
        }

        .tab.active {
            background: var(--secondary);
        }

        .tab-content {
            display: none;
            padding: 20px;
        }

        .tab-content.active {
            display: block;
        }

        /* Status badges */
        .status-badge {
            padding: 5px 10px;
            border-radius: 20px;
            font-size: 0.8rem;
            font-weight: 600;
        }

        .status-active {
            background: var(--success);
            color: white;
        }

        .status-inactive {
            background: var(--gray);
            color: white;
        }

        /* Search and filter */
        .search-box {
            display: flex;
            gap: 10px;
            margin-bottom: 20px;
        }

        .search-input {
            flex: 1;
            padding: 10px;
            border: 1px solid var(--border-color);
            border-radius: 5px;
            background: var(--card-bg);
            color: var(--text-color);
        }

        /* Responsive */
        @media (max-width: 992px) {
            .container {
                flex-direction: column;
            }
            .sidebar {
                width: 100%;
                height: auto;
            }
            .nav-links {
                display: flex;
                overflow-x: auto;
            }
            .nav-links li {
                flex: 0 0 auto;
                margin-bottom: 0;
            }
        }

        @media (max-width: 768px) {
            .dashboard-cards {
                grid-template-columns: 1fr;
            }
            table {
                display: block;
                overflow-x: auto;
            }
            .modal-content {
                width: 95%;
            }
        }

        /* Toast notifications */
        .toast {
            position: fixed;
            bottom: 20px;
            right: 20px;
            padding: 15px 20px;
            background: var(--success);
            color: white;
            border-radius: 5px;
            box-shadow: 0 3px 10px rgba(0, 0, 0, 0.2);
            z-index: 1001;
            transform: translateY(100px);
            opacity: 0;
            transition: all 0.3s;
        }

        .toast.show {
            transform: translateY(0);
            opacity: 1;
        }

        .toast.error {
            background: var(--danger);
        }

        /* Chart Container */
        .chart-container {
            background: var(--card-bg);
            border-radius: 10px;
            padding: 20px;
            margin-bottom: 20px;
            backdrop-filter: blur(10px);
        }

        /* Shift Badges */
        .shift-badge {
            display: inline-block;
            padding: 4px 10px;
            border-radius: 15px;
            font-size: 0.75rem;
            font-weight: 600;
            margin-right: 5px;
        }

        .shift-1 { background: #3498db; color: white; }
        .shift-2 { background: #2ecc71; color: white; }
        .shift-3 { background: #e74c3c; color: white; }
        .shift-4 { background: #f39c12; color: white; }
        .shift-5 { background: #9b59b6; color: white; }
        .shift-6 { background: #1abc9c; color: white; }
        .shift-7 { background: #34495e; color: white; }
        .shift-8 { background: #d35400; color: white; }
        .shift-9 { background: #16a085; color: white; }
        .shift-10 { background: #8e44ad; color: white; }
        
        /* Due Date Styles */
        .due-date {
            font-size: 0.85rem;
            color: var(--warning);
            font-weight: 600;
        }
        
        .overdue {
            color: var(--danger);
        }
        
        /* Loading Spinner */
        .loading {
            display: inline-block;
            width: 20px;
            height: 20px;
            border: 3px solid rgba(255,255,255,.3);
            border-radius: 50%;
            border-top-color: #fff;
            animation: spin 1s ease-in-out infinite;
        }
        
        @keyframes spin {
            to { transform: rotate(360deg); }
        }

        /* Shift Cards */
        .shifts-container {
            display: grid;
            grid-template-columns: repeat(auto-fill, minmax(300px, 1fr));
            gap: 20px;
            padding: 20px;
        }

        .shift-card {
            background: var(--card-bg);
            border-radius: 10px;
            padding: 20px;
            box-shadow: 0 4px 15px rgba(0, 0, 0, 0.1);
            transition: transform 0.3s;
            backdrop-filter: blur(10px);
        }

        .shift-card:hover {
            transform: translateY(-5px);
        }

        .shift-card-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 15px;
            padding-bottom: 10px;
            border-bottom: 1px solid var(--border-color);
        }

        .shift-card-title {
            font-size: 1.3rem;
            font-weight: 600;
        }

        .shift-card-body {
            margin-bottom: 15px;
        }

        .shift-card-footer {
            display: flex;
            justify-content: space-between;
            align-items: center;
        }

        .shift-stats {
            font-size: 0.9rem;
            color: var(--gray);
        }

        .progress-bar {
            height: 8px;
            background: rgba(255, 255, 255, 0.2);
            border-radius: 4px;
            overflow: hidden;
            margin-top: 5px;
        }

        .progress {
            height: 100%;
            background: var(--success);
            border-radius: 4px;
        }

        /* Shift Students List */
        .shift-students-list {
            margin-top: 15px;
            max-height: 200px;
            overflow-y: auto;
        }
        
        .student-item {
            display: flex;
            justify-content: space-between;
            align-items: center;
            padding: 8px 0;
            border-bottom: 1px solid var(--border-color);
        }
        
        .student-item:last-child {
            border-bottom: none;
        }
        
        .student-info {
            flex: 1;
        }
        
        .student-name {
            font-weight: 600;
        }
        
        .student-details {
            font-size: 0.8rem;
            color: var(--gray);
        }
        
        .student-status {
            font-size: 0.75rem;
            padding: 3px 8px;
            border-radius: 10px;
        }
        
        .status-paid {
            background: var(--success);
            color: white;
        }
        
        .status-pending {
            background: var(--warning);
            color: white;
        }
        
        .no-students {
            text-align: center;
            color: var(--gray);
            font-style: italic;
            padding: 10px 0;
        }
        
        .shift-time, .shift-duration {
            margin-bottom: 5px;
        }
        
        .form-row {
            display: flex;
            gap: 15px;
        }
        
        .form-row .form-group {
            flex: 1;
        }
    </style>
</head>
<body>
    <!-- Login Modal -->
    <div class="modal" id="loginModal">
        <div class="modal-content">
            <div class="modal-header">
                <h2><i class="fas fa-lock"></i> Admin Login</h2>
            </div>
            <div class="modal-body">
                <div class="form-group">
                    <label for="email">Email:</label>
                    <input type="email" id="email" class="form-control" placeholder="Enter your email" value="prime.can.nkt@gmail.com">
                </div>
                <div class="form-group">
                    <label for="password">Password:</label>
                    <input type="password" id="password" class="form-control" placeholder="Enter your password" value="wassay123">
                </div>
                <div class="error-message" id="loginError"></div>
            </div>
            <div class="modal-footer">
                <button class="btn btn-danger" id="closeModal">Close</button>
                <button class="btn btn-success" id="loginSubmit">Login</button>
            </div>
        </div>
    </div>

    <!-- Admin Dashboard -->
    <div class="container" id="adminDashboard" style="display: none;">
        <!-- Sidebar -->
        <div class="sidebar">
            <div class="logo">
                <h1>PRIME COMPUTER ACADEMY</h1>
                <p>NAUKOT</p>
            </div>
            
            <ul class="nav-links">
                <li><a href="#" class="active" data-tab="dashboard-tab"><i class="fas fa-tachometer-alt"></i> Dashboard</a></li>
                <li><a href="#" data-tab="students-tab"><i class="fas fa-user-graduate"></i> Students Management</a></li>
                <li><a href="#" data-tab="teachers-tab"><i class="fas fa-chalkboard-teacher"></i> Teachers Management</a></li>
                <li><a href="#" data-tab="fees-tab"><i class="fas fa-file-invoice-dollar"></i> Fee Payments</a></li>
                <li><a href="#" data-tab="attendance-tab"><i class="fas fa-calendar-check"></i> Attendance</a></li>
                <li><a href="#" data-tab="shifts-tab"><i class="fas fa-clock"></i> Shift Management</a></li>
                <li><a href="#" data-tab="reports-tab"><i class="fas fa-chart-bar"></i> Reports</a></li>
                <li><a href="#" data-tab="settings-tab"><i class="fas fa-cog"></i> Settings</a></li>
            </ul>
            
            <a href="#" class="login-btn" id="logoutBtn">
                <i class="fas fa-sign-out-alt"></i> Logout
            </a>
        </div>
        
        <!-- Main Content -->
        <div class="main-content">
            <div class="header">
                <h2 id="pageTitle">Dashboard</h2>
                <div class="user-info">
                    <div class="theme-toggle" id="themeToggle">
                        <i class="fas fa-moon"></i>
                        <span>Dark Mode</span>
                    </div>
                    <img src="https://ui-avatars.com/api/?name=Admin&background=3498db&color=fff" alt="Admin">
                    <span>Admin</span>
                </div>
            </div>
            
            <!-- Dashboard Tab -->
            <div class="tab-content active" id="dashboard-tab">
                <!-- Stats Overview -->
                <div class="dashboard-cards">
                    <div class="card">
                        <div class="card-header">
                            <h3>Total Students</h3>
                            <i class="fas fa-user-graduate"></i>
                        </div>
                        <div class="card-value" id="totalStudents">0</div>
                        <div class="card-footer" id="studentsChange">Loading...</div>
                    </div>
                    
                    <div class="card">
                        <div class="card-header">
                            <h3>Total Teachers</h3>
                            <i class="fas fa-chalkboard-teacher"></i>
                        </div>
                        <div class="card-value" id="totalTeachers">0</div>
                        <div class="card-footer" id="teachersChange">Loading...</div>
                    </div>
                    
                    <div class="card">
                        <div class="card-header">
                            <h3>Daily Fees Received</h3>
                            <i class="fas fa-money-bill-wave"></i>
                        </div>
                        <div class="card-value" id="dailyFees">₹0</div>
                        <div class="card-footer" id="dailyFeesChange">Loading...</div>
                    </div>
                    
                    <div class="card">
                        <div class="card-header">
                            <h3>Monthly Fee Received</h3>
                            <i class="fas fa-wallet"></i>
                        </div>
                        <div class="card-value" id="monthlyFees">₹0</div>
                        <div class="card-footer" id="monthlyFeesChange">Loading...</div>
                    </div>
                </div>
                
                <!-- Charts -->
                <div class="dashboard-cards">
                    <div class="chart-container">
                        <h3>Student Fee Status</h3>
                        <canvas id="feeStatusChart" height="200"></canvas>
                    </div>
                    <div class="chart-container">
                        <h3>Fee Collection Trend</h3>
                        <canvas id="feeChart" height="200"></canvas>
                    </div>
                </div>
                
                <!-- Recent Activity -->
                <div class="table-container">
                    <div class="table-header">
                        <h3>Recent Activity</h3>
                        <button class="btn" id="viewAllActivity"><i class="fas fa-list"></i> View All</button>
                    </div>
                    <table>
                        <thead>
                            <tr>
                                <th>Date</th>
                                <th>Activity</th>
                                <th>User</th>
                                <th>Details</th>
                            </tr>
                        </thead>
                        <tbody id="recentActivityTable">
                            <tr><td colspan="4" style="text-align: center;">Loading...</td></tr>
                        </tbody>
                    </table>
                </div>
                
                <!-- Non Pay Students Table -->
                <div class="table-container">
                    <div class="table-header">
                        <h3>Non Pay Students</h3>
                        <button class="btn btn-success" id="exportNonPay"><i class="fas fa-file-excel"></i> Export to Excel</button>
                    </div>
                    <table>
                        <thead>
                            <tr>
                                <th>S.No</th>
                                <th>Name</th>
                                <th>Father Name</th>
                                <th>Phone No</th>
                                <th>Admission Date</th>
                                <th>Fee Due Date</th>
                                <th>Shift</th>
                                <th>Action</th>
                            </tr>
                        </thead>
                        <tbody id="nonPayStudentsTable">
                            <tr><td colspan="8" style="text-align: center;">Loading...</td></tr>
                        </tbody>
                    </table>
                </div>
            </div>
            
            <!-- Students Management Tab -->
            <div class="tab-content" id="students-tab">
                <div class="table-container">
                    <div class="table-header">
                        <h3>Students Management</h3>
                        <button class="btn" id="addStudentBtn"><i class="fas fa-plus"></i> Add Student</button>
                    </div>
                    <div class="search-box">
                        <input type="text" class="search-input" id="studentSearch" placeholder="Search students...">
                        <button class="btn" id="searchStudentBtn"><i class="fas fa-search"></i> Search</button>
                        <select class="search-input" id="studentStatusFilter">
                            <option value="">All Status</option>
                            <option value="active">Active</option>
                            <option value="inactive">Inactive</option>
                        </select>
                        <select class="search-input" id="studentFeeStatusFilter">
                            <option value="">All Fee Status</option>
                            <option value="paid">Paid</option>
                            <option value="pending">Pending</option>
                        </select>
                        <select class="search-input" id="studentShiftFilter">
                            <option value="">All Shifts</option>
                            <option value="Shift I">Shift I</option>
                            <option value="Shift II">Shift II</option>
                            <option value="Shift III">Shift III</option>
                            <option value="Shift IV">Shift IV</option>
                            <option value="Shift V">Shift V</option>
                            <option value="Shift VI">Shift VI</option>
                            <option value="Shift VII">Shift VII</option>
                            <option value="Shift VIII">Shift VIII</option>
                            <option value="Shift IX">Shift IX</option>
                            <option value="Shift X">Shift X</option>
                        </select>
                    </div>
                    <table>
                        <thead>
                            <tr>
                                <th>S.No</th>
                                <th>Name</th>
                                <th>Father Name</th>
                                <th>Phone No</th>
                                <th>Address</th>
                                <th>Admission Date</th>
                                <th>Fee Due Date</th>
                                <th>Shift</th>
                                <th>Username</th>
                                <th>Status</th>
                                <th>Fee Status</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody id="studentsTable">
                            <tr><td colspan="12" style="text-align: center;">Loading...</td></tr>
                        </tbody>
                    </table>
                </div>
            </div>
            
            <!-- Teachers Management Tab -->
            <div class="tab-content" id="teachers-tab">
                <div class="table-container">
                    <div class="table-header">
                        <h3>Teachers Management</h3>
                        <button class="btn" id="addTeacherBtn"><i class="fas fa-plus"></i> Add Teacher</button>
                    </div>
                    <div class="search-box">
                        <input type="text" class="search-input" id="teacherSearch" placeholder="Search teachers...">
                        <button class="btn" id="searchTeacherBtn"><i class="fas fa-search"></i> Search</button>
                    </div>
                    <div id="teachersContainer">
                        <div style="text-align: center; padding: 20px; color: var(--gray);">Loading...</div>
                    </div>
                </div>
            </div>
            
            <!-- Fee Payments Tab -->
            <div class="tab-content" id="fees-tab">
                <div class="table-container">
                    <div class="table-header">
                        <h3>Fee Payments</h3>
                        <button class="btn" id="recordPaymentBtn"><i class="fas fa-money-bill-wave"></i> Record Payment</button>
                    </div>
                    <div class="search-box">
                        <input type="text" class="search-input" id="paymentSearch" placeholder="Search payments...">
                        <input type="date" class="search-input" id="paymentDateFrom" placeholder="From Date">
                        <input type="date" class="search-input" id="paymentDateTo" placeholder="To Date">
                        <button class="btn" id="searchPaymentBtn"><i class="fas fa-search"></i> Search</button>
                    </div>
                    <table>
                        <thead>
                            <tr>
                                <th>S.No</th>
                                <th>Student Name</th>
                                <th>Father Name</th>
                                <th>Phone No</th>
                                <th>Amount</th>
                                <th>Payment Date</th>
                                <th>Method</th>
                                <th>Shift</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody id="paymentsTable">
                            <tr><td colspan="9" style="text-align: center;">Loading...</td></tr>
                        </tbody>
                    </table>
                </div>
            </div>
            
            <!-- Attendance Tab -->
            <div class="tab-content" id="attendance-tab">
                <div class="table-container">
                    <div class="table-header">
                        <h3>Attendance Management</h3>
                        <button class="btn" id="markAttendanceBtn"><i class="fas fa-calendar-plus"></i> Mark Attendance</button>
                    </div>
                    
                    <div class="search-box">
                        <input type="date" class="search-input" id="attendanceDate" value="">
                        <select class="search-input" id="attendanceType">
                            <option value="student">Student Attendance</option>
                            <option value="teacher">Teacher Attendance</option>
                        </select>
                        <select class="search-input" id="attendanceShiftFilter">
                            <option value="">All Shifts</option>
                            <option value="Shift I">Shift I</option>
                            <option value="Shift II">Shift II</option>
                            <option value="Shift III">Shift III</option>
                            <option value="Shift IV">Shift IV</option>
                            <option value="Shift V">Shift V</option>
                            <option value="Shift VI">Shift VI</option>
                            <option value="Shift VII">Shift VII</option>
                            <option value="Shift VIII">Shift VIII</option>
                            <option value="Shift IX">Shift IX</option>
                            <option value="Shift X">Shift X</option>
                        </select>
                        <button class="btn" id="loadAttendanceBtn"><i class="fas fa-sync"></i> Load</button>
                    </div>
                    
                    <table class="attendance-table">
                        <thead>
                            <tr>
                                <th>S.No</th>
                                <th>Name</th>
                                <th>Type</th>
                                <th>Date</th>
                                <th>Shift</th>
                                <th>Status</th>
                                <th>Time In</th>
                                <th>Time Out</th>
                                <th>Actions</th>
                            </tr>
                        </thead>
                        <tbody id="attendanceTable">
                            <tr><td colspan="9" style="text-align: center;">Loading...</td></tr>
                        </tbody>
                    </table>
                </div>
            </div>
            
            <!-- Shift Management Tab -->
            <div class="tab-content" id="shifts-tab">
                <div class="table-container">
                    <div class="table-header">
                        <h3>Shift Management</h3>
                        <button class="btn" id="addShiftBtn"><i class="fas fa-plus"></i> Add New Shift</button>
                    </div>
                    
                    <div class="shifts-container" id="shiftsContainer">
                        <!-- Shift cards will be loaded here -->
                    </div>
                </div>
            </div>
            
            <!-- Reports Tab -->
            <div class="tab-content" id="reports-tab">
                <div class="dashboard-cards">
                    <div class="card">
                        <div class="card-header">
                            <h3>Generate Reports</h3>
                            <i class="fas fa-file-excel"></i>
                        </div>
                        <div class="card-value">Excel Reports</div>
                        <div class="card-footer">Export data to Excel format</div>
                    </div>
                    <div class="card">
                        <div class="card-header">
                            <h3>Analytics</h3>
                            <i class="fas fa-chart-pie"></i>
                        </div>
                        <div class="card-value">Data Analytics</div>
                        <div class="card-footer">View detailed analytics</div>
                    </div>
                </div>
                
                <div class="table-container">
                    <div class="table-header">
                        <h3>Report Options</h3>
                    </div>
                    <div style="padding: 20px;">
                        <div class="form-group">
                            <label for="reportType">Select Report Type:</label>
                            <select id="reportType" class="form-control">
                                <option value="all-students">All Students</option>
                                <option value="non-fee-pay">Non Fee Pay Students</option>
                                <option value="fee-pay">Fee Pay Students</option>
                                <option value="teachers">Teachers Report</option>
                                <option value="attendance">Attendance Report</option>
                                <option value="revenue">Revenue Report</option>
                                <option value="shifts">Shift Report</option>
                            </select>
                        </div>
                        <div class="form-group">
                            <label for="dateRange">Date Range (Optional):</label>
                            <div style="display: flex; gap: 10px;">
                                <input type="date" id="startDate" class="form-control">
                                <input type="date" id="endDate" class="form-control">
                            </div>
                        </div>
                        <button class="btn btn-success" id="generateReportBtn"><i class="fas fa-download"></i> Generate Report</button>
                    </div>
                </div>
            </div>
            
            <!-- Settings Tab -->
            <div class="tab-content" id="settings-tab">
                <div class="table-container">
                    <div class="table-header">
                        <h3>System Settings</h3>
                    </div>
                    <div style="padding: 20px;">
                        <div class="form-group">
                            <label for="instituteName">Institute Name:</label>
                            <input type="text" id="instituteName" class="form-control" value="PRIME COMPUTER ACADEMY NAUKOT">
                        </div>
                        <div class="form-group">
                            <label for="instituteAddress">Institute Address:</label>
                            <textarea id="instituteAddress" class="form-control" rows="3">Main Road, Naukot, Pakistan</textarea>
                        </div>
                        <div class="form-group">
                            <label for="institutePhone">Institute Phone:</label>
                            <input type="text" id="institutePhone" class="form-control" value="+92 300 1234567">
                        </div>
                        <div class="form-group">
                            <label for="feeAmount">Default Monthly Fee Amount:</label>
                            <input type="number" id="feeAmount" class="form-control" value="1500">
                        </div>
                        <div class="form-group">
                            <label for="currency">Currency:</label>
                            <select id="currency" class="form-control">
                                <option value="PKR">PKR - Pakistani Rupee</option>
                                <option value="USD">USD - US Dollar</option>
                                <option value="EUR">EUR - Euro</option>
                            </select>
                        </div>
                        <button class="btn btn-success" id="saveSettingsBtn"><i class="fas fa-save"></i> Save Settings</button>
                    </div>
                </div>
            </div>
        </div>
    </div>

    <!-- Add Student Modal -->
    <div class="modal" id="addStudentModal">
        <div class="modal-content">
            <div class="modal-header">
                <h2>Add New Student</h2>
            </div>
            <div class="modal-body">
                <div class="form-row">
                    <div class="form-group">
                        <label for="studentName">Student Name:</label>
                        <input type="text" id="studentName" class="form-control" placeholder="Enter student name">
                    </div>
                    <div class="form-group">
                        <label for="fatherName">Father Name:</label>
                        <input type="text" id="fatherName" class="form-control" placeholder="Enter father name">
                    </div>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="phoneNo">Phone No:</label>
                        <input type="text" id="phoneNo" class="form-control" placeholder="Enter phone number">
                    </div>
                    <div class="form-group">
                        <label for="gender">Gender:</label>
                        <select id="gender" class="form-control">
                            <option value="Male">Male</option>
                            <option value="Female">Female</option>
                        </select>
                    </div>
                </div>
                <div class="form-group">
                    <label for="address">Address:</label>
                    <input type="text" id="address" class="form-control" placeholder="Enter address">
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="admissionDate">Admission Date:</label>
                        <input type="date" id="admissionDate" class="form-control">
                    </div>
                    <div class="form-group">
                        <label for="shift">Shift:</label>
                        <select id="shift" class="form-control">
                            <option value="Shift I">Shift I (9:00 AM - 10:00 AM)</option>
                            <option value="Shift II">Shift II (10:00 AM - 11:00 AM)</option>
                            <option value="Shift III">Shift III (11:00 AM - 12:00 PM)</option>
                            <option value="Shift IV">Shift IV (12:00 PM - 1:00 PM)</option>
                            <option value="Shift V">Shift V (1:00 PM - 2:00 PM)</option>
                            <option value="Shift VI">Shift VI (2:00 PM - 3:00 PM)</option>
                            <option value="Shift VII">Shift VII (3:00 PM - 4:00 PM)</option>
                            <option value="Shift VIII">Shift VIII (4:00 PM - 5:00 PM)</option>
                            <option value="Shift IX">Shift IX (6:00 PM - 7:00 PM)</option>
                            <option value="Shift X">Shift X (7:00 PM - 8:00 PM)</option>
                        </select>
                    </div>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="studentUsername">Username:</label>
                        <input type="text" id="studentUsername" class="form-control" placeholder="Generate username automatically">
                    </div>
                    <div class="form-group">
                        <label for="studentPassword">Password:</label>
                        <input type="text" id="studentPassword" class="form-control" placeholder="Generate password automatically">
                    </div>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <button class="btn btn-warning" id="generateCredentialsBtn">
                            <i class="fas fa-key"></i> Generate Credentials
                        </button>
                    </div>
                </div>
            </div>
            <div class="modal-footer">
                <button class="btn btn-danger" id="closeStudentModal">Close</button>
                <button class="btn btn-success" id="saveStudent">Save Student</button>
            </div>
        </div>
    </div>

    <!-- Edit Student Modal -->
    <div class="modal" id="editStudentModal">
        <div class="modal-content">
            <div class="modal-header">
                <h2>Edit Student</h2>
            </div>
            <div class="modal-body">
                <input type="hidden" id="editStudentId">
                <div class="form-row">
                    <div class="form-group">
                        <label for="editStudentName">Student Name:</label>
                        <input type="text" id="editStudentName" class="form-control" placeholder="Enter student name">
                    </div>
                    <div class="form-group">
                        <label for="editFatherName">Father Name:</label>
                        <input type="text" id="editFatherName" class="form-control" placeholder="Enter father name">
                    </div>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="editPhoneNo">Phone No:</label>
                        <input type="text" id="editPhoneNo" class="form-control" placeholder="Enter phone number">
                    </div>
                    <div class="form-group">
                        <label for="editGender">Gender:</label>
                        <select id="editGender" class="form-control">
                            <option value="Male">Male</option>
                            <option value="Female">Female</option>
                        </select>
                    </div>
                </div>
                <div class="form-group">
                    <label for="editAddress">Address:</label>
                    <input type="text" id="editAddress" class="form-control" placeholder="Enter address">
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="editAdmissionDate">Admission Date:</label>
                        <input type="date" id="editAdmissionDate" class="form-control">
                    </div>
                    <div class="form-group">
                        <label for="editShift">Shift:</label>
                        <select id="editShift" class="form-control">
                            <option value="Shift I">Shift I (9:00 AM - 10:00 AM)</option>
                            <option value="Shift II">Shift II (10:00 AM - 11:00 AM)</option>
                            <option value="Shift III">Shift III (11:00 AM - 12:00 PM)</option>
                            <option value="Shift IV">Shift IV (12:00 PM - 1:00 PM)</option>
                            <option value="Shift V">Shift V (1:00 PM - 2:00 PM)</option>
                            <option value="Shift VI">Shift VI (2:00 PM - 3:00 PM)</option>
                            <option value="Shift VII">Shift VII (3:00 PM - 4:00 PM)</option>
                            <option value="Shift VIII">Shift VIII (4:00 PM - 5:00 PM)</option>
                            <option value="Shift IX">Shift IX (6:00 PM - 7:00 PM)</option>
                            <option value="Shift X">Shift X (7:00 PM - 8:00 PM)</option>
                        </select>
                    </div>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="editStudentUsername">Username:</label>
                        <input type="text" id="editStudentUsername" class="form-control" placeholder="Student username">
                    </div>
                    <div class="form-group">
                        <label for="editStudentPassword">Password:</label>
                        <input type="text" id="editStudentPassword" class="form-control" placeholder="Student password">
                    </div>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="editStatus">Status:</label>
                        <select id="editStatus" class="form-control">
                            <option value="active">Active</option>
                            <option value="inactive">Inactive</option>
                        </select>
                    </div>
                    <div class="form-group">
                        <label for="editFeeStatus">Fee Status:</label>
                        <select id="editFeeStatus" class="form-control">
                            <option value="true">Paid</option>
                            <option value="false">Pending</option>
                        </select>
                    </div>
                </div>
            </div>
            <div class="modal-footer">
                <button class="btn btn-danger" id="closeEditStudentModal">Close</button>
                <button class="btn btn-success" id="updateStudent">Update Student</button>
            </div>
        </div>
    </div>

    <!-- Add Teacher Modal -->
    <div class="modal" id="addTeacherModal">
        <div class="modal-content">
            <div class="modal-header">
                <h2>Add New Teacher</h2>
            </div>
            <div class="modal-body">
                <div class="form-row">
                    <div class="form-group">
                        <label for="teacherName">Teacher Name:</label>
                        <input type="text" id="teacherName" class="form-control" placeholder="Enter teacher name">
                    </div>
                    <div class="form-group">
                        <label for="teacherEmail">Email:</label>
                        <input type="email" id="teacherEmail" class="form-control" placeholder="Enter email">
                    </div>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="teacherPhone">Phone No:</label>
                        <input type="text" id="teacherPhone" class="form-control" placeholder="Enter phone number">
                    </div>
                    <div class="form-group">
                        <label for="teacherSubject">Subject:</label>
                        <input type="text" id="teacherSubject" class="form-control" placeholder="Enter subject">
                    </div>
                </div>
                <div class="form-group">
                    <label for="teacherQualification">Qualification:</label>
                    <input type="text" id="teacherQualification" class="form-control" placeholder="Enter qualification">
                </div>
            </div>
            <div class="modal-footer">
                <button class="btn btn-danger" id="closeTeacherModal">Close</button>
                <button class="btn btn-success" id="saveTeacher">Save Teacher</button>
            </div>
        </div>
    </div>

    <!-- Record Payment Modal -->
    <div class="modal" id="recordPaymentModal">
        <div class="modal-content">
            <div class="modal-header">
                <h2>Record Fee Payment</h2>
            </div>
            <div class="modal-body">
                <div class="form-group">
                    <label for="paymentStudent">Select Student:</label>
                    <select id="paymentStudent" class="form-control">
                        <option value="">Select a student</option>
                    </select>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="paymentAmount">Amount:</label>
                        <input type="number" id="paymentAmount" class="form-control" placeholder="Enter payment amount">
                    </div>
                    <div class="form-group">
                        <label for="paymentDate">Payment Date:</label>
                        <input type="date" id="paymentDate" class="form-control">
                    </div>
                </div>
                <div class="form-group">
                    <label for="paymentMethod">Payment Method:</label>
                    <select id="paymentMethod" class="form-control">
                        <option value="Cash">Cash</option>
                        <option value="Bank Transfer">Bank Transfer</option>
                        <option value="Online Payment">Online Payment</option>
                    </select>
                </div>
            </div>
            <div class="modal-footer">
                <button class="btn btn-danger" id="closePaymentModal">Close</button>
                <button class="btn btn-success" id="savePayment">Record Payment</button>
            </div>
        </div>
    </div>

    <!-- Mark Attendance Modal -->
    <div class="modal" id="markAttendanceModal">
        <div class="modal-content">
            <div class="modal-header">
                <h2>Mark Attendance</h2>
            </div>
            <div class="modal-body">
                <div class="form-group">
                    <label for="attendanceTypeSelect">Type:</label>
                    <select id="attendanceTypeSelect" class="form-control">
                        <option value="student">Student</option>
                        <option value="teacher">Teacher</option>
                    </select>
                </div>
                <div class="form-group" id="attendanceStudentGroup">
                    <label for="attendanceStudent">Select Student:</label>
                    <select id="attendanceStudent" class="form-control">
                        <option value="">Select a student</option>
                    </select>
                </div>
                <div class="form-group" id="attendanceTeacherGroup" style="display: none;">
                    <label for="attendanceTeacher">Select Teacher:</label>
                    <select id="attendanceTeacher" class="form-control">
                        <option value="">Select a teacher</option>
                    </select>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="attendanceModalDate">Date:</label>
                        <input type="date" id="attendanceModalDate" class="form-control">
                    </div>
                    <div class="form-group">
                        <label for="attendanceStatus">Status:</label>
                        <select id="attendanceStatus" class="form-control">
                            <option value="present">Present</option>
                            <option value="absent">Absent</option>
                        </select>
                    </div>
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="timeIn">Time In:</label>
                        <input type="time" id="timeIn" class="form-control">
                    </div>
                    <div class="form-group">
                        <label for="timeOut">Time Out:</label>
                        <input type="time" id="timeOut" class="form-control">
                    </div>
                </div>
            </div>
            <div class="modal-footer">
                <button class="btn btn-danger" id="closeAttendanceModal">Close</button>
                <button class="btn btn-success" id="saveAttendance">Save Attendance</button>
            </div>
        </div>
    </div>

    <!-- Add Shift Modal -->
    <div class="modal" id="addShiftModal">
        <div class="modal-content">
            <div class="modal-header">
                <h2 id="shiftModalTitle">Add New Shift</h2>
            </div>
            <div class="modal-body">
                <input type="hidden" id="shiftId">
                <div class="form-group">
                    <label for="shiftName">Shift Name:</label>
                    <input type="text" id="shiftName" class="form-control" placeholder="Enter shift name">
                </div>
                <div class="form-row">
                    <div class="form-group">
                        <label for="startTime">Start Time:</label>
                        <input type="time" id="startTime" class="form-control">
                    </div>
                    <div class="form-group">
                        <label for="endTime">End Time:</label>
                        <input type="time" id="endTime" class="form-control">
                    </div>
                </div>
                <div class="form-group">
                    <label for="shiftCapacity">Capacity:</label>
                    <input type="number" id="shiftCapacity" class="form-control" placeholder="Enter shift capacity">
                </div>
                <div class="form-group">
                    <label for="shiftDuration">Duration:</label>
                    <input type="text" id="shiftDuration" class="form-control" placeholder="e.g., 1 hour">
                </div>
            </div>
            <div class="modal-footer">
                <button class="btn btn-danger" id="closeShiftModal">Close</button>
                <button class="btn btn-success" id="saveShift">Save Shift</button>
            </div>
        </div>
    </div>

    <!-- Toast Notification -->
    <div class="toast" id="toast"></div>

    <script>
        // Firebase Configuration
        const firebaseConfig = {
            apiKey: "AIzaSyCIoEgT6_GJVsF0QSdDJ9q_v8piU_8JH7Y",
            authDomain: "academy-505fe.firebaseapp.com",
            databaseURL: "https://academy-505fe-default-rtdb.firebaseio.com",
            projectId: "academy-505fe",
            storageBucket: "academy-505fe.firebasestorage.app",
            messagingSenderId: "1056942142897",
            appId: "1:1056942142897:web:71f0ddfb31ffd0a89e7990",
            measurementId: "G-K3P7SHFX59"
        };

        // Initialize Firebase
        firebase.initializeApp(firebaseConfig);
        const database = firebase.database();

        // Global variables
        let students = [];
        let teachers = [];
        let payments = [];
        let attendance = [];
        let shifts = [];
        let settings = {};
        let activities = [];

        // DOM Elements
        const loginModal = document.getElementById('loginModal');
        const adminDashboard = document.getElementById('adminDashboard');
        const loginBtn = document.getElementById('loginSubmit');
        const closeModal = document.getElementById('closeModal');
        const logoutBtn = document.getElementById('logoutBtn');
        const toast = document.getElementById('toast');
        const themeToggle = document.getElementById('themeToggle');
        
        // Tab elements
        const tabLinks = document.querySelectorAll('.nav-links a');
        const tabContents = document.querySelectorAll('.tab-content');
        const pageTitle = document.getElementById('pageTitle');
        
        // Modal elements
        const addStudentBtn = document.getElementById('addStudentBtn');
        const addStudentModal = document.getElementById('addStudentModal');
        const closeStudentModal = document.getElementById('closeStudentModal');
        const saveStudent = document.getElementById('saveStudent');
        const generateCredentialsBtn = document.getElementById('generateCredentialsBtn');
        
        const editStudentModal = document.getElementById('editStudentModal');
        const closeEditStudentModal = document.getElementById('closeEditStudentModal');
        const updateStudent = document.getElementById('updateStudent');
        
        const addTeacherBtn = document.getElementById('addTeacherBtn');
        const addTeacherModal = document.getElementById('addTeacherModal');
        const closeTeacherModal = document.getElementById('closeTeacherModal');
        const saveTeacher = document.getElementById('saveTeacher');
        
        const recordPaymentBtn = document.getElementById('recordPaymentBtn');
        const recordPaymentModal = document.getElementById('recordPaymentModal');
        const closePaymentModal = document.getElementById('closePaymentModal');
        const savePayment = document.getElementById('savePayment');
        
        const markAttendanceBtn = document.getElementById('markAttendanceBtn');
        const markAttendanceModal = document.getElementById('markAttendanceModal');
        const closeAttendanceModal = document.getElementById('closeAttendanceModal');
        const saveAttendance = document.getElementById('saveAttendance');
        
        const addShiftBtn = document.getElementById('addShiftBtn');
        const addShiftModal = document.getElementById('addShiftModal');
        const closeShiftModal = document.getElementById('closeShiftModal');
        const saveShift = document.getElementById('saveShift');
        
        // Report elements
        const generateReportBtn = document.getElementById('generateReportBtn');
        
        // Settings elements
        const saveSettingsBtn = document.getElementById('saveSettingsBtn');

        // Initialize the application
        function init() {
            // Show login modal on page load
            loginModal.style.display = 'flex';
            adminDashboard.style.display = 'none';
            
            // Set current date for forms
            document.getElementById('admissionDate').valueAsDate = new Date();
            document.getElementById('paymentDate').valueAsDate = new Date();
            document.getElementById('attendanceDate').valueAsDate = new Date();
            document.getElementById('attendanceModalDate').valueAsDate = new Date();
            
            // Load initial data from Firebase
            loadInitialData();
            
            // Set up event listeners
            setupEventListeners();
            
            // Initialize theme
            initTheme();
        }

        // Initialize theme
        function initTheme() {
            const savedTheme = localStorage.getItem('theme') || 'dark';
            document.body.setAttribute('data-theme', savedTheme);
            updateThemeToggle(savedTheme);
        }

        // Update theme toggle
        function updateThemeToggle(theme) {
            const icon = themeToggle.querySelector('i');
            const text = themeToggle.querySelector('span');
            
            if (theme === 'light') {
                icon.className = 'fas fa-sun';
                text.textContent = 'Light Mode';
            } else {
                icon.className = 'fas fa-moon';
                text.textContent = 'Dark Mode';
            }
        }

        // Toggle theme
        function toggleTheme() {
            const currentTheme = document.body.getAttribute('data-theme');
            const newTheme = currentTheme === 'dark' ? 'light' : 'dark';
            
            document.body.setAttribute('data-theme', newTheme);
            localStorage.setItem('theme', newTheme);
            updateThemeToggle(newTheme);
        }

        // Load initial data from Firebase
        function loadInitialData() {
            // Load students
            database.ref('students').on('value', (snapshot) => {
                students = [];
                if (snapshot.exists()) {
                    const data = snapshot.val();
                    Object.keys(data).forEach(key => {
                        students.push({ id: key, ...data[key] });
                    });
                }
                renderStudentsTables();
                updateDashboard();
                updateShiftStudentCounts();
            });

            // Load teachers
            database.ref('teachers').on('value', (snapshot) => {
                teachers = [];
                if (snapshot.exists()) {
                    const data = snapshot.val();
                    Object.keys(data).forEach(key => {
                        teachers.push({ id: key, ...data[key] });
                    });
                }
                renderTeachers();
                updateDashboard();
            });

            // Load payments
            database.ref('payments').on('value', (snapshot) => {
                payments = [];
                if (snapshot.exists()) {
                    const data = snapshot.val();
                    Object.keys(data).forEach(key => {
                        payments.push({ id: key, ...data[key] });
                    });
                }
                renderPaymentsTable();
                updateDashboard();
            });

            // Load attendance
            database.ref('attendance').on('value', (snapshot) => {
                attendance = [];
                if (snapshot.exists()) {
                    const data = snapshot.val();
                    Object.keys(data).forEach(key => {
                        attendance.push({ id: key, ...data[key] });
                    });
                }
                renderAttendanceTable();
                updateDashboard();
            });

            // Load shifts
            database.ref('shifts').on('value', (snapshot) => {
                shifts = [];
                if (snapshot.exists()) {
                    const data = snapshot.val();
                    Object.keys(data).forEach(key => {
                        shifts.push({ id: key, ...data[key] });
                    });
                } else {
                    // Create default shifts if none exist
                    createDefaultShifts();
                }
                renderShiftsTable();
                updateDashboard();
            });

            // Load settings
            database.ref('settings').on('value', (snapshot) => {
                if (snapshot.exists()) {
                    settings = snapshot.val();
                    loadSettings();
                } else {
                    // Create default settings
                    createDefaultSettings();
                }
            });

            // Load activities
            database.ref('activities').on('value', (snapshot) => {
                activities = [];
                if (snapshot.exists()) {
                    const data = snapshot.val();
                    Object.keys(data).forEach(key => {
                        activities.push({ id: key, ...data[key] });
                    });
                }
                renderRecentActivity();
            });
        }

        // Create default shifts based on your image
        function createDefaultShifts() {
            const defaultShifts = [
                { name: "Shift I", startTime: "09:00", endTime: "10:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift II", startTime: "10:00", endTime: "11:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift III", startTime: "11:00", endTime: "12:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift IV", startTime: "12:00", endTime: "13:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift V", startTime: "13:00", endTime: "14:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift VI", startTime: "14:00", endTime: "15:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift VII", startTime: "15:00", endTime: "16:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift VIII", startTime: "16:00", endTime: "17:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift IX", startTime: "18:00", endTime: "19:00", capacity: 25, duration: "1 hour", students: 0 },
                { name: "Shift X", startTime: "19:00", endTime: "20:00", capacity: 25, duration: "1 hour", students: 0 }
            ];
            
            defaultShifts.forEach(shift => {
                database.ref('shifts').push(shift);
            });
        }

        // Create default settings
        function createDefaultSettings() {
            settings = {
                instituteName: "PRIME COMPUTER ACADEMY NAUKOT",
                instituteAddress: "Main Road, Naukot, Pakistan",
                institutePhone: "+92 300 1234567",
                feeAmount: 1500,
                currency: "PKR"
            };
            database.ref('settings').set(settings);
            loadSettings();
        }

        // Load settings into the form
        function loadSettings() {
            document.getElementById('instituteName').value = settings.instituteName;
            document.getElementById('instituteAddress').value = settings.instituteAddress;
            document.getElementById('institutePhone').value = settings.institutePhone;
            document.getElementById('feeAmount').value = settings.feeAmount;
            document.getElementById('currency').value = settings.currency;
        }

        // Save settings
        function saveSettingsToFirebase() {
            settings.instituteName = document.getElementById('instituteName').value;
            settings.instituteAddress = document.getElementById('instituteAddress').value;
            settings.institutePhone = document.getElementById('institutePhone').value;
            settings.feeAmount = parseInt(document.getElementById('feeAmount').value);
            settings.currency = document.getElementById('currency').value;
            
            database.ref('settings').set(settings)
                .then(() => {
                    showToast('Settings saved successfully!', 'success');
                    logActivity('System settings updated', 'Admin');
                })
                .catch(error => {
                    console.error('Error saving settings:', error);
                    showToast('Error saving settings!', 'error');
                });
        }

        // Set up event listeners
        function setupEventListeners() {
            // Theme toggle
            themeToggle.addEventListener('click', toggleTheme);

            // Login form
            loginBtn.addEventListener('click', handleLogin);
            closeModal.addEventListener('click', () => {
                loginModal.style.display = 'none';
            });

            // Logout button
            logoutBtn.addEventListener('click', handleLogout);

            // Tab navigation
            tabLinks.forEach(link => {
                link.addEventListener('click', (e) => {
                    e.preventDefault();
                    
                    // Remove active class from all tabs
                    tabLinks.forEach(tab => tab.classList.remove('active'));
                    tabContents.forEach(content => content.classList.remove('active'));
                    
                    // Add active class to clicked tab
                    link.classList.add('active');
                    const tabId = link.getAttribute('data-tab');
                    document.getElementById(tabId).classList.add('active');
                    
                    // Update page title
                    const linkText = link.textContent || link.innerText;
                    pageTitle.textContent = linkText.replace(/<[^>]*>/g, '').trim();
                    
                    // Update dropdowns when switching to attendance or payment tabs
                    if (tabId === 'attendance-tab' || tabId === 'fees-tab') {
                        updateAllDropdowns();
                    }
                });
            });

            // Add Student
            addStudentBtn.addEventListener('click', () => {
                // Reset form and set to add mode
                document.getElementById('studentName').value = '';
                document.getElementById('fatherName').value = '';
                document.getElementById('phoneNo').value = '';
                document.getElementById('address').value = '';
                document.getElementById('admissionDate').valueAsDate = new Date();
                document.getElementById('shift').value = 'Shift I';
                document.getElementById('studentUsername').value = '';
                document.getElementById('studentPassword').value = '';
                
                document.querySelector('#addStudentModal .modal-header h2').textContent = 'Add New Student';
                document.getElementById('saveStudent').textContent = 'Save Student';
                delete document.getElementById('saveStudent').dataset.editId;
                
                addStudentModal.style.display = 'flex';
            });

            closeStudentModal.addEventListener('click', () => {
                addStudentModal.style.display = 'none';
            });

            // Generate credentials button
            generateCredentialsBtn.addEventListener('click', generateStudentCredentials);

            saveStudent.addEventListener('click', () => {
                const name = document.getElementById('studentName').value;
                const fatherName = document.getElementById('fatherName').value;
                const phoneNo = document.getElementById('phoneNo').value;
                const address = document.getElementById('address').value;
                const admissionDate = document.getElementById('admissionDate').value;
                const shift = document.getElementById('shift').value;
                const gender = document.getElementById('gender').value;
                const username = document.getElementById('studentUsername').value;
                const password = document.getElementById('studentPassword').value;
                
                if (name && fatherName && phoneNo && address && admissionDate && shift) {
                    // Calculate fee due date (next month)
                    const admission = new Date(admissionDate);
                    const nextMonth = new Date(admission);
                    nextMonth.setMonth(nextMonth.getMonth() + 1);
                    const feeDueDate = nextMonth.toISOString().split('T')[0];
                    
                    const newStudent = {
                        name,
                        fatherName,
                        phoneNo,
                        address,
                        gender,
                        admissionDate,
                        feeDueDate,
                        shift,
                        username,
                        password,
                        hasPaidFees: false,
                        status: 'active'
                    };
                    
                    // Save to Firebase
                    database.ref('students').push(newStudent)
                        .then(() => {
                            addStudentModal.style.display = 'none';
                            showToast('Student added successfully!', 'success');
                            logActivity(`New student added: ${name}`, 'Admin');
                            
                            // Update shift student count
                            updateShiftStudentCounts();
                        })
                        .catch(error => {
                            console.error('Error adding student:', error);
                            showToast('Error adding student!', 'error');
                        });
                } else {
                    alert('Please fill in all required fields');
                }
            });

            // Edit Student
            closeEditStudentModal.addEventListener('click', () => {
                editStudentModal.style.display = 'none';
            });

            updateStudent.addEventListener('click', () => {
                const studentId = document.getElementById('editStudentId').value;
                const name = document.getElementById('editStudentName').value;
                const fatherName = document.getElementById('editFatherName').value;
                const phoneNo = document.getElementById('editPhoneNo').value;
                const address = document.getElementById('editAddress').value;
                const admissionDate = document.getElementById('editAdmissionDate').value;
                const shift = document.getElementById('editShift').value;
                const gender = document.getElementById('editGender').value;
                const username = document.getElementById('editStudentUsername').value;
                const password = document.getElementById('editStudentPassword').value;
                const status = document.getElementById('editStatus').value;
                const hasPaidFees = document.getElementById('editFeeStatus').value === 'true';
                
                if (name && fatherName && phoneNo && address && admissionDate && shift) {
                    const updatedStudent = {
                        name,
                        fatherName,
                        phoneNo,
                        address,
                        gender,
                        admissionDate,
                        shift,
                        username,
                        password,
                        status,
                        hasPaidFees
                    };
                    
                    // Update in Firebase
                    database.ref(`students/${studentId}`).update(updatedStudent)
                        .then(() => {
                            editStudentModal.style.display = 'none';
                            showToast('Student updated successfully!', 'success');
                            logActivity(`Student updated: ${name}`, 'Admin');
                            
                            // Update shift student count
                            updateShiftStudentCounts();
                        })
                        .catch(error => {
                            console.error('Error updating student:', error);
                            showToast('Error updating student!', 'error');
                        });
                } else {
                    alert('Please fill in all required fields');
                }
            });

            // Add Teacher
            addTeacherBtn.addEventListener('click', () => {
                // Reset form and set to add mode
                document.getElementById('teacherName').value = '';
                document.getElementById('teacherEmail').value = '';
                document.getElementById('teacherPhone').value = '';
                document.getElementById('teacherSubject').value = '';
                document.getElementById('teacherQualification').value = '';
                
                document.querySelector('#addTeacherModal .modal-header h2').textContent = 'Add New Teacher';
                document.getElementById('saveTeacher').textContent = 'Save Teacher';
                delete document.getElementById('saveTeacher').dataset.editId;
                
                addTeacherModal.style.display = 'flex';
            });

            closeTeacherModal.addEventListener('click', () => {
                addTeacherModal.style.display = 'none';
            });

            saveTeacher.addEventListener('click', () => {
                const name = document.getElementById('teacherName').value;
                const email = document.getElementById('teacherEmail').value;
                const phone = document.getElementById('teacherPhone').value;
                const subject = document.getElementById('teacherSubject').value;
                const qualification = document.getElementById('teacherQualification').value;
                
                if (name && email && phone && subject && qualification) {
                    const newTeacher = {
                        name,
                        email,
                        phone,
                        subject,
                        qualification
                    };
                    
                    // Save to Firebase
                    database.ref('teachers').push(newTeacher)
                        .then(() => {
                            addTeacherModal.style.display = 'none';
                            showToast('Teacher added successfully!', 'success');
                            logActivity(`New teacher added: ${name}`, 'Admin');
                        })
                        .catch(error => {
                            console.error('Error adding teacher:', error);
                            showToast('Error adding teacher!', 'error');
                        });
                } else {
                    alert('Please fill in all required fields');
                }
            });

            // Record Payment
            recordPaymentBtn.addEventListener('click', () => {
                // Reset form and set to add mode
                document.getElementById('paymentStudent').value = '';
                document.getElementById('paymentAmount').value = settings.feeAmount;
                document.getElementById('paymentDate').valueAsDate = new Date();
                document.getElementById('paymentMethod').value = 'Cash';
                
                document.querySelector('#recordPaymentModal .modal-header h2').textContent = 'Record Fee Payment';
                document.getElementById('savePayment').textContent = 'Record Payment';
                delete document.getElementById('savePayment').dataset.editId;
                
                recordPaymentModal.style.display = 'flex';
            });

            closePaymentModal.addEventListener('click', () => {
                recordPaymentModal.style.display = 'none';
            });

            savePayment.addEventListener('click', () => {
                const studentId = document.getElementById('paymentStudent').value;
                const amount = parseFloat(document.getElementById('paymentAmount').value);
                const date = document.getElementById('paymentDate').value;
                const method = document.getElementById('paymentMethod').value;
                
                if (studentId && amount && date && method) {
                    const student = students.find(s => s.id === studentId);
                    const newPayment = {
                        studentId: studentId,
                        studentName: student ? student.name : 'Unknown',
                        fatherName: student ? student.fatherName : 'Unknown',
                        phone: student ? student.phoneNo : 'Unknown',
                        amount: amount,
                        date: date,
                        method: method,
                        shift: student ? student.shift : 'Unknown'
                    };
                    
                    // Save payment to Firebase
                    database.ref('payments').push(newPayment)
                        .then(() => {
                            // Update student fee status
                            database.ref(`students/${studentId}`).update({
                                hasPaidFees: true,
                                feeDueDate: new Date(new Date(date).setMonth(new Date(date).getMonth() + 1)).toISOString().split('T')[0]
                            })
                            .then(() => {
                                recordPaymentModal.style.display = 'none';
                                showToast('Payment recorded successfully!', 'success');
                                logActivity(`Payment recorded for student: ${student.name}`, 'Admin');
                            })
                            .catch(error => {
                                console.error('Error updating student:', error);
                                showToast('Error updating student!', 'error');
                            });
                        })
                        .catch(error => {
                            console.error('Error recording payment:', error);
                            showToast('Error recording payment!', 'error');
                        });
                } else {
                    alert('Please fill in all required fields');
                }
            });

            // Mark Attendance
            markAttendanceBtn.addEventListener('click', () => {
                // Reset form and set to add mode
                document.getElementById('attendanceTypeSelect').value = 'student';
                toggleAttendanceType();
                document.getElementById('attendanceStudent').value = '';
                document.getElementById('attendanceTeacher').value = '';
                document.getElementById('attendanceModalDate').valueAsDate = new Date();
                document.getElementById('attendanceStatus').value = 'present';
                document.getElementById('timeIn').value = '';
                document.getElementById('timeOut').value = '';
                
                document.querySelector('#markAttendanceModal .modal-header h2').textContent = 'Mark Attendance';
                document.getElementById('saveAttendance').textContent = 'Save Attendance';
                delete document.getElementById('saveAttendance').dataset.editId;
                
                markAttendanceModal.style.display = 'flex';
            });

            closeAttendanceModal.addEventListener('click', () => {
                markAttendanceModal.style.display = 'none';
            });

            saveAttendance.addEventListener('click', () => {
                const type = document.getElementById('attendanceTypeSelect').value;
                const personId = type === 'student' 
                    ? document.getElementById('attendanceStudent').value
                    : document.getElementById('attendanceTeacher').value;
                const date = document.getElementById('attendanceModalDate').value;
                const status = document.getElementById('attendanceStatus').value;
                const timeIn = document.getElementById('timeIn').value;
                const timeOut = document.getElementById('timeOut').value;
                
                if (personId && date && status) {
                    let personName = '';
                    let shift = '';
                    
                    if (type === 'student') {
                        const student = students.find(s => s.id === personId);
                        personName = student ? student.name : 'Unknown';
                        shift = student ? student.shift : 'Unknown';
                    } else {
                        const teacher = teachers.find(t => t.id === personId);
                        personName = teacher ? teacher.name : 'Unknown';
                        shift = 'N/A';
                    }
                    
                    const newAttendance = {
                        type: type,
                        personId: personId,
                        name: personName,
                        date: date,
                        shift: shift,
                        status: status,
                        timeIn: timeIn,
                        timeOut: timeOut
                    };
                    
                    // Save to Firebase
                    database.ref('attendance').push(newAttendance)
                        .then(() => {
                            markAttendanceModal.style.display = 'none';
                            showToast('Attendance recorded successfully!', 'success');
                            logActivity(`Attendance recorded for ${type}: ${personName}`, 'Admin');
                        })
                        .catch(error => {
                            console.error('Error recording attendance:', error);
                            showToast('Error recording attendance!', 'error');
                        });
                } else {
                    alert('Please fill in all required fields');
                }
            });

            // Add Shift
            addShiftBtn.addEventListener('click', () => {
                // Reset form and set to add mode
                document.getElementById('shiftId').value = '';
                document.getElementById('shiftName').value = '';
                document.getElementById('startTime').value = '09:00';
                document.getElementById('endTime').value = '10:00';
                document.getElementById('shiftCapacity').value = 25;
                document.getElementById('shiftDuration').value = '1 hour';
                
                document.getElementById('shiftModalTitle').textContent = 'Add New Shift';
                document.getElementById('saveShift').textContent = 'Save Shift';
                
                addShiftModal.style.display = 'flex';
            });

            closeShiftModal.addEventListener('click', () => {
                addShiftModal.style.display = 'none';
            });

            saveShift.addEventListener('click', () => {
                const shiftId = document.getElementById('shiftId').value;
                const name = document.getElementById('shiftName').value;
                const startTime = document.getElementById('startTime').value;
                const endTime = document.getElementById('endTime').value;
                const capacity = parseInt(document.getElementById('shiftCapacity').value);
                const duration = document.getElementById('shiftDuration').value;
                
                if (name && startTime && endTime && capacity && duration) {
                    if (shiftId) {
                        // Update existing shift
                        database.ref(`shifts/${shiftId}`).update({
                            name, startTime, endTime, capacity, duration
                        })
                        .then(() => {
                            addShiftModal.style.display = 'none';
                            showToast('Shift updated successfully!', 'success');
                            logActivity(`Shift updated: ${name}`, 'Admin');
                        })
                        .catch(error => {
                            console.error('Error updating shift:', error);
                            showToast('Error updating shift!', 'error');
                        });
                    } else {
                        // Add new shift
                        const newShift = {
                            name,
                            startTime,
                            endTime,
                            capacity,
                            duration,
                            students: 0
                        };
                        
                        database.ref('shifts').push(newShift)
                            .then(() => {
                                addShiftModal.style.display = 'none';
                                showToast('Shift added successfully!', 'success');
                                logActivity(`New shift added: ${name}`, 'Admin');
                            })
                            .catch(error => {
                                console.error('Error adding shift:', error);
                                showToast('Error adding shift!', 'error');
                            });
                    }
                } else {
                    alert('Please fill in all required fields');
                }
            });

            // Generate Report
            generateReportBtn.addEventListener('click', generateReport);

            // Save Settings
            saveSettingsBtn.addEventListener('click', saveSettingsToFirebase);

            // Attendance type toggle
            document.getElementById('attendanceTypeSelect').addEventListener('change', toggleAttendanceType);
        }

        // Toggle attendance type (student/teacher)
        function toggleAttendanceType() {
            const type = document.getElementById('attendanceTypeSelect').value;
            const studentGroup = document.getElementById('attendanceStudentGroup');
            const teacherGroup = document.getElementById('attendanceTeacherGroup');
            
            if (type === 'student') {
                studentGroup.style.display = 'block';
                teacherGroup.style.display = 'none';
            } else {
                studentGroup.style.display = 'none';
                teacherGroup.style.display = 'block';
            }
        }

        // Update shift student counts
        function updateShiftStudentCounts() {
            shifts.forEach(shift => {
                const count = students.filter(student => 
                    student.shift === shift.name && student.status === 'active'
                ).length;
                
                // Update shift in Firebase
                database.ref(`shifts/${shift.id}`).update({
                    students: count
                });
            });
        }

        // Render shifts table
        function renderShiftsTable() {
            const shiftsContainer = document.getElementById('shiftsContainer');
            shiftsContainer.innerHTML = '';
            
            shifts.forEach(shift => {
                const shiftCard = document.createElement('div');
                shiftCard.className = 'shift-card';
                
                // Get students in this shift
                const shiftStudents = students.filter(student => 
                    student.shift === shift.name && student.status === 'active'
                );
                
                // Calculate utilization percentage
                const utilization = shift.capacity > 0 ? Math.round((shiftStudents.length / shift.capacity) * 100) : 0;
                
                // Get shift number for badge styling
                const shiftNumber = shift.name.match(/\d+/);
                const shiftClass = shiftNumber ? `shift-${shiftNumber[0]}` : 'shift-1';
                
                shiftCard.innerHTML = `
                    <div class="shift-card-header">
                        <div class="shift-card-title">${shift.name}</div>
                        <span class="shift-badge ${shiftClass}">${shift.students || 0}/${shift.capacity}</span>
                    </div>
                    <div class="shift-card-body">
                        <div class="shift-time">${shift.startTime} - ${shift.endTime}</div>
                        <div class="shift-duration">${shift.duration}</div>
                        <div class="shift-stats">
                            <div>Utilization: ${utilization}%</div>
                            <div class="progress-bar">
                                <div class="progress" style="width: ${utilization}%"></div>
                            </div>
                        </div>
                        <div class="shift-students-list">
                            ${shiftStudents.length > 0 ? 
                                shiftStudents.map(student => `
                                    <div class="student-item">
                                        <div class="student-info">
                                            <div class="student-name">${student.name}</div>
                                            <div class="student-details">${student.phoneNo} | ${student.fatherName}</div>
                                        </div>
                                        <div class="student-status ${student.hasPaidFees ? 'status-paid' : 'status-pending'}">
                                            ${student.hasPaidFees ? 'Paid' : 'Pending'}
                                        </div>
                                    </div>
                                `).join('') : 
                                '<div class="no-students">No students assigned</div>'
                            }
                        </div>
                    </div>
                    <div class="shift-card-footer">
                        <button class="btn btn-sm btn-primary edit-shift" data-id="${shift.id}">
                            <i class="fas fa-edit"></i> Edit
                        </button>
                        <button class="btn btn-sm btn-danger delete-shift" data-id="${shift.id}">
                            <i class="fas fa-trash"></i> Delete
                        </button>
                    </div>
                `;
                
                shiftsContainer.appendChild(shiftCard);
            });
            
            // Add event listeners for edit and delete buttons
            document.querySelectorAll('.edit-shift').forEach(button => {
                button.addEventListener('click', (e) => {
                    const shiftId = e.currentTarget.getAttribute('data-id');
                    editShift(shiftId);
                });
            });
            
            document.querySelectorAll('.delete-shift').forEach(button => {
                button.addEventListener('click', (e) => {
                    const shiftId = e.currentTarget.getAttribute('data-id');
                    deleteShift(shiftId);
                });
            });
        }

        // Edit shift
        function editShift(shiftId) {
            const shift = shifts.find(s => s.id === shiftId);
            if (shift) {
                document.getElementById('shiftId').value = shift.id;
                document.getElementById('shiftName').value = shift.name;
                document.getElementById('startTime').value = shift.startTime;
                document.getElementById('endTime').value = shift.endTime;
                document.getElementById('shiftCapacity').value = shift.capacity;
                document.getElementById('shiftDuration').value = shift.duration;
                
                document.getElementById('shiftModalTitle').textContent = 'Edit Shift';
                document.getElementById('saveShift').textContent = 'Update Shift';
                
                addShiftModal.style.display = 'flex';
            }
        }

        // Delete shift
        function deleteShift(shiftId) {
            if (confirm('Are you sure you want to delete this shift?')) {
                // Check if any students are assigned to this shift
                const shift = shifts.find(s => s.id === shiftId);
                const studentsInShift = students.filter(student => 
                    student.shift === shift.name && student.status === 'active'
                );
                
                if (studentsInShift.length > 0) {
                    alert('Cannot delete shift. There are students assigned to this shift.');
                    return;
                }
                
                database.ref(`shifts/${shiftId}`).remove()
                    .then(() => {
                        showToast('Shift deleted successfully!', 'success');
                        logActivity(`Shift deleted: ${shift.name}`, 'Admin');
                    })
                    .catch(error => {
                        console.error('Error deleting shift:', error);
                        showToast('Error deleting shift!', 'error');
                    });
            }
        }

        // Handle login
        function handleLogin() {
            const email = document.getElementById('email').value;
            const password = document.getElementById('password').value;
            
            if (email === 'prime.can.nkt@gmail.com' && password === 'wassay123') {
                loginModal.style.display = 'none';
                adminDashboard.style.display = 'flex';
                showToast('Admin login successful!', 'success');
                logActivity('Admin logged in', 'Admin');
            } else {
                alert('Invalid email or password. Please try again.');
            }
        }

        // Handle logout
        function handleLogout(e) {
            e.preventDefault();
            if (confirm('Are you sure you want to logout?')) {
                loginModal.style.display = 'flex';
                adminDashboard.style.display = 'none';
                showToast('Logged out successfully!', 'success');
                logActivity('Admin logged out', 'Admin');
            }
        }

        // Generate student credentials
        function generateStudentCredentials() {
            const name = document.getElementById('studentName').value;
            const fatherName = document.getElementById('fatherName').value;
            
            if (name && fatherName) {
                // Generate username (first 3 letters of name + first 3 letters of father name + random number)
                const namePart = name.replace(/\s+/g, '').substring(0, 3).toLowerCase();
                const fatherPart = fatherName.replace(/\s+/g, '').substring(0, 3).toLowerCase();
                const randomNum = Math.floor(Math.random() * 1000);
                const username = `${namePart}${fatherPart}${randomNum}`;
                
                // Generate password (random 6-digit number)
                const password = Math.floor(100000 + Math.random() * 900000).toString();
                
                document.getElementById('studentUsername').value = username;
                document.getElementById('studentPassword').value = password;
                
                showToast('Student credentials generated successfully!', 'success');
            } else {
                alert('Please enter student name and father name first');
            }
        }

        // Update dashboard
        function updateDashboard() {
            // Total students
            document.getElementById('totalStudents').textContent = students.length;
            
            // Total teachers
            document.getElementById('totalTeachers').textContent = teachers.length;
            
            // Daily fees
            const today = new Date().toISOString().split('T')[0];
            const dailyFees = payments
                .filter(payment => payment.date === today)
                .reduce((sum, payment) => sum + payment.amount, 0);
            document.getElementById('dailyFees').textContent = `₹${dailyFees}`;
            
            // Monthly fees
            const currentMonth = new Date().getMonth();
            const currentYear = new Date().getFullYear();
            const monthlyFees = payments
                .filter(payment => {
                    const paymentDate = new Date(payment.date);
                    return paymentDate.getMonth() === currentMonth && paymentDate.getFullYear() === currentYear;
                })
                .reduce((sum, payment) => sum + payment.amount, 0);
            document.getElementById('monthlyFees').textContent = `₹${monthlyFees}`;
            
            // Calculate monthly target (monthly fee * number of students)
            const monthlyTarget = settings.feeAmount * students.length;
            const targetPercentage = monthlyTarget > 0 ? Math.round((monthlyFees / monthlyTarget) * 100) : 0;
            document.getElementById('monthlyFeesChange').textContent = `${targetPercentage}% of target`;
        }

        // Render students tables
        function renderStudentsTables() {
            // Clear tables
            const nonPayStudentsTable = document.getElementById('nonPayStudentsTable');
            const studentsTable = document.getElementById('studentsTable');
            
            nonPayStudentsTable.innerHTML = '';
            studentsTable.innerHTML = '';
            
            // Populate non-pay students table
            const nonPayStudents = students.filter(student => !student.hasPaidFees);
            if (nonPayStudents.length === 0) {
                nonPayStudentsTable.innerHTML = `<tr><td colspan="8" style="text-align: center;">No students with pending fees</td></tr>`;
            } else {
                nonPayStudents.forEach((student, index) => {
                    const isOverdue = new Date(student.feeDueDate) < new Date();
                    const dueDateClass = isOverdue ? 'due-date overdue' : 'due-date';
                    
                    const row = document.createElement('tr');
                    row.innerHTML = `
                        <td>${index + 1}</td>
                        <td>${student.name}</td>
                        <td>${student.fatherName}</td>
                        <td>${student.phoneNo}</td>
                        <td>${student.admissionDate}</td>
                        <td class="${dueDateClass}">${student.feeDueDate} ${isOverdue ? '(OVERDUE)' : ''}</td>
                        <td><span class="shift-badge shift-${student.shift.split(' ')[1]}">${student.shift}</span></td>
                        <td><button class="btn btn-success" onclick="markAsPaid('${student.id}')">Fees Pay</button></td>
                    `;
                    nonPayStudentsTable.appendChild(row);
                });
            }
            
            // Populate students management table
            if (students.length === 0) {
                studentsTable.innerHTML = `<tr><td colspan="12" style="text-align: center;">No students found. Add some students to get started.</td></tr>`;
            } else {
                students.forEach((student, index) => {
                    const isOverdue = new Date(student.feeDueDate) < new Date();
                    const dueDateClass = isOverdue ? 'due-date overdue' : 'due-date';
                    
                    const row = document.createElement('tr');
                    row.innerHTML = `
                        <td>${index + 1}</td>
                        <td>${student.name}</td>
                        <td>${student.fatherName}</td>
                        <td>${student.phoneNo}</td>
                        <td>${student.address}</td>
                        <td>${student.admissionDate}</td>
                        <td class="${dueDateClass}">${student.feeDueDate} ${isOverdue ? '(OVERDUE)' : ''}</td>
                        <td><span class="shift-badge shift-${student.shift.split(' ')[1]}">${student.shift}</span></td>
                        <td>${student.username || 'N/A'}</td>
                        <td><span class="status-badge ${student.status === 'active' ? 'status-active' : 'status-inactive'}">${student.status}</span></td>
                        <td><span class="status-badge ${student.hasPaidFees ? 'status-active' : 'status-inactive'}">${student.hasPaidFees ? 'Paid' : 'Pending'}</span></td>
                        <td>
                            <div class="action-buttons">
                                <button class="btn" onclick="viewStudent('${student.id}')">View</button>
                                <button class="btn btn-warning" onclick="editStudent('${student.id}')">Edit</button>
                                <button class="btn btn-warning" onclick="toggleStudentStatus('${student.id}')">${student.status === 'active' ? 'Deactivate' : 'Activate'}</button>
                                <button class="btn btn-danger" onclick="deleteStudent('${student.id}')">Delete</button>
                            </div>
                        </td>
                    `;
                    studentsTable.appendChild(row);
                });
            }
            
            // Update all dropdowns
            updateAllDropdowns();
        }

        // Render teachers
        function renderTeachers() {
            const teachersContainer = document.getElementById('teachersContainer');
            teachersContainer.innerHTML = '';
            
            if (teachers.length === 0) {
                teachersContainer.innerHTML = `<div style="text-align: center; padding: 20px; color: var(--gray);">No teachers found. Add some teachers to get started.</div>`;
            } else {
                teachers.forEach(teacher => {
                    const teacherCard = document.createElement('div');
                    teacherCard.className = 'teacher-card';
                    teacherCard.style.cssText = `
                        background: var(--card-bg);
                        border-radius: 10px;
                        padding: 20px;
                        margin-bottom: 20px;
                        display: flex;
                        align-items: center;
                        gap: 15px;
                        backdrop-filter: blur(10px);
                    `;
                    teacherCard.innerHTML = `
                        <img src="https://ui-avatars.com/api/?name=${encodeURIComponent(teacher.name)}&background=3498db&color=fff" alt="${teacher.name}" style="width: 60px; height: 60px; border-radius: 50%; object-fit: cover; border: 2px solid var(--secondary);">
                        <div style="flex: 1;">
                            <div style="font-size: 1.2rem; font-weight: 600; margin-bottom: 5px;">${teacher.name}</div>
                            <div style="color: var(--gray); font-size: 0.9rem;">${teacher.subject} • ${teacher.qualification}</div>
                            <div>${teacher.email} • ${teacher.phone}</div>
                        </div>
                        <div class="action-buttons">
                            <button class="btn" onclick="viewTeacher('${teacher.id}')">View</button>
                            <button class="btn btn-danger" onclick="deleteTeacher('${teacher.id}')">Delete</button>
                        </div>
                    `;
                    teachersContainer.appendChild(teacherCard);
                });
            }
        }

        // Render payments table
        function renderPaymentsTable() {
            const paymentsTable = document.getElementById('paymentsTable');
            paymentsTable.innerHTML = '';
            
            if (payments.length === 0) {
                paymentsTable.innerHTML = `<tr><td colspan="9" style="text-align: center;">No payments recorded yet</td></tr>`;
            } else {
                payments.forEach((payment, index) => {
                    const row = document.createElement('tr');
                    row.innerHTML = `
                        <td>${index + 1}</td>
                        <td>${payment.studentName}</td>
                        <td>${payment.fatherName}</td>
                        <td>${payment.phone}</td>
                        <td>₹${payment.amount}</td>
                        <td>${payment.date}</td>
                        <td>${payment.method}</td>
                        <td><span class="shift-badge shift-${payment.shift.split(' ')[1]}">${payment.shift}</span></td>
                        <td>
                            <div class="action-buttons">
                                <button class="btn btn-danger" onclick="deletePayment('${payment.id}')">Delete</button>
                            </div>
                        </td>
                    `;
                    paymentsTable.appendChild(row);
                });
            }
        }

        // Render attendance table
        function renderAttendanceTable() {
            const attendanceTable = document.getElementById('attendanceTable');
            const dateFilter = document.getElementById('attendanceDate').value;
            const typeFilter = document.getElementById('attendanceType').value;
            const shiftFilter = document.getElementById('attendanceShiftFilter').value;
            
            attendanceTable.innerHTML = '';
            
            // Filter attendance records
            let filteredAttendance = attendance;
            
            if (dateFilter) {
                filteredAttendance = filteredAttendance.filter(record => record.date === dateFilter);
            }
            
            if (typeFilter) {
                filteredAttendance = filteredAttendance.filter(record => record.type === typeFilter);
            }
            
            if (shiftFilter) {
                filteredAttendance = filteredAttendance.filter(record => record.shift === shiftFilter);
            }
            
            if (filteredAttendance.length === 0) {
                attendanceTable.innerHTML = `<tr><td colspan="9" style="text-align: center;">No attendance records found</td></tr>`;
            } else {
                filteredAttendance.forEach((record, index) => {
                    const row = document.createElement('tr');
                    row.innerHTML = `
                        <td>${index + 1}</td>
                        <td>${record.name}</td>
                        <td>${record.type}</td>
                        <td>${record.date}</td>
                        <td><span class="shift-badge shift-${record.shift.split(' ')[1]}">${record.shift}</span></td>
                        <td class="${record.status === 'present' ? 'attendance-present' : 'attendance-absent'}">
                            ${record.status === 'present' ? 'Present' : 'Absent'}
                        </td>
                        <td>${record.timeIn || 'N/A'}</td>
                        <td>${record.timeOut || 'N/A'}</td>
                        <td>
                            <div class="action-buttons">
                                <button class="btn btn-danger" onclick="deleteAttendance('${record.id}')">Delete</button>
                            </div>
                        </td>
                    `;
                    attendanceTable.appendChild(row);
                });
            }
        }

        // Render recent activity
        function renderRecentActivity() {
            const recentActivityTable = document.getElementById('recentActivityTable');
            recentActivityTable.innerHTML = '';
            
            // Get recent activities (last 10)
            const recentActivities = activities.slice(-10).reverse();
            
            if (recentActivities.length === 0) {
                recentActivityTable.innerHTML = `<tr><td colspan="4" style="text-align: center;">No recent activity</td></tr>`;
            } else {
                recentActivities.forEach(activity => {
                    const row = document.createElement('tr');
                    row.innerHTML = `
                        <td>${activity.date}</td>
                        <td>${activity.action}</td>
                        <td>${activity.user}</td>
                        <td>${activity.details || ''}</td>
                    `;
                    recentActivityTable.appendChild(row);
                });
            }
        }

        // Update all dropdowns
        function updateAllDropdowns() {
            updatePaymentStudentDropdown();
            updateAttendanceDropdowns();
        }

        // Update payment student dropdown
        function updatePaymentStudentDropdown() {
            const paymentStudent = document.getElementById('paymentStudent');
            paymentStudent.innerHTML = '<option value="">Select a student</option>';
            students.forEach(student => {
                const option = document.createElement('option');
                option.value = student.id;
                option.textContent = `${student.name} - ${student.fatherName} (${student.shift})`;
                paymentStudent.appendChild(option);
            });
        }

        // Update attendance dropdowns
        function updateAttendanceDropdowns() {
            const attendanceStudent = document.getElementById('attendanceStudent');
            attendanceStudent.innerHTML = '<option value="">Select a student</option>';
            students.forEach(student => {
                const option = document.createElement('option');
                option.value = student.id;
                option.textContent = `${student.name} - ${student.fatherName} (${student.shift})`;
                attendanceStudent.appendChild(option);
            });
            
            const attendanceTeacher = document.getElementById('attendanceTeacher');
            attendanceTeacher.innerHTML = '<option value="">Select a teacher</option>';
            teachers.forEach(teacher => {
                const option = document.createElement('option');
                option.value = teacher.id;
                option.textContent = `${teacher.name} - ${teacher.subject}`;
                attendanceTeacher.appendChild(option);
            });
        }

        // Student management functions
        function markAsPaid(studentId) {
            const student = students.find(s => s.id === studentId);
            if (student) {
                // Record payment
                const payment = {
                    studentId: studentId,
                    studentName: student.name,
                    fatherName: student.fatherName,
                    phone: student.phoneNo,
                    amount: settings.feeAmount,
                    date: new Date().toISOString().split('T')[0],
                    method: 'Cash',
                    shift: student.shift
                };
                
                // Save payment to Firebase
                database.ref('payments').push(payment)
                    .then(() => {
                        // Update student fee status
                        database.ref(`students/${studentId}`).update({
                            hasPaidFees: true,
                            feeDueDate: new Date(new Date().setMonth(new Date().getMonth() + 1)).toISOString().split('T')[0]
                        })
                        .then(() => {
                            showToast('Fee payment recorded successfully!', 'success');
                            logActivity(`Fee payment recorded for ${student.name}`, 'Admin');
                        })
                        .catch(error => {
                            console.error('Error updating student:', error);
                            showToast('Error updating student!', 'error');
                        });
                    })
                    .catch(error => {
                        console.error('Error recording payment:', error);
                        showToast('Error recording payment!', 'error');
                    });
            }
        }

        function viewStudent(studentId) {
            const student = students.find(s => s.id === studentId);
            if (student) {
                alert(`Student Details:\nName: ${student.name}\nFather: ${student.fatherName}\nPhone: ${student.phoneNo}\nAddress: ${student.address}\nAdmission Date: ${student.admissionDate}\nFee Due Date: ${student.feeDueDate}\nShift: ${student.shift}\nUsername: ${student.username || 'Not set'}\nPassword: ${student.password || 'Not set'}\nStatus: ${student.status}\nFee Paid: ${student.hasPaidFees ? 'Yes' : 'No'}`);
            }
        }

        function editStudent(studentId) {
            const student = students.find(s => s.id === studentId);
            if (student) {
                document.getElementById('editStudentId').value = studentId;
                document.getElementById('editStudentName').value = student.name;
                document.getElementById('editFatherName').value = student.fatherName;
                document.getElementById('editPhoneNo').value = student.phoneNo;
                document.getElementById('editAddress').value = student.address;
                document.getElementById('editAdmissionDate').value = student.admissionDate;
                document.getElementById('editShift').value = student.shift;
                document.getElementById('editGender').value = student.gender;
                document.getElementById('editStudentUsername').value = student.username || '';
                document.getElementById('editStudentPassword').value = student.password || '';
                document.getElementById('editStatus').value = student.status;
                document.getElementById('editFeeStatus').value = student.hasPaidFees ? 'true' : 'false';
                
                editStudentModal.style.display = 'flex';
            }
        }

        function toggleStudentStatus(studentId) {
            const student = students.find(s => s.id === studentId);
            if (student) {
                const newStatus = student.status === 'active' ? 'inactive' : 'active';
                database.ref(`students/${studentId}`).update({
                    status: newStatus
                })
                .then(() => {
                    showToast(`Student ${newStatus === 'active' ? 'activated' : 'deactivated'} successfully!`, 'success');
                    logActivity(`Student ${student.name} ${newStatus === 'active' ? 'activated' : 'deactivated'}`, 'Admin');
                })
                .catch(error => {
                    console.error('Error updating student status:', error);
                    showToast('Error updating student status!', 'error');
                });
            }
        }

        function deleteStudent(studentId) {
            if (confirm('Are you sure you want to delete this student?')) {
                database.ref(`students/${studentId}`).remove()
                    .then(() => {
                        showToast('Student deleted successfully!', 'success');
                        logActivity(`Student deleted`, 'Admin');
                    })
                    .catch(error => {
                        console.error('Error deleting student:', error);
                        showToast('Error deleting student!', 'error');
                    });
            }
        }

        function deletePayment(paymentId) {
            if (confirm('Are you sure you want to delete this payment?')) {
                database.ref(`payments/${paymentId}`).remove()
                    .then(() => {
                        showToast('Payment deleted successfully!', 'success');
                        logActivity(`Payment deleted`, 'Admin');
                    })
                    .catch(error => {
                        console.error('Error deleting payment:', error);
                        showToast('Error deleting payment!', 'error');
                    });
            }
        }

        // Teacher management functions
        function viewTeacher(teacherId) {
            const teacher = teachers.find(t => t.id === teacherId);
            if (teacher) {
                alert(`Teacher Details:\nName: ${teacher.name}\nEmail: ${teacher.email}\nPhone: ${teacher.phone}\nSubject: ${teacher.subject}\nQualification: ${teacher.qualification}`);
            }
        }

        function deleteTeacher(teacherId) {
            if (confirm('Are you sure you want to delete this teacher?')) {
                database.ref(`teachers/${teacherId}`).remove()
                    .then(() => {
                        showToast('Teacher deleted successfully!', 'success');
                        logActivity(`Teacher deleted`, 'Admin');
                    })
                    .catch(error => {
                        console.error('Error deleting teacher:', error);
                        showToast('Error deleting teacher!', 'error');
                    });
            }
        }

        // Attendance management functions
        function deleteAttendance(attendanceId) {
            if (confirm('Are you sure you want to delete this attendance record?')) {
                database.ref(`attendance/${attendanceId}`).remove()
                    .then(() => {
                        showToast('Attendance record deleted successfully!', 'success');
                        logActivity(`Attendance record deleted`, 'Admin');
                    })
                    .catch(error => {
                        console.error('Error deleting attendance record:', error);
                        showToast('Error deleting attendance record!', 'error');
                    });
            }
        }

        // Show toast notification
        function showToast(message, type = 'success') {
            toast.textContent = message;
            toast.className = 'toast';
            if (type === 'error') {
                toast.classList.add('error');
            }
            toast.classList.add('show');
            
            setTimeout(() => {
                toast.classList.remove('show');
            }, 3000);
        }

        // Log activity
        function logActivity(action, user, details = '') {
            const activity = {
                date: new Date().toLocaleString(),
                action: action,
                user: user,
                details: details
            };
            
            database.ref('activities').push(activity)
                .catch(error => {
                    console.error('Error logging activity:', error);
                });
        }

        // Export to Excel function
        function exportToExcel(data, filename) {
            try {
                const ws = XLSX.utils.json_to_sheet(data);
                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, "Sheet1");
                XLSX.writeFile(wb, `${filename}.xlsx`);
                return true;
            } catch (error) {
                console.error('Error exporting to Excel:', error);
                return false;
            }
        }

        // Generate report
        function generateReport() {
            const reportType = document.getElementById('reportType').value;
            const startDate = document.getElementById('startDate').value;
            const endDate = document.getElementById('endDate').value;
            
            let reportData = [];
            let filename = '';
            
            switch(reportType) {
                case 'all-students':
                    reportData = students.map(student => ({
                        'S.No': students.indexOf(student) + 1,
                        'Name': student.name,
                        'Father Name': student.fatherName,
                        'Phone No': student.phoneNo,
                        'Address': student.address,
                        'Admission Date': student.admissionDate,
                        'Fee Due Date': student.feeDueDate,
                        'Shift': student.shift,
                        'Username': student.username || 'N/A',
                        'Status': student.status,
                        'Fee Paid': student.hasPaidFees ? 'Yes' : 'No'
                    }));
                    filename = 'all_students_report';
                    break;
                    
                case 'non-fee-pay':
                    const nonPayStudents = students.filter(student => !student.hasPaidFees);
                    reportData = nonPayStudents.map(student => ({
                        'S.No': nonPayStudents.indexOf(student) + 1,
                        'Name': student.name,
                        'Father Name': student.fatherName,
                        'Phone No': student.phoneNo,
                        'Admission Date': student.admissionDate,
                        'Fee Due Date': student.feeDueDate,
                        'Shift': student.shift
                    }));
                    filename = 'non_fee_pay_students_report';
                    break;
                    
                case 'fee-pay':
                    const paidStudents = students.filter(student => student.hasPaidFees);
                    reportData = paidStudents.map(student => {
                        const payment = payments.find(p => p.studentId === student.id);
                        return {
                            'S.No': paidStudents.indexOf(student) + 1,
                            'Name': student.name,
                            'Father Name': student.fatherName,
                            'Phone No': student.phoneNo,
                            'Fee Paid': payment ? payment.amount : 'N/A',
                            'Payment Date': payment ? payment.date : 'N/A',
                            'Payment Method': payment ? payment.method : 'N/A',
                            'Shift': student.shift
                        };
                    });
                    filename = 'fee_pay_students_report';
                    break;
                    
                case 'teachers':
                    reportData = teachers.map(teacher => ({
                        'S.No': teachers.indexOf(teacher) + 1,
                        'Name': teacher.name,
                        'Email': teacher.email,
                        'Phone': teacher.phone,
                        'Subject': teacher.subject,
                        'Qualification': teacher.qualification
                    }));
                    filename = 'teachers_report';
                    break;
                    
                case 'attendance':
                    reportData = attendance.map(record => ({
                        'S.No': attendance.indexOf(record) + 1,
                        'Name': record.name,
                        'Type': record.type === 'student' ? 'Student' : 'Teacher',
                        'Date': record.date,
                        'Shift': record.shift,
                        'Status': record.status,
                        'Time In': record.timeIn || 'N/A',
                        'Time Out': record.timeOut || 'N/A'
                    }));
                    filename = 'attendance_report';
                    break;
                    
                case 'revenue':
                    reportData = payments.map(payment => {
                        const student = students.find(s => s.id === payment.studentId);
                        return {
                            'S.No': payments.indexOf(payment) + 1,
                            'Student Name': student ? student.name : 'Unknown',
                            'Amount': payment.amount,
                            'Date': payment.date,
                            'Method': payment.method,
                            'Shift': payment.shift
                        };
                    });
                    filename = 'revenue_report';
                    break;
                    
                case 'shifts':
                    reportData = shifts.map(shift => ({
                        'S.No': shifts.indexOf(shift) + 1,
                        'Shift Name': shift.name,
                        'Time': `${shift.startTime} - ${shift.endTime}`,
                        'Students': shift.students || 0,
                        'Capacity': shift.capacity,
                        'Utilization': `${Math.round(((shift.students || 0) / shift.capacity) * 100)}%`
                    }));
                    filename = 'shifts_report';
                    break;
            }
            
            // Filter by date range if provided
            if (startDate && endDate) {
                reportData = reportData.filter(item => {
                    if (item['Admission Date'] || item['Payment Date'] || item['Date']) {
                        const date = item['Admission Date'] || item['Payment Date'] || item['Date'];
                        return date >= startDate && date <= endDate;
                    }
                    return true;
                });
            }
            
            if (reportData.length === 0) {
                alert('No data to export for the selected criteria.');
                return;
            }
            
            const success = exportToExcel(reportData, filename);
            if (success) {
                showToast('Report generated successfully!', 'success');
                logActivity(`Report generated: ${reportType}`, 'Admin');
            } else {
                showToast('Error generating report. Please try again.', 'error');
            }
        }

        // Export non-pay students
        function exportNonPayStudents() {
            const nonPayStudents = students.filter(student => !student.hasPaidFees);
            if (nonPayStudents.length === 0) {
                alert('No non-paying students to export.');
                return;
            }
            
            const reportData = nonPayStudents.map(student => ({
                'S.No': nonPayStudents.indexOf(student) + 1,
                'Name': student.name,
                'Father Name': student.fatherName,
                'Phone No': student.phoneNo,
                'Admission Date': student.admissionDate,
                'Fee Due Date': student.feeDueDate,
                'Shift': student.shift
            }));
            
            const success = exportToExcel(reportData, 'non_pay_students');
            if (success) {
                showToast('Non-paying students exported successfully!', 'success');
                logActivity('Non-paying students exported', 'Admin');
            } else {
                showToast('Error exporting data. Please try again.', 'error');
            }
        }

        // Initialize the application
        window.onload = init;
    </script>
</body>
</html>****
