using System.Globalization;
using System.Text.RegularExpressions;
using MCalc.Api.Model;
using MCalc.Api.Support;
using MCalc.API.Support;
using MCalc.Models;
using MClalc.DataAccess;
using Microsoft.AspNetCore.Mvc;
using Microsoft.EntityFrameworkCore;
using MCalc.ImportData;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using OfficeOpenXml;
using OfficeOpenXml.Style;
using org.mariuszgromada.math.mxparser;
using Column = MCalc.Api.Model.Column;
using Expression = org.mariuszgromada.math.mxparser.Expression;


namespace MCalc.API.Controllers
{
    [ApiController]
    [Authorize]
    [Route("api/motivation/[action]")]
    public class MotivationCalcController: ControllerBase
    {
        protected readonly MetricContext _context;
        private readonly IGoogleSheetsService _googleSheetsService;
        private readonly ILogger<MotivationCalcController> _logger;

        public MotivationCalcController(MetricContext context, IGoogleSheetsService googleSheetsService, ILogger<MotivationCalcController> logger)
        {
            _context = context;
            _googleSheetsService = googleSheetsService;
            _logger = logger;
        }


        /// <summary>
        /// Получение решений
        /// </summary>
        /// <returns></returns>
        [Microsoft.AspNetCore.Mvc.HttpGet]
        public IActionResult GetSolutions()
        {         
            var user = HttpContext.Items["User"] as User;
            var sysUser =
                _context.SystemUser.FirstOrDefault(sysUser => sysUser.DomainName.ToLower() == user.Username.ToLower());
            var teams = _context.Team.Where(t => t.Users.Contains(sysUser)).Include(x=>x.Users).ToList();
            var userIds = teams
                .SelectMany(t => t.Users)
                .Select(u => u.Id)
                .ToList();
            var solutions = _context.Solutions.Where(s => userIds.Contains(s.UserId)).ToList();
            return Ok(
                new
                {
                    etn = "Solution",
                    userId = sysUser.Id,
                    data = solutions
                });
        }
        
        /// <summary>
        /// Добавить решение
        /// </summary>
        /// <returns></returns>
        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult AddSolution()
        {
            var user = HttpContext.Items["User"] as User;
            var sysUser =
                _context.SystemUser.FirstOrDefault(sysUser => sysUser.DomainName.ToLower() == user.Username.ToLower());
            var solution = new Solution
            {
                CreatedOn = DateTime.Now,
                Status = SolutionStatus.Draft, 
                UserId = sysUser.Id,
                UserName = sysUser.UserName,
                SolutionName = DateTime.Now.ToString("yyyy-MM-dd-HH:mm:ss") + '_' + sysUser.UserName
            };
            _context.Solutions.Add(solution);
            _context.SaveChanges();

            var addingSolution = _context.Solutions.Where(x => x.Id == solution.Id).ToList();
            
            return Ok(
                new
                {
                    etn = "newSolution",
                    data = addingSolution
                });
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult RemoveSolution( SolutionId solutionId)
        {
            var solutionToRemove = _context.Solutions.FirstOrDefault(x => x.Id == solutionId.Id);

            if (solutionToRemove != null) _context.Solutions.Remove(solutionToRemove);
            
            _context.SaveChanges();
            return Ok();
        }

        [Microsoft.AspNetCore.Mvc.HttpGet]
        public IActionResult GetCalculationModels()
        {
            var user = HttpContext.Items["User"] as User;
                        
            var calculationModels =
                _context.SystemUser.Where(sysUser => sysUser.DomainName.ToLower() == user.Username.ToLower())
                    .Include(u => u.CalculationModels).ToList(); 
            return Ok(new
            {
                ent = "CalculationModels",
                data = calculationModels.FirstOrDefault()?.CalculationModels.ToList()
            });
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult GetUsers(FiltersData request)
        {
            var from = DateTime.Parse(request.from).AddHours(3);
            var to = DateTime.Parse(request.to).AddHours(3);
            var calcModel = _context.CalculationModels.FirstOrDefault(x => x.Id == request.CalculationModel);
            var users = Connection.GetUsersByPeriod(from, to, calcModel.UserGroupName);
                         
            return Ok(new
            {
                ent = "Users",
                data = users.Select(x=>new {x.Name, x.Id, x.SystemUserId, x.Position}).ToList()
            });                
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult GetRange(GetColumnRequest request)
        {
            var metrics = _context.Metrics.Where(item=> item.CalculationModelId == request.Id)
                .Include(x=>x.MetricRange).ToList();
            var ranges = new List<MetricRangeAnswer>();
            metrics.ForEach(metric =>
            {
                if (metric.MetricRange.Count <= 0) return;
                var metricRange = new List<MetricRange>();
                metricRange = metric.MetricRange.OrderByDescending(x => x.ResultValue).ToList();
                
                var metricRanges = new MetricRangeAnswer
                {
                    MetricId = metric.Id,
                    Color = metric.Color,
                    MetricValue = metric.StandardValue,
                    MetricName = metric.Description,
                    MetricsRange = metricRange
                };
                            
                ranges.Add(metricRanges);
            });

            return Ok(new { ent = "Range", ranges });
        }

        [HttpPost]
        public IActionResult GetSubRange(GetColumnRequest request)
        {
            var metrics = _context.Metrics.Where(item=> item.CalculationModelId == request.Id)
                .Include(x=>x.MetricsSubRange).ToList();
            var answer = new List<MetricsSubRangeAnswer>();
            metrics.ForEach(metric =>
            {
                if (metric.MetricsSubRange.Count <= 0) return;
                                
                var subranges = metric.MetricsSubRange
                    .GroupBy(group => group.GroupId).ToList();
                var subRangesByGroups = subranges.Select(x => x.ToList()).ToList();
                subRangesByGroups.ForEach(item =>
                {
                    var subtittle = answer.Count == 0 ? " РА от 97 и выше":" РА 96.99 и ниже";
                    
                    var subranges = new MetricsSubRangeAnswer
                    {
                        MetricId = metric.Id,
                        Color = metric.Color,
                        MetricValue = metric.StandardValue,
                        MetricName = metric.Description + subtittle,
                        MetricsRange = item
                    };
                    answer.Add(subranges);
                });
            });
            return Ok(new
            {
                ent = "SubRanges",
                data = answer
            });  
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public void UpdateDescription(UpdateDescription request)
        {
            var calculationModel = _context.CalculationModels.FirstOrDefault(x => x.Id == request.Id);

            if (calculationModel == null) return;
            
            calculationModel.Description = request.Value;
            _context.SaveChanges();
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public void UdpateStandartValue(UdpateStandartValueRequest request)
        {
            var metric = _context.Metrics.FirstOrDefault(x => x.Id == request.MetricId);
            if (request.Value == 0 || metric == null) return;
            metric.StandardValue = request.Value;
            _context.SaveChanges();
        }
        
        [HttpPost]
        public IActionResult UpdateRange(UpdateRangeCoefRequest request)
        {
            var answer = false;
            var metric = _context.MetricRanges.FirstOrDefault(item => item.Id == request.Id);
            if (metric != null && request.Value != null)
            {
                metric.ResultValue = request.Value;
                answer = true;
                _context.SaveChanges();
            }

            return Ok(new { ent = "UpdateRange", answer });
        }

        [HttpPost]
        public IActionResult GetColumns(GetColumnRequest request)
        {
            var user = HttpContext.Items["User"] as User;
            var sysUser =
                _context.SystemUser.FirstOrDefault(sysUser => sysUser.DomainName.ToLower() == user.Username.ToLower());
            
            var from = DateTime.Parse(request.from).AddHours(3);
            _logger.LogInformation($"from getcolumns: {from}");
            var to = DateTime.Parse(request.to).AddHours(3);
            _logger.LogInformation($"to getcolumns: {to}");
            
            var metrics = _context.Metrics.Where(item=> item.CalculationModelId == request.Id)
                .OrderBy(x=>x.OrderNumber).ToList();
            var columns = new List<Column>();
            
            var calcModel = _context.CalculationModels.FirstOrDefault(x => x.Id == request.Id);
            columns.Add(new Column
            {
                Description = "SystemUserId",
                Name = "systemUserId",
                IsManual = false,
                IsVisible = false,
                IsGlobal = false,
                Color = "#FFFFFF",
                IsFixed = false,
                DataType = "string",
                AllowSearch = false,
                Format = "",
                Width = "0",
                Position = ""
            });
            columns.Add(new Column
            {
                Description = "Id",
                Name = "userId",
                IsManual = false,
                IsVisible = false,
                IsGlobal = false,
                Color = "#FFFFFF",
                IsFixed = false,
                DataType = "number",
                AllowSearch = false,
                Format = "",
                Width = "0",
                Position = ""
            });
            columns.Add(new Column
            {
                Description = "Сотрудник",
                Name = "userName",
                IsManual = false,
                IsVisible = true,
                IsGlobal = false,
                Color = "#FFFFFF",
                IsFixed = true,
                DataType = "string",
                AllowSearch = true,
                Format = "",
                Width = "200",                
                Position = ""
            });
            
            if (calcModel != null && calcModel.Id != 6 && calcModel.Id != 7 && calcModel.Id != 9 && calcModel.Id != 10) // Регион не отображаем у уз 
            {
                columns.Add(new Column
                {
                    Description = "Регион",
                    Name = "region",
                    IsManual = false,
                    IsVisible = true,
                    IsGlobal = false,
                    Color = "#FFFFFF",
                    IsFixed = true,
                    DataType = "string",
                    AllowSearch = true,
                    Format = "",
                    Width = "100",                
                    Position = ""
                });
            }
            if (calcModel != null && calcModel.Id is 7 or 9) // Регион не отображаем у уз 
            {
                columns.Add(new Column
                {
                    Description = "Должность",
                    Name = "position",
                    IsManual = false,
                    IsVisible = true,
                    IsGlobal = false,
                    Color = "#FFFFFF",
                    IsFixed = true,
                    DataType = "string",
                    AllowSearch = true,
                    Format = "",
                    Width = "200",                
                    Position = ""
                });
            }
            var months = SupportMethods.GetMonthIntervals(from, to);
            
            metrics.ForEach(metric =>
            {
                var isVisible = true;
                var isManual = metric.Source == MetricSource.Manual ? true : false;
                string[] exceptionsForManual = { "AHT", "ACSI" };
                if (exceptionsForManual.Contains(metric.Name))
                {
                    isManual = true;
                }

                string[] exceptionsForModelBack = {"b", "c", "r", "s", "ae"};
                if (exceptionsForModelBack.Contains(metric.Name) && calcModel.Id == 6)
                {
                    isManual = true;
                }

                string[] exceptionsForModelBackForInvisibleCol =
                    { "d","k","m","o","q", "u","w","y","ag", "be","bi","bk", "f", "i","ab","ac","bf","bg", "bn", "bp" };
                
                if (exceptionsForModelBackForInvisibleCol.Contains(metric.Name) && calcModel.Id == 6 &&
                    sysUser.AccessLevel == AccessLevel.User)
                {
                    isVisible = false;
                }

                if (metric.MetricRangeType == MetricRangeType.Uniq)
                {
                    columns.Add(new Column
                    {
                        Description = metric.Description,
                        Name = metric.Name,
                        IsManual = isManual,
                        IsVisible = true,
                        IsGlobal = metric.Level == MetricLevel.Global ? true : false,
                        Color = metric.Color,
                        DataType = "number",
                        AllowSearch = false,
                        Format = metric.NumFormat,                        
                        Position = "",
                        Width = "150"
                    });
                }
                else
                {
                    switch (months.Count)
                    {
                        case 1:
                        {
                            columns.Add(new Column
                            {
                                Description = metric.Description,
                                Name = metric.Name,
                                IsManual = isManual,
                                IsVisible = isVisible,
                                IsGlobal = metric.Level == MetricLevel.Global ? true : false,
                                Color = metric.Color,
                                DataType = "number",
                                AllowSearch = false,
                                Format = metric.NumFormat,                        
                                Position = "",
                                Width = "150"
                            });
                            break;
                        }
                        case 2:
                        case 3:
                        {
                            var counter = 1;
                            months.ForEach(month =>
                            {
                                var monthName = Api.Support.SupportMethods.GetMonthName(month.DateFrom);
                                columns.Add(new Column
                                {
                                    Description = metric.Description + " " + monthName,
                                    Name = metric.Name + counter,
                                    IsManual = isManual,
                                    IsVisible = isVisible,
                                    IsGlobal = metric.Level == MetricLevel.Global ? true : false,
                                    Color = metric.Color,
                                    DataType = "number",
                                    AllowSearch = false,
                                    Format = metric.NumFormat,
                                    Width = "150",                             
                                    Position = ""
                                });
                                counter++;
                            });                        
                            break;
                        }
                    } 
                }

                           
            });
            
            bool isVisible = !(calcModel.Id == 6 &&
                               sysUser.AccessLevel == AccessLevel.User);
            
            if (calcModel.CalculationType == CalculationType.quarter)
            {
                columns.Add(new Column
                {
                    Description = "Расчет",
                    Name = "total",
                    IsManual = false,
                    IsVisible = true,
                    IsGlobal = false,
                    Color = "#FFFFFF",
                    IsFixed = true,
                    DataType = "number",
                    AllowSearch = false,
                    Format = "",
                    Position = "right",
                    Width = "100"
                });
            }
            else
            {
                switch (months.Count)
                {
                    case 1:
                    {
                        columns.Add(new Column
                        {
                            Description = "Расчет",
                            Name = "total",
                            IsManual = false,
                            IsVisible = isVisible,
                            IsGlobal = false,
                            Color = "#FFFFFF",
                            IsFixed = true,
                            DataType = "number",
                            AllowSearch = false,
                            Format = "",
                            Position = "right",
                            Width = "100"
                        });
                        break;
                    }
                    case 2:
                    case 3:
                    {
                        var count = 1;
                        months.ForEach(month =>
                        {
                            var monthName = SupportMethods.GetMonthName(month.DateFrom);
                            columns.Add(new Column
                            {
                                Description = "Расчет за " + monthName,
                                Name = "total" + count,
                                IsManual = false,
                                IsVisible = isVisible,
                                IsGlobal = false,
                                Color = "#FFFFFF",
                                IsFixed = true,
                                DataType = "number",
                                AllowSearch = false,
                                Format = "",
                                Position = "right",
                                Width = "100"
                            });
                            count++;
                        });
                        break;
                    }
                }
            }
            
            return Ok(new
            {
                ent = "Columns",
                columns,
                calcModel.CalculationType
            });
        }

        [HttpPost]
        public IActionResult GetDataForGrid(FiltersData request)
        {
            _logger.LogInformation("GetDataForGrid started");
            var from = DateTime.Parse(request.from).AddHours(3);
            var to = DateTime.Parse(request.to).AddHours(3);
            
            _logger.LogInformation($"from GetDataForGrid: {from}");
            _logger.LogInformation($"to GetDataForGrid: {to}");
            
            var user = HttpContext.Items["User"] as User;
            var sysUser = _context.SystemUser.FirstOrDefault(x => x.DomainName == user.Username);
            
            var calcModel = _context.CalculationModels.FirstOrDefault(x => x.Id == request.CalculationModel);
            var users = Connection.GetUsersByPeriod(from, to, calcModel.UserGroupName);
            
            _logger.LogInformation($"Users: {users.Count}");
            
            var metrics = _context.Metrics
                .Where(y => y.CalculationModelId == request.CalculationModel)
                .Include(c=>c.MetricRange)
                .Include(c=>c.ConnectionModel)
                .Include(x=> x.MounthsGS)
                .Include(a => a.MetricsSubRange)
                .Include(coef => coef.MetricCoefs).OrderBy(x => x.OrderNumber).ToList();
            
            _logger.LogInformation($"metrics: {metrics.Count}");
            string errors = null;
            
            var data = new List<MetricsForUser>();
            var quarter = SupportMethods.GetQuarterNumber(from, to);
            var countDefaultValue = 0;
            try
            {
                metrics.ForEach(metric =>
                {
                    if (metric.Source is MetricSource.Sql or MetricSource.GoogleSheet)
                        countDefaultValue++;
            
                    switch (metric.Level)
                {                        
                    case MetricLevel.Global:
                    {
                         switch (metric.Source)
                         { 
                             case MetricSource.Sql:
                                 
                                 if (request.IsQuarterCalculation)
                                 {
                                     var count = 1;
                                     var dateFromQuarter = SupportMethods.GetMonthIntervals(from, to);
                                     var metricName = metric.Name;
                                     dateFromQuarter.ForEach(date =>
                                     {
                                         metric.Name = metricName + count++;
                                         var metricsFromSql = _context.GetSqlGlobalMetricValue(metric.Query, metric.Name,
                                             users.Select(x => x.Id).ToList()); 
                                         SupportMethods.AddGlobalSqlMetrics(metricsFromSql, metric, users, data);
                                     });
                                     break;
                                 }
                                 
                                 var metricsFromSql = _context.GetSqlGlobalMetricValue(metric.Query, metric.Name,
                                     users.Select(x => x.Id).ToList()); 
                                 SupportMethods.AddGlobalSqlMetrics(metricsFromSql, metric, users, data);
                                 break;
                             
                             case MetricSource.Manual:
                             {
                                 var metricsForManual = new List<MetricForEachUser>();
                                 if (metric.MetricRangeType == MetricRangeType.Quarter || request.IsQuarterCalculation)
                                 {
                                     var dateFromQuarter = SupportMethods.GetMonthIntervals(from, to);
                                     var count = 1;
                                     var metricName = metric.Name; 
                                     dateFromQuarter.ForEach(date =>
                                     {
                                         metric.Name = metricName + count++;
                                         users.ForEach(user =>
                                         {
                                             metricsForManual.Add(new MetricForEachUser
                                             {
                                                 UserId = user.Id,
                                                 MetricsValue = 0,
                                                 ValueType = MetricValueType.manualValue
                                             });
                                         }); 
                                         SupportMethods.GetDataFromMetrics(metricsForManual, data, users, metric, MetricSource.Manual);
                                     });                                     
                                 }
                                 else
                                 {
                                     users.ForEach(user =>
                                     {
                                         metricsForManual.Add(new MetricForEachUser
                                         {
                                             UserId = user.Id,
                                             MetricsValue = 0,
                                             ValueType = MetricValueType.manualValue
                                         });
                                     });
                                 
                                     SupportMethods.GetDataFromMetrics(metricsForManual, data, users, metric, MetricSource.Manual);
                                 }
                                    
                                 break;
                             }
            
                             case MetricSource.Metric:
                             {
                                 var dateFromQuarter = SupportMethods.GetMonthIntervals(from, to);
                                 var count = 1;
                                 var metricName = metric.Name; 
                                 dateFromQuarter.ForEach(date =>
                                 {
                                     var moreThenOneMonth = false;
                                     if (dateFromQuarter.Count > 1)
                                     {
                                         metric.Name = metricName + count;
                                         moreThenOneMonth = true;
                                     }
                                     
                                     SupportMethods.AddGlobalMetricsDataFromMetricSource(data, metric, moreThenOneMonth, count);
                                     count++;
                                 });
                                 
                                 break;
                             }
                         }
                         
                         break;
                     }
                    case MetricLevel.Period:
                     {
                         switch (metric)
                         {
                             case { Source: MetricSource.Sql }:
                             {
                                 if (!request.IsDetailedFilters)
                                 {
                                    var dateFromQuarter = SupportMethods.GetMonthIntervals(from, to);
                                    var count = 1;
                                    var metricName = metric.Name; 
                                    dateFromQuarter.ForEach(date =>
                                    {
                                        if (request.IsQuarterCalculation)
                                        {
                                            if (metric.MetricRangeType != MetricRangeType.Uniq)
                                            {
                                                metric.Name = metricName + count++;
                                            }
                                            else
                                            {
                                                var uniqMetric = data.FirstOrDefault();
                                                if (uniqMetric == null || uniqMetric.Metrics.ContainsKey(metric.Name)) return;
                                            }
                                        }
                                        
                                        var metricsForEachUsers = Connection.GetMetrics(metric.Query, date.DateFrom, date.DateTo, metric.ConnectionModel.Connection, metric.DefaultValue);
                                        
                                        if (metric.Description != "Коэф отсутствия")
                                        {
                                            SupportMethods.FillMetricsDefaultValue(users, metricsForEachUsers, metric);
                                        }
                                        else
                                        {
                                            SupportMethods.FillMetricsDefaultValueByUserName(users, metricsForEachUsers, metric); 
                                        }
                                        
                                        SupportMethods.GetDataFromMetrics(metricsForEachUsers, data, users, metric, MetricSource.Sql);  
                                    });                                                                       
                                 }
                                 else
                                 { 
                                    var months = SupportMethods.GetMonthIntervals(from, to);
                                    var count = 1;
                                    var metricName = metric.Name;
                                    months.ForEach(month =>
                                    {
                                        if (months.Count > 1)
                                        {
                                            metric.Name = metricName + count++;
                                        }
            
                                        var metricsForEachUsers = Connection.GetDetailedMetrics(metric.Query, month.DateFrom, month.DateTo, metric.ConnectionModel.Connection, 
                                            request.regionId, request.projectId, request.managerId, request.dealId, metric.DefaultValue);
                                        SupportMethods.FillMetricsDefaultValue(users, metricsForEachUsers, metric);
                                        SupportMethods.GetDataFromMetrics(metricsForEachUsers, data, users, metric, MetricSource.Sql); 
                                    });                                    
                                 }
            
                                 break;
                             }
                             case { Source: MetricSource.Manual }:
                             {
                                 var metricsForManual = new List<MetricForEachUser>();
                                 
                                 var months = SupportMethods.GetMonthIntervals(from, to);
                                 var count = 1;
                                 var metricName = metric.Name;
                                 months.ForEach(month =>
                                 {
                                     if (months.Count > 1 && metric.MetricRangeType != MetricRangeType.Uniq)
                                     {
                                         metric.Name = metricName + count++;
                                     }
            
                                     if (metric.MetricRangeType == MetricRangeType.Uniq)
                                     {
                                         var uniqMetric = data.FirstOrDefault();
                                         if (uniqMetric == null || uniqMetric.Metrics.ContainsKey(metric.Name)) return;
                                     }
                                     
                                     users.ForEach(user =>
                                     {
                                         metricsForManual.Add(new MetricForEachUser
                                         {
                                             UserId = user.Id,
                                             MetricsValue = 0,
                                             ValueType = MetricValueType.manualValue
                                         });
                                     });
                                     SupportMethods.GetDataFromMetrics(metricsForManual, data, users, metric, MetricSource.Manual);
                                 });                                 
            
                                 break;
                             }
                             case { Source: MetricSource.GoogleSheet }:
                             {
                                 var months = SupportMethods.GetMonthIntervals(from, to);
                                 var count = 1;
                                 var metricName = metric.Name;
                                 months.ForEach(date =>
                                 {
                                     if (months.Count > 1)
                                     {
                                         metric.Name = metricName + count++;
                                     }
                                     
                                     if (metric.MetricRangeType is MetricRangeType.QuarterAndMultiMonth or MetricRangeType.AdditionalShift or MetricRangeType.QuarterAndAmount or MetricRangeType.MultiMonth or MetricRangeType.MultiRanges)
                                     {
                                         var gsData = metric.MounthsGS.FirstOrDefault(x => x.From == date.DateFrom);
                                        
                                         if (gsData != null)
                                         {
                                             metric.GSAddress = gsData.GSAddress;
                                             metric.GSRange = gsData.GSRange;
                                             metric.GSFirstRow = gsData.GSFirstRow;
                                         }
                                         else if (metric.GSAddress == null)
                                         {
                                             throw new Exception(
                                                 "Не найден GoogleSheet за указанный период времени для метрики " +
                                                 metric.Description);
                                         }
                                     }
            
                                     var metricsFromGs = new List<MetricForEachUser>();
            
                                     if (months.Count == 3)
                                     {
                                         metricsFromGs  =  _googleSheetsService.GetMetricsData(metric.GSAddress, metric.GSRange, date.DateFrom, date.DateTo, metric.GSFirstRow, metric.Query, metric.MetricRangeType, calcModel.UserGroupName, sysUser.AccessLevel, sysUser.DomainName, metric.DefaultValue, count-1,  quarter, metric.Name, metric.MetricsSubRange);
                                     }
                                     else
                                     {
                                         
                                         metricsFromGs = _googleSheetsService.GetMetricsData(metric.GSAddress, metric.GSRange, from, to, metric.GSFirstRow, metric.Query, metric.MetricRangeType, calcModel.UserGroupName, sysUser.AccessLevel,  sysUser.DomainName, metric.DefaultValue, quarter,  null, metric.Name, metric.MetricsSubRange);
                                         _logger.LogInformation($"GS Metric Name: {metricName}");
                                         _logger.LogInformation($"count metricsFromGs: {metricsFromGs.Count}");
                                         foreach (var metricFromGs in metricsFromGs)
                                         {
                                             _logger.LogInformation($"username: {metricFromGs.UserName} metricsValue:{metricFromGs.MetricsValue}");
                                         }
                                     }
            
                                     users.ForEach(user =>
                                     {
                                         if (metricsFromGs.FirstOrDefault(item => item.UserId == user.Id) == null)
                                         {
                                             metricsFromGs.Add(new MetricForEachUser
                                             {
                                                 UserId = user.Id,
                                                 ValueType = MetricValueType.defaultValue,
                                                 MetricsValue = (double)metric.DefaultValue
                                             });
                                         }
                                     });
                                     
                                     SupportMethods.GetDataFromMetrics(metricsFromGs, data, users, metric, MetricSource.Sql); 
                                });
                                 break;
                             }
                             case { Source: MetricSource.Metric }:
                             {
                                 if (metric.MetricRangeType is MetricRangeType.Quarter || request.IsQuarterCalculation)
                                 {
                                     var dateFromQuarter = SupportMethods.GetMonthIntervals(from, to);
                                     var count = 1;
                                     var metricName = metric.Name; 
                                     dateFromQuarter.ForEach(date =>
                                     {
                                         var formula = SupportMethods.GetFormulaAndVariablesFromQueryWithMonthNumber(metric.Query, count);
                                         
                                         metric.Name = metricName + count++;
                                         data.ForEach(item =>
                                         {
                                             var arguments = new List<Argument>();
                                             var neededMetrics =
                                                 SupportMethods.FilterMetricsByNeededKey(item.Metrics, formula.Variables);
                                             
                                             foreach (var keyValuePair in neededMetrics)
                                             {
                                                 var argument = new Argument(keyValuePair.Key, keyValuePair.Value);
                                                 arguments.Add(argument);
                                             }
                                             var ex = new Expression(formula.Formula, arguments.ToArray());
                                             var calculationResult = ex.calculate();
                                             
                                             if (double.IsNaN(calculationResult))
                                             {
                                                 calculationResult = 0;
                                             }
                                             
                                             var ar = new string[] { "bj1", "bj2", "bj3" };
                                             //костыль для расчета % Выполнения плана бронирований ВТМ+ИТМ у которых отсутствует план бронирований
                                             if (calculationResult == 0 && ar.Contains(metric.Name))
                                             {
                                                 calculationResult = 100;
                                             }
                                             
                                             if (metric.MetricRange.Count > 0)
                                             {
                                                 var value = calculationResult / metric.StandardValue;
                                                 var coefValue = SupportMethods.FindRangeCoef(metric.MetricRange, value);
                                                 calculationResult =  coefValue;                                                 
                                             }
                                             
                                             if (metric.MetricCoefs.Count > 0)
                                             {
                                                 var region = users.FirstOrDefault(x => x.Id == item.UserId)?.Region;
            
                                                 if (region != null)
                                                 { 
                                                     var coef = metric.MetricCoefs.FirstOrDefault(x=> x.Name == region)!.Value;  
                   
                                                     if (coef != 0)
                                                         calculationResult *= coef;
                                                 }               
               
                                             }
            
                                             calculationResult = Math.Round(calculationResult, 2);
                                                                                          
                                             item.Metrics.Add(metric.Name, calculationResult);
                                         });
                                         
                                     });   
                                 }
                                 else
                                 {
                                     var months = SupportMethods.GetMonthIntervals(from, to);
                                     var counter = 1;
                                     var metricName = metric.Name; 
                                     months.ForEach(month =>
                                     {
                                         var isMoreThenOneMonth = false;
                                         
                                         if (months.Count > 1 && metric.MetricRangeType != MetricRangeType.Uniq)
                                         {
                                             metric.Name = metricName + counter;
                                             isMoreThenOneMonth = true;
                                         }
            
                                         if (metric.MetricRangeType == MetricRangeType.Uniq)
                                         {
                                             var uniqMetric = data.FirstOrDefault();
                                             if (uniqMetric == null || uniqMetric.Metrics.ContainsKey(metric.Name)) return;
                                         }
            
                                         SupportMethods.AddMetricsDataFromMetricSourceMetric(data, metric, users, isMoreThenOneMonth, counter);
                                         counter++;
                                     });                                     
                                 }
                                 break;
                             }
                         }            
                         break;
                     }
                    case MetricLevel.User:
                     {
                         switch (metric.Source)
                         { 
                             case MetricSource.Sql:
            
                                 var metricsFromSql = _context.GetSqlUserMetricValue(metric.Query,
                                     users.Select(x => x.Id).ToList());
                                 
                                 SupportMethods.GetDataFromMetrics(metricsFromSql, data, users, metric, MetricSource.Sql);
                                 
                                 break;
                             
                             case MetricSource.Manual:
                             {
                                 var metricsForManual = _context.GetSqlUserMetricValue(metric.Query,
                                     users.Select(x => x.Id).ToList());
                                 
                                 SupportMethods.GetDataFromMetrics(metricsForManual, data, users, metric, MetricSource.Manual);
                                
                                 break;
                             }
                         }
                         break;
                     }
                    case MetricLevel.UserPeriod:
                     {
                         goto case MetricLevel.Period;  
                     }
                 }
             });  
               
            }
            catch (Exception e)
            {
                _logger.LogError(e, "Bad data for grid!!");
                errors = e.Message;
            }

            if (sysUser.AccessLevel == AccessLevel.User)
            {
                var userGuid = Connection.GetUserGuid(sysUser.DomainName);
                data = data.Where(item => item.SystemUserId == userGuid).ToList();
            }
            
            data = data.OrderBy(item => item.UserId).ToList();
            data = data.Where(item => item.DefaultValue.Count < countDefaultValue).ToList();
            
            if (calcModel.Id is 7 or 9)
            {
                var filteredData = new List<MetricsForUser>();
                data.ForEach(item =>
                {
                    var count = item.DefaultValue.Count;
                    var position = users.FirstOrDefault(user => user.SystemUserId == item.SystemUserId).Position;
                    item.Metrics.Add("position", position);
                });
            }
            
            return Ok(new { ent = "dataGrid", data, errors });            
        }        

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult GetCalculationMetric(DataGridModel request)
        {
            var calcModel =_context.CalculationModels.FirstOrDefault(x => x.Id == request.CalculationModelId);
            var from = DateTime.Parse(request.DateFrom).AddHours(3);
            var to = DateTime.Parse(request.DateTo).AddHours(3);
            request.Metrics.ForEach(metric =>
            {
                var arguments = new List<Argument>();
                
                foreach (var keyValuePair in metric)
                {
                    if (keyValuePair.Key != "userName" && keyValuePair.Key != "userId" 
                                                       && keyValuePair.Key != "systemUserId"
                                                       && keyValuePair.Key != "total"
                                                       && keyValuePair.Key != "total1"
                                                       && keyValuePair.Key != "total2" 
                                                       && keyValuePair.Key != "total3" 
                                                       && keyValuePair.Key != "region"
                                                       && keyValuePair.Key != "position")
                    {
                        var argument = new Argument(keyValuePair.Key, double.Parse(keyValuePair.Value.ToString(), CultureInfo.InvariantCulture));
                        arguments.Add(argument);
                    }
                    
                }
                var months = SupportMethods.GetMonthIntervals(from, to);
                var counter = 1;
                if (months.Count > 1 && calcModel.CalculationType != CalculationType.quarter)
                {
                    months.ForEach(month =>
                    {
                        var newFormula = SupportMethods.AddCountToVariables(calcModel.Formula, counter);
                        var ex = new Expression(newFormula, arguments.ToArray());
                        var calculationTotal = ex.calculate();
                        calculationTotal = Math.Round(calculationTotal, 0);
                        
                        if (metric.FirstOrDefault(item => item.Key == "total"+counter).Key == null)
                        {
                            metric.Add("total"+counter, calculationTotal);
                        }
                        else
                        {
                            metric.Remove("total"+counter);
                            metric.Add("total"+counter, calculationTotal);
                        }
                        counter++;
                    });
                }
                else
                {
                    var ex = new Expression(calcModel.Formula, arguments.ToArray());
                    var calculationTotal = ex.calculate();
                    calculationTotal = Math.Round(calculationTotal, 0);
                    
                    if (metric.FirstOrDefault(item => item.Key == "total").Key == null)
                    {
                        metric.Add("total", calculationTotal);
                    }
                    else
                    {
                        metric.Remove("total");
                        metric.Add("total", calculationTotal);
                    }
                }
                
            });

            return Ok(new {etn = "calculation", request.Metrics});
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public void SaveSolution(SaveSoulutionRequest request)
        {
            var solution = _context.Solutions.FirstOrDefault(item => item.Id == request.SolutionId);
            solution.Status = SolutionStatus.Done;
            solution.CompletedDate = DateTime.Now;
            solution.SolutionName = string.Join("_", solution.SolutionName, request.ModelName);
            var history = new List<CalculationHistory>();            
            try
            {
                var jArray = JsonConvert.DeserializeObject<dynamic>(request.DataGrid);
            
                foreach (JObject jObject in jArray)
                {                    
                    foreach (var keyValue in jObject)
                    {
                        if (keyValue.Key != "userName" && keyValue.Key != "userId" && keyValue.Key != "region")
                        {
                            var userGuid = Guid.Empty;
                            
                            if (jObject["systemUserId"] != null)
                            {
                                userGuid = Guid.Parse(jObject["systemUserId"].ToString());
                            }

                            var record = new CalculationHistory
                            {
                                SolutionId = request.SolutionId,
                                UserId = Int32.Parse(jObject["userId"].ToString()),
                                SystemUserId = userGuid,
                                ColumnName = keyValue.Key,
                                ColumnValue = keyValue.Value.ToString()
                            };
                            
                            history.Add(record);
                        }
                    }
                }
                
                var metrics = _context.Metrics.Where(item => item.CalculationModelId == request.FiltersData.CalculationModel)
                    .Include(x=>x.MetricRange).ToList();
                metrics.ForEach(metric =>
                {
                    if (!metric.MetricRange.Any()) return;
                    
                    var metricRange = metric.MetricRange.OrderByDescending(x => x.ResultValue).ToList();
                    
                    metricRange.ForEach(x =>
                    {
                        _context.RangeHistory.Add(new RangeHistory
                        {
                            SolutionId = request.SolutionId,
                            MetricId = x.MetricId,
                            RangeFrom = x.RangeFrom,
                            RangeTo = x.RangeTo,
                            ResultValue = x.ResultValue,
                            Description = x.Description
                        });
                        
                        _context.SaveChanges();
                    });

                });
                
                var from = DateTime.Parse(request.FiltersData.from).AddHours(3);
                var to = DateTime.Parse(request.FiltersData.to).AddHours(3);
                
                var fromYear = from.Year;
                var fromMonth = from.Month - 1;
                
                _context.FiltersHistory.AddRange(new List<FiltersHistory>
                {
                    new FiltersHistory
                    {
                        SolutionId = request.SolutionId,
                        FilterName = FilterName.CalculationModel,
                        FilterValue = request.FiltersData.CalculationModel
                    },
                    new FiltersHistory
                    {
                        SolutionId = request.SolutionId,
                        FilterName = FilterName.IsQuarter,
                        FilterValue = Convert.ToInt32(request.FiltersData.IsQuarterCalculation)
                    },
                    new FiltersHistory {
                        SolutionId = request.SolutionId,
                        FilterName = FilterName.IsDetailedFilters,
                        FilterValue = Convert.ToInt32(request.FiltersData.IsDetailedFilters)
                    },
                    new FiltersHistory
                    {
                        SolutionId = request.SolutionId,
                        FilterName = FilterName.Year,
                        FilterValue = fromYear
                    },
                    new FiltersHistory
                    {
                        SolutionId = request.SolutionId,
                        FilterName = FilterName.Mounth,
                        FilterValue = fromMonth
                    }
                });
                
                _context.CalculationHistory.AddRange(history);
                _context.SaveChanges();
            }
            catch (Exception e)
            {
                throw new  Exception (e.Message);
            }            
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult GetExcel(GetExcelRequest request)
        {
            var user = HttpContext.Items["User"] as User;
            var sysUser =
                _context.SystemUser.FirstOrDefault(sysUser => sysUser.DomainName.ToLower() == user.Username.ToLower());
            
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage excel = new ExcelPackage();
            var workSheet = excel.Workbook.Worksheets.Add("Sheet1");
            var jsonInput = request.DataGrid;
            var jArray = JsonConvert.DeserializeObject<dynamic>(jsonInput);
            var excelCol = 1;
            var excelRow = 2;
            
            //Костыль для уз им нужны доп пустые колонки, как придумаю что получше переделаю

            switch (request.CalculationModelId)
            {
                case 6:
                    if (sysUser.AccessLevel == AccessLevel.User)
                    {
                        var columnToRemoveForExcel = new List<string>
                        {
                            "d", "k", "m","o","q", "u","w","y","ag", "be","bi","bk","ee", "f", "i","ab","ac","bf","bg", "total"
                        };
                        request.Column.RemoveAll(x => columnToRemoveForExcel.Contains(x.name));
                        request.Column.FindAll(column => column.name != "userId" && column.name != "systemUserId").ForEach(col =>
                        {
                            workSheet.Cells[1, excelCol].Value = col.description;
                            excelCol++;
                        });
                    }                    
                    
                    foreach (JObject jObject in jArray)
                    {
                        excelCol = 1;
                        request.Column.FindAll(column => column.name != "userId" && column.name != "systemUserId").ForEach(col =>
                        {
                            if (jObject.GetValue(col.name) != null)
                                workSheet.Cells[excelRow, excelCol].Value = jObject.GetValue(col.name)!.ToString();
                            excelCol++;
                        });
                        excelRow++;
                    }
                    break;
                case 7:
                {
                    request.Column.Insert(42, new ColName
                    {
                        name = "exrta1",
                        description = "ПП"
                    });
                    request.Column.Insert(45, new ColName
                    {
                        name = "exrta2",
                        description = "Доп. Смена"
                    });
                    request.Column.Insert(46, new ColName
                    {
                        name = "exrta3",
                        description = "Переселение (кол-во смен)"
                    });
                    request.Column.Insert(47, new ColName
                    {
                        name = "exrta4",
                        description = "Доп. премия"
                    });
                    var columnToRemove = new List<string>
                    {
                        "aa", "ab", "ac", "ad", "ae", "af", "ag", "ah", "ai", "aj", "ak", "al", "an", "ao", "ap", "aq", "ar", "bc", "bd"
                    };
                    request.Column.RemoveAll(x => columnToRemove.Contains(x.name));
                    request.Column.FindAll(column => column.name != "userId" && column.name != "systemUserId").ForEach(col =>
                    {
                        // var description
                        workSheet.Cells[1, excelCol].Value = col.description;
                        excelCol++;
                    });
            
                    foreach (JObject jObject in jArray)
                    {
                        excelCol = 1;
                        request.Column.FindAll(column => column.name != "userId" && column.name != "systemUserId").ForEach(col =>
                        {
                            if (jObject.GetValue(col.name) != null)
                                workSheet.Cells[excelRow, excelCol].Value = jObject.GetValue(col.name)!.ToString();
                            excelCol++;
                        });
                        excelRow++;
                    }

                    break;
                }
                case 9:
                {
                    request.Column.FindAll(column => column.name != "userId" && column.name != "systemUserId").ForEach(col =>
                    {
                        // var description
                        workSheet.Cells[1, excelCol].Value = col.description;
                        excelCol++;
                    });
            
                    foreach (JObject jObject in jArray)
                    {
                        excelCol = 1;
                        request.Column.FindAll(column => column.name != "userId" && column.name != "systemUserId").ForEach(col =>
                        {
                            if (jObject.GetValue(col.name) != null)
                                workSheet.Cells[excelRow, excelCol].Value = jObject.GetValue(col.name)!.ToString();
                            excelCol++;
                        });
                        excelRow++;
                    }

                    break;
                }
                default:
                {
                    request.Column.FindAll(column => column.name != "userId").ForEach(col =>
                    {
                        // var description
                        workSheet.Cells[1, excelCol].Value = col.description;
                        excelCol++;
                    });
            
                    foreach (JObject jObject in jArray)
                    {
                        excelCol = 1;
                        request.Column.FindAll(column => column.name != "userId").ForEach(col =>
                        {
                            if (jObject.GetValue(col.name) != null)
                                workSheet.Cells[excelRow, excelCol].Value = jObject.GetValue(col.name)!.ToString();
                            excelCol++;
                        });
                        excelRow++;
                    }

                    break;
                }
            }            
            
            workSheet.Cells[workSheet.Dimension.Address].AutoFitColumns();
            var headerCells = workSheet.Cells[1, 1, 1, workSheet.Dimension.Columns];
            headerCells.Style.Fill.PatternType = ExcelFillStyle.Solid;
            headerCells.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(86, 152, 200));
            headerCells.Style.Font.Color.SetColor(System.Drawing.Color.White);
            var excelData = excel.GetAsByteArray();
            
            return Ok(excelData);
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult GetHistoryCalculation(SolutionId request)
        {
            var usersGroups = _context.CalculationHistory.Where(item => item.SolutionId == request.Id)
                    .GroupBy(x => x.UserId).ToList();
            
            var answer = new List<MetricsForUser>();
            
            var columnNames = usersGroups.FirstOrDefault().Select(x=>x.ColumnName).ToList();
            var filters = _context.FiltersHistory.Where(item => item.SolutionId.ToString() == request.Id.ToString()).Include(x=>x.Solution).ToList();
            var users = new List<RepDepUser>();
            var calcModal = filters.FirstOrDefault(x => x.FilterName == FilterName.CalculationModel);
            var calcM = _context.CalculationModels.FirstOrDefault(x => x.Id == calcModal.FilterValue);
            
            var yearFilter = filters.FirstOrDefault(x => x.FilterName == FilterName.Year);
            var quarterFilter = filters.FirstOrDefault(x => x.FilterName == FilterName.Quarter);
            var monthFilter = filters.FirstOrDefault(x => x.FilterName == FilterName.Mounth);

            var year = yearFilter?.FilterValue ?? DateTime.Now.Year;
            var quarter = quarterFilter != null ? quarterFilter.FilterValue : 0;
            var month = monthFilter?.FilterValue ?? 0;
                
            DateTime dateFrom, dateTo;

            if (quarter != 0)
            {
                var date = SupportMethods.GetDateFromMonth(year, quarter, month);
                dateFrom = date.DateFrom;
                dateTo = date.DateTo;
            }
            else
            {
                dateFrom = new DateTime(year, month, 1);
                dateTo = dateFrom.AddMonths(1).AddDays(-1);
            }

            users = Connection.GetUsersByPeriod(dateFrom, dateTo, calcM.UserGroupName);
            
            var columns = new List<Column>();
            var ranges = new List<MetricRangeAnswer>();
            
            
            if (calcModal != null)
            {
                var metrics = _context.Metrics.Where(x => x.CalculationModelId == calcModal.FilterValue)
                    .Include(x => x.RangeHistory).ToList();
                metrics.ForEach(metric =>
                {
                    if (!metric.RangeHistory.Any()) return;

                    var rangeHistory = new List<RangeHistory>();
                    rangeHistory = metric.RangeHistory.Where(item =>                    
                        item.SolutionId == request.Id
                    ).OrderByDescending(x => x.ResultValue).ToList();

                    var rangesHistory = new MetricRangeAnswer
                    {
                        MetricId = metric.Id,
                        Color = metric.Color,
                        MetricValue = metric.StandardValue,
                        MetricName = metric.Description,
                        RangeHistories = rangeHistory
                    };
                    
                    ranges.Add(rangesHistory);
                });
            }

            columns.Add(new Column
            {
                Description = "Id",
                Name = "userId",
                IsManual = false,
                IsVisible = false,
                IsGlobal = false,
                Color = "#FFFFFF",
                IsFixed = false,
                DataType = "number",
                AllowSearch = false,
                Format = "",
                Width = "0",
                Position = ""
            });
            
            columns.Add(new Column
            {
                Description = "SystemUserId",
                Name = "systemUserId",
                IsManual = false,
                IsVisible = false,
                IsGlobal = false,
                Color = "#FFFFFF",
                IsFixed = false,
                DataType = "string",
                AllowSearch = false,
                Format = "",
                Width = "0",
                Position = ""
            });
            
            columns.Add(new Column
            {
                Description = "Сотрудник",
                Name = "userName",
                IsManual = false,
                IsVisible = true,
                IsGlobal = false,
                Color = "#FFFFFF",
                IsFixed = true,
                DataType = "string",
                AllowSearch = true,
                Format = "",
                Width = "200",                
                Position = ""
            });
            
            if (calcM.Id != null && calcM.Id != 6 && calcM.Id != 7 && calcM.Id != 9 && calcM.Id != 10)
                columns.Add(new Column
                {
                    Description = "Регион",
                    Name = "region",
                    IsManual = false,
                    IsVisible = true,
                    IsGlobal = false,
                    Color = "#FFFFFF",
                    IsFixed = true,
                    DataType = "string",
                    AllowSearch = true,
                    Format = "",
                    Width = "200",                
                    Position = ""
                });
            
            columnNames.ForEach(col =>
            {
                switch (col)
                {
                    case "total":
                        columns.Add(new Column
                        {
                            Description = "Расчет",
                            Name = "total",
                            IsManual = false,
                            IsVisible = true,
                            IsGlobal = false,
                            Color = "#FFFFFF",
                            IsFixed = true,
                            DataType = "number",
                            AllowSearch = false,
                            Format = "",
                            Position = "right",
                            Width = "100"
                        });
                        break;
                    case "total1":
                        columns.Add(new Column
                        {
                            Description = "Расчет первый месяц",
                            Name = "total1",
                            IsManual = false,
                            IsVisible = true,
                            IsGlobal = false,
                            Color = "#FFFFFF",
                            IsFixed = true,
                            DataType = "number",
                            AllowSearch = false,
                            Format = "",
                            Position = "right",
                            Width = "100"
                        });
                        break;
                    case "total2":
                        columns.Add(new Column
                        {
                            Description = "Расчет второй месяц",
                            Name = "total2",
                            IsManual = false,
                            IsVisible = true,
                            IsGlobal = false,
                            Color = "#FFFFFF",
                            IsFixed = true,
                            DataType = "number",
                            AllowSearch = false,
                            Format = "",
                            Position = "right",
                            Width = "100"
                        });
                        break;
                    case "total3":
                        columns.Add(new Column
                        {
                            Description = "Расчет третий месяц",
                            Name = "total3",
                            IsManual = false,
                            IsVisible = true,
                            IsGlobal = false,
                            Color = "#FFFFFF",
                            IsFixed = true,
                            DataType = "number",
                            AllowSearch = false,
                            Format = "",
                            Position = "right",
                            Width = "100"
                        });
                        break;
                    default:
                    {
                        var pattern = "[123]";        
                        var colName = Regex.Replace(col, pattern, "");
                        var isQuarter =
                            filters.FirstOrDefault(x => x.FilterName == FilterName.IsQuarter && x.FilterValue == 0);
                    
                        if (calcM.CalculationType == CalculationType.month && isQuarter != null)
                        {
                            colName = col;
                        }

                        if (colName != "systemUserId")
                        {
                            var column = new Column
                            {
                                Name = col,
                                Description = _context.Metrics.FirstOrDefault(x=>x.Name == colName)?.Description,
                                IsManual = false,
                                IsVisible = true,
                                IsGlobal = false,
                                Color = _context.Metrics.FirstOrDefault(x=>x.Name == colName)?.Color,
                                DataType = "number",
                                AllowSearch = false,
                                Format = "",
                                Width = "150",                                                     
                                Position = ""
                            };
                    
                            columns.Add(column);
                        }

                        break;
                    }
                }
            });
            usersGroups.ForEach(userGroup =>
            {
                var item = new MetricsForUser
                {
                    UserId = userGroup.FirstOrDefault().UserId,
                    Metrics = new Dictionary<string, dynamic>()
                };
                var test = users.FirstOrDefault(x => x.Id == item.UserId);
                item.Metrics.Add("userName", users.FirstOrDefault(x=>x.Id == item.UserId)!.Name);
                item.Metrics.Add("userId", users.FirstOrDefault(x=>x.Id == item.UserId)!.Id);
                item.Metrics.Add("region", users.FirstOrDefault(x=> x.Id == item.UserId)!.Region);
                foreach (var calculation in userGroup)
                {
                    if (item.Metrics.FirstOrDefault(i => i.Key == calculation.ColumnName)!.Key == null)
                    {
                        item.Metrics.Add(calculation.ColumnName, calculation.ColumnValue);
                    }
                    else
                    {
                        item.Metrics.Remove(calculation.ColumnName);
                        item.Metrics.Add(calculation.ColumnName, calculation.ColumnValue);                        
                    }
                }
                
                answer.Add(item);
            });
            
            return Ok(new { etn = "history", answer, columns, filters, ranges });
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult GetDetailedFilterData(DateRange request)
        {
            var userData = Connection.GetUserDataFromSql(request.From, request.To, request.CalculationModel);
            var regions = new List<Region>();
            var projects = new List<Project>();
            var managers = new List<Manager>();
            var deals = new List<Deal>();
            userData.ForEach(item =>
            {
                if (regions.FirstOrDefault(x => x.regionId == item.regionId) == null)
                    regions.Add(new Region
                    {
                        region = item.region,
                        regionId = item.regionId
                    });
                
                if (projects.FirstOrDefault(x => x.projectId == item.projectId) == null)
                    projects.Add(new Project
                    {
                        project = item.project,
                        projectId = item.projectId,
                        regionId = item.regionId
                    });
                
                if (managers.FirstOrDefault(x=> x.managerId == item.managerId) == null)
                    managers.Add(new Manager
                    {
                        manager = item.manager,
                        managerId = item.managerId
                    });
                
                if (deals.FirstOrDefault(x=> x.dealId == item.dealId) == null)
                    deals.Add(new Deal
                    {
                        deal = item.deal,
                        dealId = item.dealId,
                        projectId = item.projectId,
                    });
            });
            
            return Ok(new { etn = "history", regions = regions.OrderBy(x=>x.region).ToList(), 
                                             projects = projects.OrderBy(x=>x.project).ToList(), 
                                             managers = managers.OrderBy(x=>x.manager).ToList(),
                                             deals = deals.OrderBy(x => x.deal).ToList()});
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult GetDetailedExcel(DetailedFilters request)
        {
            var deals = Connection.GetDealsDetais(request.from, request.to, request.regionId, request.projectId, request.managerId, request.dealId, request.calculationModal);
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage excel = new ExcelPackage();
            var workSheet = excel.Workbook.Worksheets.Add("Детализация по сделкам");
            workSheet.Cells[1, 1].Value = "ФИО";
            workSheet.Cells[1, 2].Value = "Должность";
            workSheet.Cells[1, 3].Value = "Регион";           
            workSheet.Cells[1, 4].Value = "ЖК";
            workSheet.Cells[1, 5].Value = "Тип АПП";
            workSheet.Cells[1, 6].Value = "Дата";
            workSheet.Cells[1, 7].Value = "Сделка";
            
            var row = 2;
            foreach (var deal in deals)
            {
                workSheet.Cells[row, 1].Value = deal.manager;
                workSheet.Cells[row, 2].Value = deal.position;
                workSheet.Cells[row, 3].Value = deal.region;
                workSheet.Cells[row, 4].Value = deal.project;
                workSheet.Cells[row, 5].Value = deal.appType;
                workSheet.Cells[row, 6].Value = deal.dealDate;
                workSheet.Cells[row, 7].Value = deal.deal; 
                row++; 
            }
            
            workSheet.Cells.AutoFitColumns();
            var headerCells = workSheet.Cells[1, 1, 1, workSheet.Dimension.Columns];
            headerCells.Style.Fill.PatternType = ExcelFillStyle.Solid;
            headerCells.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(86, 152, 200));
            headerCells.Style.Font.Color.SetColor(System.Drawing.Color.White);
            var excelData = excel.GetAsByteArray();
            return Ok(excelData);
        }

        [Microsoft.AspNetCore.Mvc.HttpPost]
        public IActionResult LoadDetailedExcelForTroubleshooting(DateRange request)
        {
            var callRecordsOut = Connection.GetCallRecordsOut(request.From, request.To);
            var callRecordsIn = Connection.GetCallRecordsIn(request.From, request.To);
            var inquiry = Connection.GetCallInquiry(request.From, request.To);
            
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
            ExcelPackage package  = new ExcelPackage();
            
            var outSheet = package.Workbook.Worksheets.Add("Исходящие звонки");
            outSheet.Cells[1, 1].Value = "ФИО менеджера";
            outSheet.Cells[1, 2].Value = "Дата звонка";
            outSheet.Cells[1, 3].Value = "Точное время звонка";
            outSheet.Cells[1, 4].Value = "Статус звонка";
            outSheet.Cells[1, 5].Value = "Длительность в секундах";
            outSheet.Cells[1, 6].Value = "Ссылка на звонок";
            outSheet.Cells[1, 7].Value = "Учитывается в мотивации";
            
            for (int i = 0; i < callRecordsOut.Count; i++)
            {
                var record = callRecordsOut[i];
                outSheet.Cells[i + 2, 1].Value = record.ManagerFullName;
                outSheet.Cells[i + 2, 2].Value = record.CallDate.ToString("yyyy-MM-dd");
                outSheet.Cells[i + 2, 3].Value = record.CallTime.ToString(@"hh\:mm\:ss");
                outSheet.Cells[i + 2, 4].Value = record.CallStatus;
                outSheet.Cells[i + 2, 5].Value = record.CallDurationInSeconds;
                outSheet.Cells[i + 2, 6].Value = record.CallLink;
                outSheet.Cells[i + 2, 7].Value = record.IsIncludedInMotivation;
            }
            
            outSheet.Cells[1, 1, callRecordsOut.Count + 1, 7].AutoFitColumns();
            
            var inSheet = package.Workbook.Worksheets.Add("Входящие звонки");
            inSheet.Cells[1, 1].Value = "ФИО менеджера";
            inSheet.Cells[1, 2].Value = "Дата звонка";
            inSheet.Cells[1, 3].Value = "Точное время звонка";
            inSheet.Cells[1, 4].Value = "Статус звонка";
            inSheet.Cells[1, 5].Value = "Кем завершен звонок";
            inSheet.Cells[1, 6].Value = "Длительность в секундах";
            inSheet.Cells[1, 7].Value = "Ссылка на звонок";
            inSheet.Cells[1, 8].Value = "Учитывается в мотивации";
            
            for (int i = 0; i < callRecordsIn.Count; i++)
            {
                var record = callRecordsIn[i];
                inSheet.Cells[i + 2, 1].Value = record.ManagerFullName;
                inSheet.Cells[i + 2, 2].Value = record.CallDate.ToString("yyyy-MM-dd");
                inSheet.Cells[i + 2, 3].Value = record.CallTime.ToString(@"hh\:mm\:ss");
                inSheet.Cells[i + 2, 4].Value = record.CallStatus;
                inSheet.Cells[i + 2, 5].Value = record.CallCompletedBy;
                inSheet.Cells[i + 2, 6].Value = record.CallDurationInSeconds;
                inSheet.Cells[i + 2, 7].Value = record.CallLink;
                inSheet.Cells[i + 2, 8].Value = record.IsIncludedInMotivation;
            }
            
            inSheet.Cells[1, 1, callRecordsIn.Count + 1, 8].AutoFitColumns();
            
            var inquirySheet = package.Workbook.Worksheets.Add("Обращения");
            inquirySheet.Cells[1, 1].Value = "ФИО менеджера";
            inquirySheet.Cells[1, 2].Value = "Дата создания обращения";
            inquirySheet.Cells[1, 3].Value = "Точное время взятия в работу";
            inquirySheet.Cells[1, 4].Value = "Дата закрытия обращения";
            inquirySheet.Cells[1, 5].Value = "Время закрытия обращения";
            inquirySheet.Cells[1, 6].Value = "Просрочено по закрытию";
            inquirySheet.Cells[1, 7].Value = "Подразделение, ответственное за просрочку";
            inquirySheet.Cells[1, 8].Value = "Категория обращения";
            inquirySheet.Cells[1, 9].Value = "Номер обращения";
            inquirySheet.Cells[1, 10].Value = "Ссылка на обращение";
            
            for (int i = 0; i < inquiry.Count; i++)
            {
                var record = inquiry[i];
                inquirySheet.Cells[i + 2, 1].Value = record.ManagerFullName;
                inquirySheet.Cells[i + 2, 2].Value = record.CreationDate.ToString("yyyy-MM-dd");
                inquirySheet.Cells[i + 2, 3].Value = record.WorkStartTime.ToString(@"hh\:mm\:ss");
                inquirySheet.Cells[i + 2, 4].Value = record.ClosureDate.ToString("yyyy-MM-dd");
                inquirySheet.Cells[i + 2, 5].Value = record.ClosureTime;
                inquirySheet.Cells[i + 2, 6].Value = record.IsOverdue;
                inquirySheet.Cells[i + 2, 7].Value = record.ResponsibleDepartment;
                inquirySheet.Cells[i + 2, 8].Value = record.InquiryCategory;
                inquirySheet.Cells[i + 2, 9].Value = record.InquiryNumber;
                inquirySheet.Cells[i + 2, 10].Value = record.InquiryLink;
            }
            
            inquirySheet.Cells[1, 1, inquiry.Count + 1, 10].AutoFitColumns();

            var excelData = package.GetAsByteArray();
            
            return Ok(excelData);
        }
    }
}

