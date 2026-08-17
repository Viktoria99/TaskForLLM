using System.Data.Common;
using Dapper;
using MCalc.Models;
using MCCalcCommon;
using MClalc.DataAccess.Models;
using Microsoft.EntityFrameworkCore;

namespace MClalc.DataAccess;

public class MetricContext: DbContext
{
    public DbSet<CalculationModel> CalculationModels { get; set; }
    public DbSet<Metric> Metrics { get; set; }
    public DbSet<CalculationHistory> CalculationHistory { get; set; }
    public DbSet<FiltersHistory> FiltersHistory { get; set; }
    public DbSet<RangeHistory> RangeHistory { get; set; }
    public DbSet<MetricRange> MetricRanges { get; set; }
    
    public DbSet<UserList> UserList { get; set; }
    
    public DbSet<SystemUser> SystemUser { get; set; }
    public DbSet<Solution> Solutions { get; set; }
    public DbSet<ConnectionString> ConnectionString { get; set; }
    public DbSet<MetricSettings> MetricSettings { get; set; }
    public DbSet<MetricsSubRange> MetricsSubRange { get; set; }
    public DbSet<MetricCoef> MetricCoef { get; set; }
    public DbSet<Team> Team { get; set; }
    
    //Авторизация через админ панель
    public DbSet<User> Users { get; set; }
    
    public DbSet<Role> Roles { get; set; }
    
    public DbSet<UserRole> UserRoles { get; set; }

    public MetricContext() { }
    public MetricContext(DbContextOptions<MetricContext> options) : base(options)
    {
    }
    
    protected override void OnConfiguring(DbContextOptionsBuilder optionsBuilder)
    {
        base.OnConfiguring(optionsBuilder);

        optionsBuilder.UseSqlServer("Server=SQL1901PIK\\DB1901;Database=MetricCalculation;User Id=motivation_user_sql;Password=SVq4sBd3UXh5w1H2vHMx;TrustServerCertificate=true;Connection Timeout=120;");
    }
    
    public IEnumerable<T> DirectQueryFromFile<T>(string sqlFile, object param = null)
    {
        var connection = Database.GetDbConnection();

        FileUtils.FindFile("sql/" + sqlFile, out var filePath);
        var sql = System.IO.File.ReadAllText(filePath);

        return connection.Query<T>(sql, param);
    }
        
    public IEnumerable<T> DirectQuery<T>(string sql, object param = null, DbConnection connection = null)
    {
        if (connection is null)
        {
            connection = Database.GetDbConnection();
        }
        
        return connection.Query<T>(sql, param);
    }
    
    public List<MetricForEachUser> GetSqlGlobalMetricValue(string query, string metricName, List<int> userIds, DateTime? dateFrom = null, DateTime? dateTo = null)
    {
        var answer = DirectQuery<MetricForEachUser>(query, new { metricName, dateFrom, dateTo}).ToList();
        return answer;
     }

    public List<MetricForEachUser> GetSqlUserMetricValue(string query,  List<int> userIds)
    {
        var answer = new List<MetricForEachUser>();
        userIds.ForEach(userId =>
        {
            answer.Add(new MetricForEachUser
            {
                UserId = userId,
                ValueType = MetricValueType.actualValue,
                MetricsValue = DirectQuery<double>(query, new {userId}).FirstOrDefault()
            });
        });
        
        return answer;
    }
     
}