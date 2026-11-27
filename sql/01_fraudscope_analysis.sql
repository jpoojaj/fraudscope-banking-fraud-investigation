-- FraudScope: SQL equivalents of every analysis (PostgreSQL / SQL Server-friendly).
-- Table: paysim(step, type, amount, nameOrig, oldbalanceOrg, newbalanceOrig, nameDest, oldbalanceDest, newbalanceDest, isFraud, isFlaggedFraud)

-- Q1. Which transaction types have the highest fraud rates?
SELECT type, COUNT(*) AS txns, SUM(isFraud) AS fraud,
       ROUND(100.0*SUM(isFraud)/COUNT(*),3) AS fraud_rate_pct, SUM(CASE WHEN isFraud=1 THEN amount END) AS fraud_value
FROM paysim GROUP BY type ORDER BY fraud_rate_pct DESC;

-- Q2. What amounts look suspicious? (bands, TRANSFER + CASH_OUT only)
SELECT CASE WHEN amount<1e4 THEN '1 <10K' WHEN amount<1e5 THEN '2 10K-100K' WHEN amount<2e5 THEN '3 100K-200K'
            WHEN amount<1e6 THEN '4 200K-1M' WHEN amount<5e6 THEN '5 1M-5M' ELSE '6 >=5M' END AS band,
       COUNT(*) txns, SUM(isFraud) fraud, ROUND(100.0*SUM(isFraud)/COUNT(*),3) fraud_rate_pct
FROM paysim WHERE type IN ('TRANSFER','CASH_OUT') GROUP BY 1 ORDER BY 1;

-- Q3. Behaviour patterns: drained account, empty destination
SELECT (oldbalanceOrg>0 AND newbalanceOrig=0 AND ABS(oldbalanceOrg-amount)<0.01) AS drained,
       (oldbalanceDest=0) AS dest_zero, COUNT(*) txns, SUM(isFraud) fraud
FROM paysim WHERE type IN ('TRANSFER','CASH_OUT') GROUP BY 1,2 ORDER BY fraud DESC;

-- Q4. When do fraud attempts increase? (hour of day)
SELECT (step-1)%24 AS hour, COUNT(*) txns, SUM(isFraud) fraud, ROUND(100.0*SUM(isFraud)/COUNT(*),3) fraud_rate_pct
FROM paysim GROUP BY 1 ORDER BY 1;

-- Q5. Estimated financial exposure
SELECT SUM(CASE WHEN isFraud=1 THEN amount END) AS gross_fraud_value,
       SUM(CASE WHEN isFraud=1 THEN amount END)/SUM(amount)*100 AS pct_of_value,
       SUM(CASE WHEN isFraud=1 THEN amount END)*365.0/31 AS annualised_exposure
FROM paysim;

-- Q6. Existing bank rule audit
SELECT SUM(isFlaggedFraud) flagged, SUM(CASE WHEN isFlaggedFraud=1 AND isFraud=1 THEN 1 ELSE 0 END) caught,
       SUM(isFraud) total_fraud, 100.0*SUM(CASE WHEN isFlaggedFraud=1 AND isFraud=1 THEN 1 ELSE 0 END)/SUM(isFraud) recall_pct
FROM paysim;

-- Q7. Rule-based risk score + investigator priority (mirrors Risk_Model sheet defaults)
WITH scored AS (
  SELECT *, CASE WHEN type IN ('TRANSFER','CASH_OUT') THEN
      10 + CASE WHEN oldbalanceOrg>0 AND newbalanceOrig=0 AND ABS(oldbalanceOrg-amount)<0.01 THEN 50 ELSE 0 END
         + CASE WHEN oldbalanceDest=0 THEN 20 ELSE 0 END
         + CASE WHEN (step-1)%24<=7 THEN 15 ELSE 0 END
         + CASE WHEN amount>=1000000 THEN 10 WHEN amount>=200000 THEN 5 ELSE 0 END
      ELSE 0 END AS risk_score FROM paysim)
SELECT CASE WHEN risk_score>=80 THEN 'Critical' WHEN risk_score>=60 THEN 'High' WHEN risk_score>=40 THEN 'Medium' ELSE 'Low' END AS tier,
       COUNT(*) txns, SUM(isFraud) fraud, SUM(CASE WHEN isFraud=1 THEN amount END) fraud_value
FROM scored GROUP BY 1 ORDER BY 1;

-- Q8. Top alerts to investigate first
-- SELECT * FROM scored ORDER BY risk_score DESC, amount DESC LIMIT 100;

-- Q9. Mule-account indicator: destinations receiving fraud
SELECT COUNT(DISTINCT nameDest) mule_destinations, COUNT(*) fraud_txns FROM paysim WHERE isFraud=1;
