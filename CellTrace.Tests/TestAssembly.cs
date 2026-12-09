using NUnit.Framework;

// Each test gets fresh fixture fields, including workbook watchers and test doubles.
[assembly: FixtureLifeCycle(LifeCycle.InstancePerTestCase)]
